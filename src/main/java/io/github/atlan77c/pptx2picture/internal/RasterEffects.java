package io.github.atlan77c.pptx2picture.internal;

import java.awt.AlphaComposite;
import java.awt.Color;
import java.awt.Graphics2D;
import java.awt.RenderingHints;
import java.awt.geom.AffineTransform;
import java.awt.image.BufferedImage;
import java.awt.image.DataBufferInt;

/**
 * Operations raster pures (aucun acces a POI) utilisees par {@link PictureEffectsFixer} : flou
 * gaussien, bords adoucis, ombre portee, et transformations de couleur d'un blip (duotone,
 * niveaux de gris, bi-niveau, luminosite/contraste, couleur transparente, teinte).
 *
 * <p>Toutes les images manipulees ici sont {@code TYPE_INT_ARGB_PRE} (pixels PRE-MULTIPLIES) :
 * c'est le format natif de {@code Graphics2D} pour la composition, et le seul dans lequel un flou
 * ne fait pas "baver" la couleur des pixels transparents.
 */
final class RasterEffects {

    private RasterEffects() {
    }

    /** Tableau de pixels directement adosse a l'image ({@code TYPE_INT_*} uniquement). */
    static int[] pixels(BufferedImage img) {
        return ((DataBufferInt) img.getRaster().getDataBuffer()).getData();
    }

    /** Copie {@code src} (n'importe quel type) en {@code TYPE_INT_ARGB_PRE}. */
    static BufferedImage toArgbPre(BufferedImage src) {
        BufferedImage out = new BufferedImage(src.getWidth(), src.getHeight(), BufferedImage.TYPE_INT_ARGB_PRE);
        Graphics2D g = out.createGraphics();
        g.setComposite(AlphaComposite.Src);
        g.drawImage(src, 0, 0, null);
        g.dispose();
        return out;
    }

    // ------------------------------------------------------------------ flou gaussien

    /** Flou gaussien separable (ecart-type {@code sigma} en pixels) ; renvoie une NOUVELLE image. */
    static BufferedImage gaussianBlur(BufferedImage src, double sigma) {
        int w = src.getWidth(), h = src.getHeight();
        BufferedImage out = new BufferedImage(w, h, BufferedImage.TYPE_INT_ARGB_PRE);
        if (sigma < 0.3) {
            System.arraycopy(pixels(src), 0, pixels(out), 0, w * h);
            return out;
        }
        int radius = Math.max(1, (int) Math.ceil(sigma * 3));
        float[] kernel = new float[2 * radius + 1];
        float sum = 0;
        for (int i = -radius; i <= radius; i++) {
            kernel[i + radius] = (float) Math.exp(-(i * i) / (2 * sigma * sigma));
            sum += kernel[i + radius];
        }
        for (int i = 0; i < kernel.length; i++) {
            kernel[i] /= sum;
        }
        int[] in = pixels(src);
        float[][] ch = new float[4][w * h];
        for (int i = 0; i < w * h; i++) {
            int p = in[i];
            ch[0][i] = (p >>> 24) & 0xFF;
            ch[1][i] = (p >>> 16) & 0xFF;
            ch[2][i] = (p >>> 8) & 0xFF;
            ch[3][i] = p & 0xFF;
        }
        float[] tmp = new float[w * h];
        for (int c = 0; c < 4; c++) {
            // horizontal
            for (int y = 0; y < h; y++) {
                int row = y * w;
                for (int x = 0; x < w; x++) {
                    float acc = 0;
                    for (int k = -radius; k <= radius; k++) {
                        int xx = x + k;
                        if (xx >= 0 && xx < w) {
                            acc += ch[c][row + xx] * kernel[k + radius];
                        }
                    }
                    tmp[row + x] = acc;
                }
            }
            // vertical
            for (int x = 0; x < w; x++) {
                for (int y = 0; y < h; y++) {
                    float acc = 0;
                    for (int k = -radius; k <= radius; k++) {
                        int yy = y + k;
                        if (yy >= 0 && yy < h) {
                            acc += tmp[yy * w + x] * kernel[k + radius];
                        }
                    }
                    ch[c][y * w + x] = acc;
                }
            }
        }
        int[] dst = pixels(out);
        for (int i = 0; i < w * h; i++) {
            int a = clamp(Math.round(ch[0][i]));
            dst[i] = (a << 24)
                    | (Math.min(a, clamp(Math.round(ch[1][i]))) << 16)
                    | (Math.min(a, clamp(Math.round(ch[2][i]))) << 8)
                    | Math.min(a, clamp(Math.round(ch[3][i])));
        }
        return out;
    }

    // ------------------------------------------------------------------ bords adoucis

    /**
     * Bords adoucis ({@code <a:softEdge rad>}) : le canal alpha est erode d'une demi-largeur puis
     * flou, de sorte que l'opacite passe progressivement de 0 (bord) a 1 environ {@code radiusPx}
     * pixels a l'interieur. Modifie {@code img} sur place.
     */
    static void softEdge(BufferedImage img, double radiusPx) {
        int w = img.getWidth(), h = img.getHeight();
        if (radiusPx < 0.5) {
            return;
        }
        int[] px = pixels(img);
        float[] alpha = new float[w * h];
        for (int i = 0; i < alpha.length; i++) {
            alpha[i] = (px[i] >>> 24) & 0xFF;
        }
        int e = Math.max(1, (int) Math.round(radiusPx / 2));
        float[] eroded = minFilter(minFilter(alpha, w, h, e, true), w, h, e, false);
        BufferedImage mask = new BufferedImage(w, h, BufferedImage.TYPE_INT_ARGB_PRE);
        int[] mp = pixels(mask);
        for (int i = 0; i < mp.length; i++) {
            int a = clamp(Math.round(eroded[i]));
            mp[i] = (a << 24) | (a << 16) | (a << 8) | a;
        }
        BufferedImage blurred = gaussianBlur(mask, radiusPx / 4);
        int[] bp = pixels(blurred);
        for (int i = 0; i < px.length; i++) {
            int a = (px[i] >>> 24) & 0xFF;
            if (a == 0) {
                continue;
            }
            int na = Math.min(a, bp[i] & 0xFF);
            double k = na / (double) a;
            px[i] = (na << 24)
                    | (clamp((int) Math.round(((px[i] >>> 16) & 0xFF) * k)) << 16)
                    | (clamp((int) Math.round(((px[i] >>> 8) & 0xFF) * k)) << 8)
                    | clamp((int) Math.round((px[i] & 0xFF) * k));
        }
    }

    /** Filtre minimum (erosion) 1D de demi-largeur {@code r}, horizontal ou vertical. Hors image = 0. */
    private static float[] minFilter(float[] in, int w, int h, int r, boolean horizontal) {
        float[] out = new float[in.length];
        for (int y = 0; y < h; y++) {
            for (int x = 0; x < w; x++) {
                float m = Float.MAX_VALUE;
                for (int k = -r; k <= r; k++) {
                    int xx = horizontal ? x + k : x;
                    int yy = horizontal ? y : y + k;
                    float v = (xx < 0 || yy < 0 || xx >= w || yy >= h) ? 0f : in[yy * w + xx];
                    if (v < m) {
                        m = v;
                    }
                }
                out[y * w + x] = m;
            }
        }
        return out;
    }

    // ------------------------------------------------------------------ ombre portee

    /**
     * Ombre portee : silhouette de {@code shape} (son canal alpha uniquement) teintee de {@code
     * color} (alpha de la couleur inclus), deformee par {@code transform} (coordonnees PIXELS de
     * l'image), puis floutee ({@code blurSigmaPx}). Image de meme taille que {@code shape}.
     */
    static BufferedImage shadow(BufferedImage shape, AffineTransform transform, Color color, double blurSigmaPx) {
        int w = shape.getWidth(), h = shape.getHeight();
        BufferedImage silhouette = new BufferedImage(w, h, BufferedImage.TYPE_INT_ARGB_PRE);
        int[] sp = pixels(shape), dp = pixels(silhouette);
        double ca = color.getAlpha() / 255.0;
        for (int i = 0; i < sp.length; i++) {
            int a = (int) Math.round(((sp[i] >>> 24) & 0xFF) * ca);
            if (a == 0) {
                continue;
            }
            dp[i] = (a << 24)
                    | ((color.getRed() * a / 255) << 16)
                    | ((color.getGreen() * a / 255) << 8)
                    | (color.getBlue() * a / 255);
        }
        BufferedImage moved = new BufferedImage(w, h, BufferedImage.TYPE_INT_ARGB_PRE);
        Graphics2D g = moved.createGraphics();
        g.setRenderingHint(RenderingHints.KEY_INTERPOLATION, RenderingHints.VALUE_INTERPOLATION_BILINEAR);
        g.setRenderingHint(RenderingHints.KEY_RENDERING, RenderingHints.VALUE_RENDER_QUALITY);
        g.drawImage(silhouette, transform, null);
        g.dispose();
        return gaussianBlur(moved, blurSigmaPx);
    }

    /**
     * Ombre interieure : l'inverse de la silhouette (opaque HORS de la forme) est decale de
     * {@code (dxPx, dyPx)}, floute, puis restreint a l'interieur de la forme et teinte de {@code
     * color} ; le resultat est compose PAR-DESSUS {@code img} (modifie sur place). L'image doit
     * avoir une marge transparente autour de la forme (le bord de l'image compte comme "dehors").
     */
    static void innerShadow(BufferedImage img, double dxPx, double dyPx, double sigmaPx, Color color) {
        int w = img.getWidth(), h = img.getHeight();
        int[] px = pixels(img);
        BufferedImage inv = new BufferedImage(w, h, BufferedImage.TYPE_INT_ARGB_PRE);
        int[] ip = pixels(inv);
        for (int i = 0; i < ip.length; i++) {
            int a = 255 - ((px[i] >>> 24) & 0xFF);
            ip[i] = (a << 24) | (a << 16) | (a << 8) | a;
        }
        BufferedImage moved = new BufferedImage(w, h, BufferedImage.TYPE_INT_ARGB_PRE);
        Graphics2D g = moved.createGraphics();
        g.setColor(Color.WHITE);
        g.fillRect(0, 0, w, h); // hors image = hors forme = ombre pleine
        g.setComposite(AlphaComposite.Src);
        g.setRenderingHint(RenderingHints.KEY_INTERPOLATION, RenderingHints.VALUE_INTERPOLATION_BILINEAR);
        g.drawImage(inv, AffineTransform.getTranslateInstance(dxPx, dyPx), null);
        g.dispose();
        int[] sp = pixels(gaussianBlur(moved, sigmaPx));
        double ca = color.getAlpha() / 255.0;
        for (int i = 0; i < px.length; i++) {
            int shape = (px[i] >>> 24) & 0xFF;
            if (shape == 0) {
                continue;
            }
            double k = ((sp[i] >>> 24) & 0xFF) / 255.0 * shape / 255.0 * ca;
            int sa = (int) Math.round(k * 255);
            if (sa <= 0) {
                continue;
            }
            int inva = 255 - sa;
            int a = sa + ((px[i] >>> 24) & 0xFF) * inva / 255;
            int r = color.getRed() * sa / 255 + ((px[i] >>> 16) & 0xFF) * inva / 255;
            int gg = color.getGreen() * sa / 255 + ((px[i] >>> 8) & 0xFF) * inva / 255;
            int b = color.getBlue() * sa / 255 + (px[i] & 0xFF) * inva / 255;
            px[i] = (clamp(a) << 24) | (clamp(r) << 16) | (clamp(gg) << 8) | clamp(b);
        }
    }

    // ------------------------------------------------------------------ couleurs d'un blip

    /** Niveaux de gris : luminance (Rec. 601) recopiee sur les trois canaux. */
    static void grayscale(BufferedImage img) {
        mapStraight(img, (a, r, g, b) -> {
            int y = lum(r, g, b);
            return pack(a, y, y, y);
        });
    }

    /** Bi-niveau : noir sous le seuil (0..1 de luminance), blanc au-dessus. */
    static void biLevel(BufferedImage img, double threshold) {
        int t = (int) Math.round(threshold * 255);
        mapStraight(img, (a, r, g, b) -> {
            int v = lum(r, g, b) >= t ? 255 : 0;
            return pack(a, v, v, v);
        });
    }

    /** Luminosite / contraste, tous deux dans [-1, 1] ({@code <a:lum bright contrast>}). */
    static void brightnessContrast(BufferedImage img, double bright, double contrast) {
        double c = 1 + contrast;
        mapStraight(img, (a, r, g, b) -> pack(a, adjust(r, bright, c), adjust(g, bright, c), adjust(b, bright, c)));
    }

    private static int adjust(int v, double bright, double contrast) {
        return clamp((int) Math.round(((v / 255.0 - 0.5) * contrast + 0.5 + bright) * 255));
    }

    /**
     * Duotone : la luminance de chaque pixel interpole entre {@code dark} (luminance 0) et {@code
     * light} (luminance 1) ; l'alpha d'origine est conserve.
     */
    static void duotone(BufferedImage img, Color dark, Color light) {
        mapStraight(img, (a, r, g, b) -> {
            double t = lum(r, g, b) / 255.0;
            return pack(a,
                    clamp((int) Math.round(dark.getRed() + (light.getRed() - dark.getRed()) * t)),
                    clamp((int) Math.round(dark.getGreen() + (light.getGreen() - dark.getGreen()) * t)),
                    clamp((int) Math.round(dark.getBlue() + (light.getBlue() - dark.getBlue()) * t)));
        });
    }

    /**
     * Remplace {@code from} par {@code to} (alpha de {@code to} inclus - 0 = couleur rendue
     * transparente), avec une tolerance par canal ({@code tolerance}, 0..255).
     */
    static void changeColor(BufferedImage img, Color from, Color to, int tolerance) {
        mapStraight(img, (a, r, g, b) -> {
            if (Math.abs(r - from.getRed()) <= tolerance
                    && Math.abs(g - from.getGreen()) <= tolerance
                    && Math.abs(b - from.getBlue()) <= tolerance) {
                return pack(to.getAlpha() * a / 255, to.getRed(), to.getGreen(), to.getBlue());
            }
            return pack(a, r, g, b);
        });
    }

    /**
     * Teinte ({@code <a:tint hue amt>}) : approximation - chaque pixel prend la teinte {@code
     * hueDeg} (saturation {@code amt}, en 0..1, melangee a l'original) en gardant sa luminosite.
     */
    static void tint(BufferedImage img, double hueDeg, double amount) {
        float hue = (float) ((hueDeg % 360 + 360) % 360 / 360.0);
        double k = Math.max(0, Math.min(1, amount));
        mapStraight(img, (a, r, g, b) -> {
            float[] hsb = Color.RGBtoHSB(r, g, b, null);
            int rgb = Color.HSBtoRGB(hue, (float) Math.max(hsb[1], k), hsb[2]);
            return pack(a,
                    clamp((int) Math.round(r + (((rgb >> 16) & 0xFF) - r) * k)),
                    clamp((int) Math.round(g + (((rgb >> 8) & 0xFF) - g) * k)),
                    clamp((int) Math.round(b + ((rgb & 0xFF) - b) * k)));
        });
    }

    @FunctionalInterface
    interface PixelOp {
        int apply(int a, int r, int g, int b);
    }

    /** Applique {@code op} sur des pixels NON pre-multiplies (conversion aller-retour). */
    static void mapStraight(BufferedImage img, PixelOp op) {
        int[] px = pixels(img);
        for (int i = 0; i < px.length; i++) {
            int p = px[i];
            int a = (p >>> 24) & 0xFF;
            int r = (p >>> 16) & 0xFF, g = (p >>> 8) & 0xFF, b = p & 0xFF;
            if (a > 0 && a < 255) {
                r = Math.min(255, r * 255 / a);
                g = Math.min(255, g * 255 / a);
                b = Math.min(255, b * 255 / a);
            }
            int q = op.apply(a, r, g, b);
            int qa = (q >>> 24) & 0xFF;
            int qr = (q >>> 16) & 0xFF, qg = (q >>> 8) & 0xFF, qb = q & 0xFF;
            px[i] = (qa << 24) | ((qr * qa / 255) << 16) | ((qg * qa / 255) << 8) | (qb * qa / 255);
        }
    }

    private static int lum(int r, int g, int b) {
        return clamp((int) Math.round(0.299 * r + 0.587 * g + 0.114 * b));
    }

    private static int pack(int a, int r, int g, int b) {
        return (clamp(a) << 24) | (clamp(r) << 16) | (clamp(g) << 8) | clamp(b);
    }

    private static int clamp(int v) {
        return v < 0 ? 0 : Math.min(v, 255);
    }
}
