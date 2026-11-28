package io.github.atlan77c.pptx2picture.internal;

import java.awt.geom.Point2D;
import java.awt.image.BufferedImage;

/**
 * Mathematiques de la rotation 3D d'une forme PLANE (image) telle que la declare
 * {@code <a:scene3d><a:camera><a:rot lat lon rev/>} d'OOXML, et reechantillonnage de l'image
 * correspondante. Classe utilitaire pure (aucun acces a POI) - voir {@link PictureEffectsFixer}
 * pour l'integration au rendu.
 *
 * <p><b>Convention calibree sur PowerPoint</b> (et non deduite de la specification, qui ne la
 * precise pas) : une image {@code roundRect} 3151589 x 903814 EMU avec {@code lat=330 deg, lon=20
 * deg, rev=347 deg} (camera {@code perspectiveRelaxed}, perspective 45 deg), capturee dans
 * PowerPoint, a ete comparee a 16 points homologues (centres de post-it) : la matrice
 * {@code R = Rz(-rev) . Rx(-lat) . Ry(-lon)}, exprimee dans le repere de l'ecran (x vers la droite,
 * y vers le BAS, z vers l'observateur), reproduit la capture avec 1,5 px d'ecart quadratique
 * moyen (bruit de mesure : 1,1 px), alors que les 47 autres combinaisons ordre/signe des axes
 * donnent au mieux 7 px. Autrement dit, {@code lat} tourne autour de l'axe horizontal et {@code
 * lon} autour de l'axe vertical - l'inverse de ce que le vocabulaire "latitude/longitude"
 * laisserait croire, et c'est le ressenti de l'interface PowerPoint ("Rotation X" = {@code lon}).
 *
 * <p><b>Perspective</b> : la meme calibration donne une distance focale de 12,64 M EMU, soit
 * (a 0,2 % pres) la diagonale de la diapositive divisee par {@code 2.tan(fov/2)} avec {@code fov =
 * 45 deg} : tout se passe comme si la camera regardait l'ensemble de la diapositive, et non la
 * forme isolee. Cette dependance (diagonale de la diapositive, et non taille de la forme) n'est
 * validee que sur UN echantillon - voir {@link PictureEffectsFixer#focalLength}.
 */
final class PerspectiveWarp {

    private PerspectiveWarp() {
    }

    /** Matrice de rotation (3x3, ligne par ligne) d'une camera OOXML - angles en radians. */
    static double[][] rotation(double latRad, double lonRad, double revRad) {
        return mul(rz(-revRad), mul(rx(-latRad), ry(-lonRad)));
    }

    private static double[][] rx(double a) {
        double c = Math.cos(a), s = Math.sin(a);
        return new double[][] {{1, 0, 0}, {0, c, -s}, {0, s, c}};
    }

    private static double[][] ry(double a) {
        double c = Math.cos(a), s = Math.sin(a);
        return new double[][] {{c, 0, s}, {0, 1, 0}, {-s, 0, c}};
    }

    private static double[][] rz(double a) {
        double c = Math.cos(a), s = Math.sin(a);
        return new double[][] {{c, -s, 0}, {s, c, 0}, {0, 0, 1}};
    }

    private static double[][] mul(double[][] a, double[][] b) {
        double[][] r = new double[3][3];
        for (int i = 0; i < 3; i++) {
            for (int j = 0; j < 3; j++) {
                r[i][j] = a[i][0] * b[0][j] + a[i][1] * b[1][j] + a[i][2] * b[2][j];
            }
        }
        return r;
    }

    /**
     * Homographie (3x3, ligne par ligne) qui envoie un point {@code (x, y)} du plan de la forme
     * (repere centre sur la forme) vers son image a l'ecran (repere centre sur la forme).
     *
     * @param focal distance focale dans la meme unite que x/y ; {@code <= 0} = projection
     *              orthographique (aucune perspective)
     */
    static double[] planeToScreen(double[][] r, double focal) {
        double w20 = focal > 0 ? -r[2][0] / focal : 0;
        double w21 = focal > 0 ? -r[2][1] / focal : 0;
        return new double[] {r[0][0], r[0][1], 0, r[1][0], r[1][1], 0, w20, w21, 1};
    }

    /** Image d'un point du plan par l'homographie {@code h} (coordonnees homogenes normalisees). */
    static Point2D project(double[] h, double x, double y) {
        double w = h[6] * x + h[7] * y + h[8];
        return new Point2D.Double((h[0] * x + h[1] * y + h[2]) / w, (h[3] * x + h[4] * y + h[5]) / w);
    }

    /** {@code true} si les quatre coins restent devant la camera (w &gt; 0) : sinon la forme est
     * "traversee" par le plan de la camera et la projection n'a plus de sens. */
    static boolean cornersInFront(double[] h, double halfW, double halfH) {
        double[][] pts = {{-halfW, -halfH}, {halfW, -halfH}, {halfW, halfH}, {-halfW, halfH}};
        for (double[] p : pts) {
            if (h[6] * p[0] + h[7] * p[1] + h[8] <= 0.05) {
                return false;
            }
        }
        return true;
    }

    static double[] invert(double[] m) {
        double a = m[0], b = m[1], c = m[2], d = m[3], e = m[4], f = m[5], g = m[6], h = m[7], i = m[8];
        double A = e * i - f * h, B = -(d * i - f * g), C = d * h - e * g;
        double det = a * A + b * B + c * C;
        if (Math.abs(det) < 1e-18) {
            return null;
        }
        double k = 1.0 / det;
        return new double[] {
                A * k, -(b * i - c * h) * k, (b * f - c * e) * k,
                B * k, (a * i - c * g) * k, -(a * f - c * d) * k,
                C * k, -(a * h - b * g) * k, (a * e - b * d) * k};
    }

    /**
     * Reechantillonne {@code face} (le plan de la forme, dessine a plat) vers l'ecran.
     *
     * <p>Toutes les coordonnees "locales" sont dans l'unite de la diapositive (points). {@code
     * face} couvre le rectangle local dont le coin haut-gauche est {@code (faceX, faceY)} a
     * {@code faceScale} pixels par unite ; la sortie couvre celui dont le coin haut-gauche est
     * {@code (outX, outY)} a {@code outScale} pixels par unite. {@code h} est l'homographie
     * plan-vers-ecran RELATIVE au centre {@code (cx, cy)} de la forme.
     *
     * <p>Echantillonnage bilineaire sur des pixels pre-multiplies, avec sur-echantillonnage 2x2
     * pour adoucir les bords de la forme projetee.
     *
     * @param face image {@code TYPE_INT_ARGB_PRE}
     * @return image {@code TYPE_INT_ARGB_PRE} de {@code outW x outH}
     */
    static BufferedImage warp(BufferedImage face, double faceX, double faceY, double faceScale,
                              double outX, double outY, double outScale, int outW, int outH,
                              double[] h, double cx, double cy) {
        double[] inv = invert(h);
        BufferedImage out = new BufferedImage(outW, outH, BufferedImage.TYPE_INT_ARGB_PRE);
        if (inv == null) {
            return out;
        }
        int fw = face.getWidth(), fh = face.getHeight();
        int[] src = RasterEffects.pixels(face);
        int[] dst = RasterEffects.pixels(out);
        final double[] offs = {0.25, 0.75};
        for (int j = 0; j < outH; j++) {
            for (int i = 0; i < outW; i++) {
                int sa = 0, sr = 0, sg = 0, sb = 0, n = 0;
                for (double oy : offs) {
                    for (double ox : offs) {
                        double lx = outX + (i + ox) / outScale - cx;
                        double ly = outY + (j + oy) / outScale - cy;
                        double w = inv[6] * lx + inv[7] * ly + inv[8];
                        n++;
                        if (w <= 1e-9) {
                            continue;
                        }
                        double px = (inv[0] * lx + inv[1] * ly + inv[2]) / w + cx;
                        double py = (inv[3] * lx + inv[4] * ly + inv[5]) / w + cy;
                        double u = (px - faceX) * faceScale - 0.5;
                        double v = (py - faceY) * faceScale - 0.5;
                        int x0 = (int) Math.floor(u), y0 = (int) Math.floor(v);
                        double fx = u - x0, fy = v - y0;
                        double w00 = (1 - fx) * (1 - fy), w10 = fx * (1 - fy), w01 = (1 - fx) * fy, w11 = fx * fy;
                        for (int k = 0; k < 4; k++) {
                            int xx = x0 + (k & 1), yy = y0 + (k >> 1);
                            if (xx < 0 || yy < 0 || xx >= fw || yy >= fh) {
                                continue;
                            }
                            double wk = k == 0 ? w00 : k == 1 ? w10 : k == 2 ? w01 : w11;
                            int p = src[yy * fw + xx];
                            sa += (int) Math.round(((p >>> 24) & 0xFF) * wk * 256);
                            sr += (int) Math.round(((p >>> 16) & 0xFF) * wk * 256);
                            sg += (int) Math.round(((p >>> 8) & 0xFF) * wk * 256);
                            sb += (int) Math.round((p & 0xFF) * wk * 256);
                        }
                    }
                }
                if (sa == 0) {
                    continue;
                }
                int div = n * 256;
                int a = Math.min(255, (sa + div / 2) / div);
                int r = Math.min(a, (sr + div / 2) / div);
                int g = Math.min(a, (sg + div / 2) / div);
                int b = Math.min(a, (sb + div / 2) / div);
                dst[j * outW + i] = (a << 24) | (r << 16) | (g << 8) | b;
            }
        }
        return out;
    }
}
