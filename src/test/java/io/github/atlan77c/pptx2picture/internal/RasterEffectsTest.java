package io.github.atlan77c.pptx2picture.internal;

import org.junit.jupiter.api.Test;

import java.awt.Color;
import java.awt.geom.AffineTransform;
import java.awt.image.BufferedImage;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertTrue;

class RasterEffectsTest {

    private static BufferedImage solid(int w, int h, int argb) {
        BufferedImage img = new BufferedImage(w, h, BufferedImage.TYPE_INT_ARGB_PRE);
        for (int y = 0; y < h; y++) {
            for (int x = 0; x < w; x++) {
                img.setRGB(x, y, argb);
            }
        }
        return img;
    }

    /** Carre opaque centre dans une image transparente. */
    private static BufferedImage square(int size, int margin, int argb) {
        BufferedImage img = new BufferedImage(size + 2 * margin, size + 2 * margin, BufferedImage.TYPE_INT_ARGB_PRE);
        for (int y = margin; y < margin + size; y++) {
            for (int x = margin; x < margin + size; x++) {
                img.setRGB(x, y, argb);
            }
        }
        return img;
    }

    private static int alpha(BufferedImage img, int x, int y) {
        return img.getRGB(x, y) >>> 24;
    }

    @Test
    void gaussianBlur_keepsTotalOpacityAndSpreadsEdges() {
        BufferedImage img = square(20, 30, 0xFF000000);
        double before = 0, after = 0;
        BufferedImage blurred = RasterEffects.gaussianBlur(img, 4);
        for (int y = 0; y < img.getHeight(); y++) {
            for (int x = 0; x < img.getWidth(); x++) {
                before += alpha(img, x, y);
                after += alpha(blurred, x, y);
            }
        }
        assertEquals(before, after, before * 0.01);
        assertTrue(alpha(blurred, 28, 40) > 0, "le flou deborde du carre");
        assertTrue(alpha(blurred, 40, 40) < 255, "le centre d'un petit carre s'attenue");
    }

    @Test
    void softEdge_fadesTheBorderButKeepsTheCenter() {
        BufferedImage img = solid(100, 60, 0xFF336699);
        RasterEffects.softEdge(img, 16);
        assertTrue(alpha(img, 1, 30) < 40, "bord quasi transparent");
        assertEquals(255, alpha(img, 50, 30), "centre intact");
        assertTrue(alpha(img, 8, 30) > alpha(img, 1, 30), "le fondu est progressif");
    }

    @Test
    void shadow_isOffsetAndTinted() {
        BufferedImage img = square(20, 30, 0xFFFF0000);
        BufferedImage shadow = RasterEffects.shadow(img, AffineTransform.getTranslateInstance(10, 0),
                new Color(0, 0, 0, 128), 0);
        // l'ombre occupe x in [40, 60) au lieu de [30, 50)
        assertEquals(0, alpha(shadow, 35, 40));
        assertEquals(128, alpha(shadow, 55, 40), 2);
        assertEquals(0, shadow.getRGB(55, 40) & 0xFFFFFF, "noire");
    }

    @Test
    void innerShadow_darkensOnlyInsideTheShapeNearTheEdge() {
        BufferedImage img = square(60, 20, 0xFFFFFFFF);
        RasterEffects.innerShadow(img, 6, 6, 3, new Color(0, 0, 0, 255));
        // l'ombre vient du haut-gauche : le bord haut-gauche (interieur) est assombri, le centre non
        int edge = img.getRGB(22, 22) & 0xFF;
        int center = img.getRGB(50, 50) & 0xFF;
        assertTrue(edge < 100, "assombri pres du bord haut-gauche : " + edge);
        assertEquals(255, center, "centre intact");
        assertEquals(0, alpha(img, 5, 5), "hors forme : toujours transparent");
    }

    @Test
    void duotone_mapsBlackAndWhiteToTheTwoColors() {
        BufferedImage img = new BufferedImage(2, 1, BufferedImage.TYPE_INT_ARGB_PRE);
        img.setRGB(0, 0, 0xFF000000);
        img.setRGB(1, 0, 0xFFFFFFFF);
        RasterEffects.duotone(img, new Color(200, 0, 0), new Color(255, 255, 0));
        assertEquals(0xFFC80000, img.getRGB(0, 0));
        assertEquals(0xFFFFFF00, img.getRGB(1, 0));
    }

    @Test
    void changeColor_makesTheSourceColorTransparentButKeepsTheOthers() {
        BufferedImage img = new BufferedImage(2, 1, BufferedImage.TYPE_INT_ARGB_PRE);
        img.setRGB(0, 0, 0xFFFFFFFF);
        img.setRGB(1, 0, 0xFF123456);
        RasterEffects.changeColor(img, Color.WHITE, new Color(255, 255, 255, 0), 4);
        assertEquals(0, alpha(img, 0, 0));
        assertEquals(0xFF123456, img.getRGB(1, 0));
    }

    @Test
    void grayscaleAndBiLevel() {
        BufferedImage img = solid(1, 1, 0xFFFF0000);
        RasterEffects.grayscale(img);
        int g = img.getRGB(0, 0) & 0xFF;
        assertEquals(76, g, 2); // 0,299 * 255
        assertEquals(g, (img.getRGB(0, 0) >> 8) & 0xFF);
        RasterEffects.biLevel(img, 0.5);
        assertEquals(0xFF000000, img.getRGB(0, 0));
    }

    @Test
    void brightnessContrast_isNeutralAtZero() {
        BufferedImage img = solid(1, 1, 0xFF406080);
        RasterEffects.brightnessContrast(img, 0, 0);
        assertEquals(0xFF406080, img.getRGB(0, 0));
    }
}
