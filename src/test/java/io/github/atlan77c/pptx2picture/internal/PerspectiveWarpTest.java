package io.github.atlan77c.pptx2picture.internal;

import org.junit.jupiter.api.Test;

import java.awt.geom.Point2D;
import java.awt.image.BufferedImage;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertNotNull;
import static org.junit.jupiter.api.Assertions.assertTrue;

class PerspectiveWarpTest {

    private static final double W = 3151589, H = 903814; // image calibree sur PowerPoint (EMU)

    @Test
    void rotation_isIdentityWithoutAngles() {
        double[][] r = PerspectiveWarp.rotation(0, 0, 0);
        for (int i = 0; i < 3; i++) {
            for (int j = 0; j < 3; j++) {
                assertEquals(i == j ? 1 : 0, r[i][j], 1e-12);
            }
        }
    }

    @Test
    void project_withoutPerspective_isALinearMapOfThePlane() {
        // rev seul = rotation dans le plan (sens horaire a l'ecran pour rev negatif, repere y vers le bas)
        double[] h = PerspectiveWarp.planeToScreen(PerspectiveWarp.rotation(0, 0, Math.toRadians(90)), 0);
        Point2D p = PerspectiveWarp.project(h, 10, 0);
        assertEquals(0, p.getX(), 1e-9);
        assertEquals(Math.abs(10), Math.abs(p.getY()), 1e-9);
    }

    @Test
    void project_reproducesPowerPointCapture() {
        // Calibration : image 3151589 x 903814 EMU, lat=-30, lon=20, rev=-13 deg, perspective 45 deg sur une
        // diapositive 9144000 x 5143500 EMU. Points homologues mesures sur la capture PowerPoint (pixels de
        // capture ; echelle ~0,0002095 px/EMU) : le centre (209,231 -> 188,164) et le coin d'un post-it.
        double focal = PictureEffectsFixer.focalLength(Math.hypot(9144000, 5143500), 45);
        double[] h = PerspectiveWarp.planeToScreen(
                PerspectiveWarp.rotation(Math.toRadians(-30), Math.toRadians(20), Math.toRadians(-13)), focal);
        // deux points rouges de la source (45,183) et (474,188) sur une image de 938 x 269 px
        Point2D a = PerspectiveWarp.project(h, (45 / 938.0 - .5) * W, (183 / 269.0 - .5) * H);
        Point2D b = PerspectiveWarp.project(h, (474 / 938.0 - .5) * W, (188 / 269.0 - .5) * H);
        double scale = 0.0002095;
        // distance mesuree sur la capture entre ces deux points : (90,131) -> (371,147) = 281,5 px
        assertEquals(281.5, Math.hypot((b.getX() - a.getX()) * scale, (b.getY() - a.getY()) * scale), 3.0);
    }

    @Test
    void invert_roundTrips() {
        double[] h = PerspectiveWarp.planeToScreen(
                PerspectiveWarp.rotation(Math.toRadians(20), Math.toRadians(-35), Math.toRadians(10)), 500);
        double[] inv = PerspectiveWarp.invert(h);
        assertNotNull(inv);
        Point2D p = PerspectiveWarp.project(h, 12, -7);
        Point2D q = PerspectiveWarp.project(inv, p.getX(), p.getY());
        assertEquals(12, q.getX(), 1e-6);
        assertEquals(-7, q.getY(), 1e-6);
    }

    @Test
    void cornersInFront_detectsAPlaneThroughTheCamera() {
        double[] strong = PerspectiveWarp.planeToScreen(PerspectiveWarp.rotation(0, Math.toRadians(80), 0), 100);
        assertFalse(PerspectiveWarp.cornersInFront(strong, 400, 100));
        double[] mild = PerspectiveWarp.planeToScreen(PerspectiveWarp.rotation(0, Math.toRadians(20), 0), 2000);
        assertTrue(PerspectiveWarp.cornersInFront(mild, 400, 100));
    }

    @Test
    void warp_withIdentityKeepsPixelsInPlace() {
        BufferedImage face = new BufferedImage(20, 10, BufferedImage.TYPE_INT_ARGB_PRE);
        for (int y = 0; y < 10; y++) {
            for (int x = 0; x < 20; x++) {
                face.setRGB(x, y, 0xFFFF0000);
            }
        }
        double[] id = PerspectiveWarp.planeToScreen(PerspectiveWarp.rotation(0, 0, 0), 0);
        BufferedImage out = PerspectiveWarp.warp(face, 0, 0, 1, -5, -5, 1, 30, 20, id, 10, 5);
        assertEquals(0xFFFF0000, out.getRGB(10, 10), "interieur de la forme");
        assertEquals(0, out.getRGB(1, 1) >>> 24, "hors de la forme : transparent");
    }

    @Test
    void warp_narrowsAShapeRotatedAroundTheVerticalAxis() {
        BufferedImage face = new BufferedImage(100, 40, BufferedImage.TYPE_INT_ARGB_PRE);
        for (int y = 0; y < 40; y++) {
            for (int x = 0; x < 100; x++) {
                face.setRGB(x, y, 0xFF0000FF);
            }
        }
        // lat tourne autour de l'axe horizontal, lon autour de l'axe vertical (convention PowerPoint calibree) :
        // lon = 60 deg -> largeur ~ cos(60) = 50 %
        double[] h = PerspectiveWarp.planeToScreen(PerspectiveWarp.rotation(0, Math.toRadians(60), 0), 0);
        BufferedImage out = PerspectiveWarp.warp(face, 0, 0, 1, -25, -10, 1, 150, 60, h, 50, 20);
        int cols = 0;
        for (int x = 0; x < 150; x++) {
            if ((out.getRGB(x, 30) >>> 24) > 128) {
                cols++;
            }
        }
        assertEquals(50, cols, 3);
    }
}
