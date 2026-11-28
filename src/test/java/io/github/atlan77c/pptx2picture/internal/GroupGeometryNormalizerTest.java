package io.github.atlan77c.pptx2picture.internal;

import org.apache.poi.xslf.usermodel.XMLSlideShow;
import org.apache.poi.xslf.usermodel.XSLFGroupShape;
import org.apache.poi.xslf.usermodel.XSLFSlide;
import org.apache.poi.xslf.usermodel.XSLFTextBox;
import org.junit.jupiter.api.AfterEach;
import org.junit.jupiter.api.BeforeEach;
import org.junit.jupiter.api.Test;

import java.awt.geom.Rectangle2D;
import java.io.IOException;

import static org.junit.jupiter.api.Assertions.assertEquals;

class GroupGeometryNormalizerTest {

    private XMLSlideShow ppt;
    private XSLFSlide slide;

    @BeforeEach
    void setUp() {
        ppt = new XMLSlideShow();
        slide = ppt.createSlide();
    }

    @AfterEach
    void tearDown() throws IOException {
        ppt.close();
    }

    private static void assertRect(double x, double y, double w, double h, Rectangle2D r) {
        assertEquals(x, r.getX(), 0.01, "x");
        assertEquals(y, r.getY(), 0.01, "y");
        assertEquals(w, r.getWidth(), 0.01, "largeur");
        assertEquals(h, r.getHeight(), 0.01, "hauteur");
    }

    @Test
    void normalize_mapsChildAnchorToSlideCoordinates_andResetsInteriorSpace() {
        XSLFGroupShape group = slide.createGroup();
        group.setAnchor(new Rectangle2D.Double(10, 20, 100, 50));
        group.setInteriorAnchor(new Rectangle2D.Double(0, 0, 200, 100)); // echelle 0,5 x 0,5
        XSLFTextBox box = group.createTextBox();
        box.setAnchor(new Rectangle2D.Double(40, 20, 80, 60));

        int n = GroupGeometryNormalizer.normalize(slide);

        assertEquals(1, n);
        assertRect(30, 30, 40, 30, box.getAnchor());
        assertRect(10, 20, 100, 50, group.getInteriorAnchor());
        assertEquals(0, GroupGeometryNormalizer.normalize(slide), "idempotent");
        assertRect(30, 30, 40, 30, box.getAnchor());
    }

    @Test
    void normalize_composesScalesOfNestedGroups() {
        XSLFGroupShape outer = slide.createGroup();
        outer.setAnchor(new Rectangle2D.Double(10, 10, 100, 100));
        outer.setInteriorAnchor(new Rectangle2D.Double(0, 0, 200, 200)); // 0,5
        XSLFGroupShape inner = outer.createGroup();
        inner.setAnchor(new Rectangle2D.Double(40, 40, 100, 100)); // dans l'espace du groupe externe
        inner.setInteriorAnchor(new Rectangle2D.Double(0, 0, 50, 50)); // 2 (avant normalisation)
        XSLFTextBox box = inner.createTextBox();
        box.setAnchor(new Rectangle2D.Double(10, 10, 20, 20));

        GroupGeometryNormalizer.normalize(slide);

        assertRect(30, 30, 50, 50, inner.getAnchor());
        // echelle composee : 0,5 * 2 = 1 -> (30 + 10*1, 30 + 10*1, 20, 20)
        assertRect(40, 40, 20, 20, box.getAnchor());
    }

    @Test
    void normalize_leavesGroupWithoutScaleUntouched() {
        XSLFGroupShape group = slide.createGroup();
        group.setAnchor(new Rectangle2D.Double(10, 20, 100, 50));
        group.setInteriorAnchor(new Rectangle2D.Double(10, 20, 100, 50));
        XSLFTextBox box = group.createTextBox();
        box.setAnchor(new Rectangle2D.Double(15, 25, 30, 20));

        assertEquals(0, GroupGeometryNormalizer.normalize(slide));
        assertRect(15, 25, 30, 20, box.getAnchor());
    }
}
