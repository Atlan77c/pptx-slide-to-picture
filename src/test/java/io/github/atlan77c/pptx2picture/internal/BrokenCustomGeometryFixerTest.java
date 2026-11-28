package io.github.atlan77c.pptx2picture.internal;

import org.apache.poi.xslf.usermodel.XMLSlideShow;
import org.apache.poi.xslf.usermodel.XSLFFreeformShape;
import org.apache.poi.xslf.usermodel.XSLFSlide;
import org.apache.xmlbeans.XmlCursor;
import org.apache.xmlbeans.XmlObject;
import org.junit.jupiter.api.AfterEach;
import org.junit.jupiter.api.BeforeEach;
import org.junit.jupiter.api.Test;
import org.openxmlformats.schemas.drawingml.x2006.main.CTShapeProperties;
import org.openxmlformats.schemas.presentationml.x2006.main.CTShape;

import java.awt.geom.Rectangle2D;
import java.io.IOException;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertTrue;

class BrokenCustomGeometryFixerTest {

    private static final String A = "http://schemas.openxmlformats.org/drawingml/2006/main";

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

    /** Forme libre dont les points du trace sont des noms de formules (illisible par POI). */
    private XSLFFreeformShape formulaShape(String path) throws Exception {
        XSLFFreeformShape f = slide.createFreeform();
        f.setAnchor(new Rectangle2D.Double(10, 10, 100, 40));
        CTShapeProperties sp = ((CTShape) f.getXmlObject()).getSpPr();
        sp.unsetCustGeom();
        String xml = "<a:custGeom xmlns:a='" + A + "'><a:avLst/><a:gdLst><a:gd name='f1' fmla='val 5400000'/>"
                + "<a:gd name='f2' fmla='val 100'/></a:gdLst><a:ahLst/><a:cxnLst/><a:rect l='0' t='0' r='r' b='b'/>"
                + "<a:pathLst>" + path + "</a:pathLst></a:custGeom>";
        XmlObject o = XmlObject.Factory.parse(xml);
        XmlCursor c = o.newCursor();
        c.toFirstChild();
        XmlCursor d = sp.newCursor();
        d.toEndToken();
        c.copyXml(d);
        c.dispose();
        d.dispose();
        return f;
    }

    private static final String ROUND_PATH = "<a:path><a:moveTo><a:pt x='f2' y='f2'/></a:moveTo>"
            + "<a:arcTo wR='f2' hR='f2' stAng='f1' swAng='f1'/><a:lnTo><a:pt x='f2' y='f2'/></a:lnTo>"
            + "<a:arcTo wR='f2' hR='f2' stAng='f1' swAng='f1'/><a:lnTo><a:pt x='f2' y='f2'/></a:lnTo>"
            + "<a:arcTo wR='f2' hR='f2' stAng='f1' swAng='f1'/><a:lnTo><a:pt x='f2' y='f2'/></a:lnTo>"
            + "<a:arcTo wR='f2' hR='f2' stAng='f1' swAng='f1'/><a:close/></a:path>";

    private static boolean pathIsReadable(XSLFFreeformShape f) {
        try {
            f.getPath();
            return true;
        } catch (RuntimeException e) {
            return false;
        }
    }

    @Test
    void fixGeometries_rewritesAnUnreadableRoundedRectangleSoThatPoiCanDrawIt() throws Exception {
        XSLFFreeformShape f = formulaShape(ROUND_PATH);
        assertFalse(pathIsReadable(f));
        assertEquals(1, BrokenCustomGeometryFixer.fixGeometries(slide));
        assertTrue(pathIsReadable(f));
        Rectangle2D b = f.getPath().getBounds2D();
        assertEquals(100.0, b.getWidth(), 0.5);
        assertEquals(40.0, b.getHeight(), 0.5);
    }

    @Test
    void fixGeometries_isIdempotent() throws Exception {
        formulaShape(ROUND_PATH);
        assertEquals(1, BrokenCustomGeometryFixer.fixGeometries(slide));
        assertEquals(0, BrokenCustomGeometryFixer.fixGeometries(slide));
    }

    @Test
    void fixGeometries_leavesAReadableFreeformUntouched() {
        XSLFFreeformShape f = slide.createFreeform();
        f.setAnchor(new Rectangle2D.Double(10, 10, 100, 40));
        f.setPath(new java.awt.geom.Path2D.Double(new Rectangle2D.Double(0, 0, 50, 20)));
        assertEquals(0, BrokenCustomGeometryFixer.fixGeometries(slide));
        assertTrue(pathIsReadable(f));
    }

    @Test
    void fixGeometries_leavesAnUnreadableShapeThatIsNotARoundedRectangle() throws Exception {
        XSLFFreeformShape f = formulaShape("<a:path><a:moveTo><a:pt x='f2' y='f2'/></a:moveTo>"
                + "<a:lnTo><a:pt x='f2' y='f2'/></a:lnTo><a:close/></a:path>");
        assertEquals(0, BrokenCustomGeometryFixer.fixGeometries(slide));
        assertFalse(pathIsReadable(f));
    }
}
