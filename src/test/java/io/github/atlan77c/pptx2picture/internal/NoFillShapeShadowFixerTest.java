package io.github.atlan77c.pptx2picture.internal;

import org.apache.poi.xslf.usermodel.XMLSlideShow;
import org.apache.poi.xslf.usermodel.XSLFSlide;
import org.apache.poi.xslf.usermodel.XSLFTextBox;
import org.apache.xmlbeans.XmlCursor;
import org.apache.xmlbeans.XmlException;
import org.apache.xmlbeans.XmlObject;
import org.junit.jupiter.api.AfterEach;
import org.junit.jupiter.api.BeforeEach;
import org.junit.jupiter.api.Test;
import org.openxmlformats.schemas.presentationml.x2006.main.CTShape;

import java.awt.Color;
import java.awt.geom.Rectangle2D;
import java.io.IOException;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertNotNull;
import static org.junit.jupiter.api.Assertions.assertTrue;

class NoFillShapeShadowFixerTest {

    private XMLSlideShow ppt;
    private XSLFSlide slide;
    private XSLFTextBox box;

    @BeforeEach
    void setUp() throws XmlException {
        ppt = new XMLSlideShow();
        slide = ppt.createSlide();
        box = slide.createTextBox();
        box.setAnchor(new Rectangle2D.Double(10, 10, 200, 100));
        box.setText("texte");
        XmlObject frag = XmlObject.Factory.parse("<a:effectLst xmlns:a='http://schemas.openxmlformats.org/drawingml/2006/main'>"
                + "<a:outerShdw blurRad='50800' dist='88900' dir='3240000'><a:srgbClr val='336699'/></a:outerShdw></a:effectLst>");
        XmlCursor src = frag.newCursor();
        src.toFirstChild();
        XmlCursor dst = ((CTShape) box.getXmlObject()).getSpPr().newCursor();
        dst.toEndToken();
        src.copyXml(dst);
        src.dispose();
        dst.dispose();
    }

    @AfterEach
    void tearDown() throws IOException {
        ppt.close();
    }

    @Test
    void fixShadows_removesTheShadowOfATextShapeWithoutFillOrLine() {
        assertNotNull(box.getShadow());
        assertEquals(1, NoFillShapeShadowFixer.fixShadows(slide));
        assertEquals(null, box.getShadow());
    }

    @Test
    void fixShadows_keepsTheShadowOfAFilledShape() {
        box.setFillColor(Color.YELLOW);
        assertEquals(0, NoFillShapeShadowFixer.fixShadows(slide));
        assertTrue(box.getShadow() != null);
    }
}
