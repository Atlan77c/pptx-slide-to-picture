package io.github.atlan77c.pptx2picture.internal;

import org.apache.poi.sl.usermodel.TableCell.BorderEdge;
import org.apache.poi.xslf.usermodel.XMLSlideShow;
import org.apache.poi.xslf.usermodel.XSLFSlide;
import org.apache.poi.xslf.usermodel.XSLFTable;
import org.apache.xmlbeans.XmlCursor;
import org.apache.xmlbeans.XmlObject;
import org.junit.jupiter.api.AfterEach;
import org.junit.jupiter.api.BeforeEach;
import org.junit.jupiter.api.Test;

import javax.xml.namespace.QName;
import java.awt.Color;
import java.awt.geom.Rectangle2D;
import java.io.IOException;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertTrue;

/** POI ignore les bordures du style de tableau : elles doivent etre recopiees dans les cellules. */
class TableStyleBorderFixerTest {

    private static final String A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static final String STYLE_ID = "{11111111-2222-3333-4444-555555555555}";

    private XMLSlideShow ppt;
    private XSLFSlide slide;

    @BeforeEach
    void setUp() throws Exception {
        ppt = new XMLSlideShow();
        slide = ppt.createSlide();
        String ln1 = "<a:ln w='12700' cmpd='sng'><a:solidFill><a:srgbClr val='FFFFFF'/></a:solidFill></a:ln>";
        String ln3 = "<a:ln w='38100' cmpd='sng'><a:solidFill><a:srgbClr val='FFFFFF'/></a:solidFill></a:ln>";
        String xml = "<a:tblStyle xmlns:a='" + A + "' styleId='" + STYLE_ID + "' styleName='t'>"
                + "<a:wholeTbl><a:tcStyle><a:tcBdr>"
                + "<a:left>" + ln1 + "</a:left><a:right>" + ln1 + "</a:right><a:top>" + ln1 + "</a:top>"
                + "<a:bottom>" + ln1 + "</a:bottom><a:insideH>" + ln1 + "</a:insideH><a:insideV>" + ln1 + "</a:insideV>"
                + "</a:tcBdr></a:tcStyle></a:wholeTbl>"
                + "<a:firstRow><a:tcStyle><a:tcBdr><a:bottom>" + ln3 + "</a:bottom></a:tcBdr></a:tcStyle></a:firstRow>"
                + "</a:tblStyle>";
        XmlObject styleXml = XmlObject.Factory.parse(xml);
        try (XmlCursor dst = ppt.getTableStyles().getXmlObject().newCursor();
             XmlCursor src = styleXml.newCursor()) {
            dst.toEndToken();
            src.toFirstChild();
            src.copyXml(dst);
        }
    }

    @AfterEach
    void tearDown() throws IOException {
        ppt.close();
    }

    private XSLFTable table() {
        XSLFTable t = slide.createTable(2, 2);
        t.setAnchor(new Rectangle2D.Double(10, 10, 200, 60));
        // createTable ecrit des bordures noFill explicites dans chaque cellule : on les retire
        for (XmlObject tcPr : t.getXmlObject().selectPath("declare namespace a='" + A + "'; .//a:tcPr")) {
            for (XmlObject child : tcPr.selectPath("./*")) {
                try (XmlCursor c = child.newCursor()) {
                    c.removeXml();
                }
            }
        }
        XmlObject tblPr = t.getXmlObject().selectPath("declare namespace a='" + A + "'; .//a:tbl/a:tblPr")[0];
        try (XmlCursor c = tblPr.newCursor()) {
            c.setAttributeText(new QName("firstRow"), "1");
            if (c.toFirstChild()) { // supprime un eventuel id de style par defaut
                do {
                    if ("tableStyleId".equals(c.getName().getLocalPart())) {
                        c.removeXml();
                        break;
                    }
                } while (c.toNextSibling());
            }
        }
        try (XmlCursor c = tblPr.newCursor()) {
            c.toEndToken();
            c.beginElement(new QName(A, "tableStyleId"));
            c.insertChars(STYLE_ID);
        }
        return t;
    }

    @Test
    void styleBordersAreCopiedToCells() {
        XSLFTable t = table();
        assertTrue(TableStyleBorderFixer.applyStyleBorders(slide) > 0);
        assertEquals(1.0, t.getCell(0, 0).getBorderWidth(BorderEdge.left), 0.001);
        assertEquals(1.0, t.getCell(0, 1).getBorderWidth(BorderEdge.left), 0.001);
        assertEquals(1.0, t.getCell(1, 1).getBorderWidth(BorderEdge.right), 0.001);
        assertEquals(Color.WHITE, t.getCell(0, 1).getBorderColor(BorderEdge.left));
    }

    @Test
    void firstRowBottomBorderIsSharedByBothCells() {
        XSLFTable t = table();
        TableStyleBorderFixer.applyStyleBorders(slide);
        assertEquals(3.0, t.getCell(0, 0).getBorderWidth(BorderEdge.bottom), 0.001);
        assertEquals(3.0, t.getCell(1, 0).getBorderWidth(BorderEdge.top), 0.001);
    }

    @Test
    void explicitCellBorderIsKept() {
        XSLFTable t = table();
        t.getCell(1, 1).setBorderWidth(BorderEdge.left, 5);
        t.getCell(1, 1).setBorderColor(BorderEdge.left, Color.RED);
        TableStyleBorderFixer.applyStyleBorders(slide);
        assertEquals(5.0, t.getCell(1, 1).getBorderWidth(BorderEdge.left), 0.001);
        assertEquals(Color.RED, t.getCell(1, 1).getBorderColor(BorderEdge.left));
        assertEquals(1.0, t.getCell(1, 1).getBorderWidth(BorderEdge.right), 0.001);
    }

    @Test
    void unknownStyleChangesNothing() {
        XSLFTable t = table();
        XmlObject id = t.getXmlObject().selectPath("declare namespace a='" + A + "'; .//a:tableStyleId")[0];
        try (XmlCursor c = id.newCursor()) {
            c.setTextValue("{99999999-9999-9999-9999-999999999999}");
        }
        assertEquals(0, TableStyleBorderFixer.applyStyleBorders(slide));
    }
}
