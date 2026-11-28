package io.github.atlan77c.pptx2picture.internal;

import org.apache.poi.xslf.usermodel.XMLSlideShow;
import org.apache.poi.xslf.usermodel.XSLFShape;
import org.apache.poi.xslf.usermodel.XSLFSlide;
import org.apache.poi.xslf.usermodel.XSLFTextShape;
import org.apache.poi.sl.usermodel.TextShape;
import org.junit.jupiter.api.AfterEach;
import org.junit.jupiter.api.BeforeEach;
import org.junit.jupiter.api.Test;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.util.Enumeration;
import java.util.List;
import java.util.zip.ZipEntry;
import java.util.zip.ZipFile;
import java.util.zip.ZipOutputStream;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertNotNull;
import static org.junit.jupiter.api.Assertions.assertNull;
import static org.junit.jupiter.api.Assertions.assertTrue;

class SmartArtDrawingExpanderTest {

    private static final String P = "http://schemas.openxmlformats.org/presentationml/2006/main";
    private static final String A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static final String DSP = "http://schemas.microsoft.com/office/drawing/2008/diagram";
    private static final String REL = "http://schemas.openxmlformats.org/package/2006/relationships";
    private static final String R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    private File plain;
    private File smart;

    @BeforeEach
    void setUp() throws IOException {
        plain = File.createTempFile("plain", ".pptx");
        try (XMLSlideShow ppt = new XMLSlideShow(); FileOutputStream out = new FileOutputStream(plain)) {
            ppt.createSlide();
            ppt.write(out);
        }
        smart = File.createTempFile("smart", ".pptx");
        injectSmartArt(plain, smart, drawingXml(true));
    }

    @AfterEach
    void tearDown() {
        plain.delete();
        smart.delete();
    }

    @Test
    void expandIfNeeded_returnsNullWhenTheFileHasNoSmartArt() {
        assertNull(SmartArtDrawingExpander.expandIfNeeded(plain));
    }

    @Test
    void expandIfNeeded_returnsNullForAnUnreadableFile() throws IOException {
        File junk = File.createTempFile("junk", ".pptx");
        Files.write(junk.toPath(), new byte[] {1, 2, 3});
        try {
            assertNull(SmartArtDrawingExpander.expandIfNeeded(junk));
        } finally {
            junit_delete(junk);
        }
    }

    @Test
    void expandIfNeeded_returnsNullWhenTheCachedDrawingHasNoShape() throws IOException {
        File empty = File.createTempFile("empty", ".pptx");
        try {
            injectSmartArt(plain, empty, "<dsp:drawing xmlns:dsp='" + DSP + "'><dsp:spTree/></dsp:drawing>");
            assertNull(SmartArtDrawingExpander.expandIfNeeded(empty));
        } finally {
            junit_delete(empty);
        }
    }

    @Test
    void expandIfNeeded_replacesTheFrameByTheCachedShapesShiftedByTheFrameOffset() throws IOException {
        byte[] expanded = SmartArtDrawingExpander.expandIfNeeded(smart);
        assertNotNull(expanded);
        try (XMLSlideShow ppt = new XMLSlideShow(new ByteArrayInputStream(expanded))) {
            List<XSLFShape> shapes = ppt.getSlides().get(0).getShapes();
            assertEquals(1, shapes.size()); // le cadre a disparu, une forme dessinee
            XSLFShape sp = shapes.get(0);
            assertEquals("Diagramme 5 [SmartArt 1]", sp.getShapeName());
            assertTrue(SmartArtDrawingExpander.isExpandedShape(sp));
            // cadre en (1 000 000 ; 500 000) EMU + forme en (200 000 ; 100 000) EMU
            assertEquals(1_200_000 / 12700.0, sp.getAnchor().getX(), 0.01);
            assertEquals(600_000 / 12700.0, sp.getAnchor().getY(), 0.01);
            assertEquals(1_000_000 / 12700.0, sp.getAnchor().getWidth(), 0.01);
        }
    }

    @Test
    void expandIfNeeded_keepsTheTextAndGivesItAnAutomaticShrink() throws IOException {
        byte[] expanded = SmartArtDrawingExpander.expandIfNeeded(smart);
        try (XMLSlideShow ppt = new XMLSlideShow(new ByteArrayInputStream(expanded))) {
            XSLFTextShape ts = (XSLFTextShape) ppt.getSlides().get(0).getShapes().get(0);
            assertTrue(ts.getText().startsWith("Forces"));
            assertEquals(TextShape.TextAutofit.NORMAL, ts.getTextAutofit());
        }
    }

    @Test
    void expandIfNeeded_givesAnEmptyParagraphItsOwnFontSizeAndNoBullet() throws IOException {
        byte[] expanded = SmartArtDrawingExpander.expandIfNeeded(smart);
        try (XMLSlideShow ppt = new XMLSlideShow(new ByteArrayInputStream(expanded))) {
            XSLFTextShape ts = (XSLFTextShape) ppt.getSlides().get(0).getShapes().get(0);
            org.apache.poi.xslf.usermodel.XSLFTextParagraph empty = ts.getTextParagraphs().get(2);
            assertEquals(1, empty.getTextRuns().size());
            assertEquals(7.0, empty.getTextRuns().get(0).getFontSize(), 0.01);
            assertFalse(empty.isBullet());
        }
    }

    @Test
    void isExpandedShape_isFalseForOrdinaryShapes() {
        try (XMLSlideShow ppt = new XMLSlideShow()) {
            XSLFSlide s = ppt.createSlide();
            assertFalse(SmartArtDrawingExpander.isExpandedShape(s.createTextBox()));
            assertFalse(SmartArtDrawingExpander.isExpandedShape(null));
        } catch (IOException e) {
            throw new IllegalStateException(e);
        }
    }

    // ------------------------------------------------------------------ outillage

    private static void junit_delete(File f) {
        f.delete();
    }

    private static String drawingXml(boolean withShape) {
        String sp = "<dsp:sp modelId='{1}'><dsp:nvSpPr><dsp:cNvPr id='0' name=''/><dsp:cNvSpPr/></dsp:nvSpPr>"
                + "<dsp:spPr><a:xfrm><a:off x='200000' y='100000'/><a:ext cx='1000000' cy='1000000'/></a:xfrm>"
                + "<a:prstGeom prst='roundRect'><a:avLst/></a:prstGeom>"
                + "<a:solidFill><a:srgbClr val='99BB55'/></a:solidFill></dsp:spPr>"
                + "<dsp:txBody><a:bodyPr lIns='34290' tIns='34290' rIns='34290' bIns='34290' anchor='t'><a:noAutofit/></a:bodyPr><a:lstStyle/>"
                + "<a:p><a:r><a:rPr lang='fr-FR' sz='900'/><a:t>Forces</a:t></a:r></a:p>"
                + "<a:p><a:pPr marL='57150' indent='-57150'><a:buChar char='&#8226;'/></a:pPr><a:r><a:rPr lang='fr-FR' sz='700'/><a:t>Un point fort</a:t></a:r></a:p>"
                + "<a:p><a:pPr marL='57150' indent='-57150'><a:buChar char='&#8226;'/></a:pPr><a:endParaRPr lang='fr-FR' sz='700'/></a:p>"
                + "<a:p><a:pPr marL='57150' indent='-57150'><a:buChar char='&#8226;'/></a:pPr><a:r><a:rPr lang='fr-FR' sz='700'/><a:t>Un autre</a:t></a:r></a:p>"
                + "</dsp:txBody>"
                + "<dsp:txXfrm><a:off x='230000' y='130000'/><a:ext cx='940000' cy='940000'/></dsp:txXfrm></dsp:sp>";
        return "<?xml version='1.0' encoding='UTF-8' standalone='yes'?><dsp:drawing xmlns:dsp='" + DSP + "' xmlns:a='" + A
                + "'><dsp:spTree><dsp:nvGrpSpPr><dsp:cNvPr id='0' name=''/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/>"
                + (withShape ? sp : "") + "</dsp:spTree></dsp:drawing>";
    }

    /** Recopie {@code in} dans {@code out} en y ajoutant un SmartArt (cadre + pieces data/drawing + relations). */
    private static void injectSmartArt(File in, File out, String drawing) throws IOException {
        String frame = "<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id='6' name='Diagramme 5'/><p:cNvGraphicFramePr/><p:nvPr/>"
                + "</p:nvGraphicFramePr><p:xfrm><a:off x='1000000' y='500000'/><a:ext cx='3000000' cy='3000000'/></p:xfrm>"
                + "<a:graphic><a:graphicData uri='http://schemas.openxmlformats.org/drawingml/2006/diagram'>"
                + "<dgm:relIds xmlns:dgm='http://schemas.openxmlformats.org/drawingml/2006/diagram' xmlns:r='" + R
                + "' r:dm='rIdDm' r:lo='rIdLo' r:qs='rIdQs' r:cs='rIdCs'/></a:graphicData></a:graphic></p:graphicFrame>";
        String data = "<?xml version='1.0' encoding='UTF-8'?><dgm:dataModel xmlns:dgm='http://schemas.openxmlformats.org/drawingml/2006/diagram'"
                + " xmlns:a='" + A + "'><dgm:extLst><a:ext uri='http://schemas.microsoft.com/office/drawing/2008/diagram'>"
                + "<dsp:dataModelExt xmlns:dsp='" + DSP + "' relId='rIdDr' minVer='http://schemas.openxmlformats.org/drawingml/2006/diagram'/>"
                + "</a:ext></dgm:extLst></dgm:dataModel>";
        try (ZipFile zip = new ZipFile(in); ZipOutputStream zo = new ZipOutputStream(new FileOutputStream(out))) {
            Enumeration<? extends ZipEntry> en = zip.entries();
            while (en.hasMoreElements()) {
                ZipEntry e = en.nextElement();
                byte[] bytes;
                try (InputStream is = zip.getInputStream(e)) {
                    bytes = is.readAllBytes();
                }
                String name = e.getName();
                if (name.equals("ppt/slides/slide1.xml")) {
                    String s = new String(bytes, StandardCharsets.UTF_8);
                    s = s.replace("</p:spTree>", frame + "</p:spTree>");
                    bytes = s.getBytes(StandardCharsets.UTF_8);
                } else if (name.equals("ppt/slides/_rels/slide1.xml.rels")) {
                    String s = new String(bytes, StandardCharsets.UTF_8);
                    String ms = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
                    s = s.replace("</Relationships>",
                            "<Relationship Id='rIdDm' Type='" + ms + "diagramData' Target='../diagrams/data1.xml'/>"
                                    + "<Relationship Id='rIdDr' Type='http://schemas.microsoft.com/office/2007/relationships/diagramDrawing' Target='../diagrams/drawing1.xml'/>"
                                    + "</Relationships>");
                    bytes = s.getBytes(StandardCharsets.UTF_8);
                } else if (name.equals("[Content_Types].xml")) {
                    String s = new String(bytes, StandardCharsets.UTF_8);
                    s = s.replace("</Types>",
                            "<Override PartName='/ppt/diagrams/data1.xml' ContentType='application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml'/>"
                                    + "<Override PartName='/ppt/diagrams/drawing1.xml' ContentType='application/vnd.ms-office.drawingml.diagramDrawing+xml'/></Types>");
                    bytes = s.getBytes(StandardCharsets.UTF_8);
                }
                zo.putNextEntry(new ZipEntry(name));
                zo.write(bytes);
                zo.closeEntry();
            }
            zo.putNextEntry(new ZipEntry("ppt/diagrams/data1.xml"));
            zo.write(data.getBytes(StandardCharsets.UTF_8));
            zo.closeEntry();
            zo.putNextEntry(new ZipEntry("ppt/diagrams/drawing1.xml"));
            zo.write(drawing.getBytes(StandardCharsets.UTF_8));
            zo.closeEntry();
        }
    }
}
