package io.github.atlan77c.pptx2picture;

import io.github.atlan77c.pptx2picture.internal.SmallCapsFixer;
import org.apache.poi.sl.usermodel.TextRun;
import org.apache.poi.xslf.usermodel.XMLSlideShow;
import org.apache.poi.xslf.usermodel.XSLFSlide;
import org.apache.poi.xslf.usermodel.XSLFTextBox;
import org.apache.poi.xslf.usermodel.XSLFTextParagraph;
import org.apache.poi.xslf.usermodel.XSLFTextRun;
import org.junit.jupiter.api.Test;
import org.openxmlformats.schemas.drawingml.x2006.main.CTRegularTextRun;
import org.openxmlformats.schemas.drawingml.x2006.main.STTextCapsType;

import java.util.List;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertTrue;

/** POI rend cap="small" en minuscules ; SmallCapsFixer doit produire des capitales reduites (80 %). */
class SmallCapsFixerTest {

    private static void setSmallCaps(XSLFTextRun run) {
        ((CTRegularTextRun) run.getXmlObject()).getRPr().setCap(STTextCapsType.SMALL);
    }

    @Test
    void mixedCaseRunIsSplitIntoFullSizeCapitalsAndReducedCapitals() throws Exception {
        try (XMLSlideShow ppt = new XMLSlideShow()) {
            XSLFSlide slide = ppt.createSlide();
            XSLFTextBox box = slide.createTextBox();
            XSLFTextParagraph p = box.addNewTextParagraph();

            XSLFTextRun r1 = p.addNewTextRun();
            r1.setText("Regle si donnee ");
            r1.setFontSize(12.0);
            r1.setBold(true);
            setSmallCaps(r1);
            XSLFTextRun r2 = p.addNewTextRun();
            r2.setText("absente");
            r2.setFontSize(12.0);
            setSmallCaps(r2);
            XSLFTextRun r3 = p.addNewTextRun();
            r3.setText(" fin");
            r3.setFontSize(12.0);

            assertTrue(SmallCapsFixer.fixSmallCaps(slide) > 0);

            List<XSLFTextRun> runs = p.getTextRuns();
            StringBuilder text = new StringBuilder();
            for (XSLFTextRun r : runs) {
                text.append(r.getRawText());
                assertTrue(r.getRawText().isEmpty() || r.getTextCap() != TextRun.TextCap.SMALL,
                        "plus aucun run non vide en petites majuscules");
            }
            assertEquals("REGLE SI DONNEE ABSENTE fin", text.toString());

            XSLFTextRun first = runs.get(0);
            assertEquals("R", first.getRawText());
            assertEquals(12.0, first.getFontSize(), 0.001);
            assertTrue(first.isBold());
            boolean foundReduced = false;
            for (XSLFTextRun r : runs) {
                if (r.getRawText().startsWith("EGLE")) {
                    foundReduced = true;
                    assertEquals(9.6, r.getFontSize(), 0.001);
                    assertTrue(r.isBold(), "le gras est conserve sur le segment reduit");
                }
            }
            assertTrue(foundReduced);
        }
    }

    @Test
    void paragraphWithoutSmallCapsIsUntouched() throws Exception {
        try (XMLSlideShow ppt = new XMLSlideShow()) {
            XSLFSlide slide = ppt.createSlide();
            XSLFTextBox box = slide.createTextBox();
            XSLFTextParagraph p = box.addNewTextParagraph();
            XSLFTextRun r = p.addNewTextRun();
            r.setText("Texte normal");
            assertEquals(0, SmallCapsFixer.fixSmallCaps(slide));
            assertEquals("Texte normal", p.getTextRuns().get(0).getRawText());
        }
    }
}
