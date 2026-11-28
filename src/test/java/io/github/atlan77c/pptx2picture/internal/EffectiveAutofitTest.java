package io.github.atlan77c.pptx2picture.internal;

import org.apache.poi.sl.usermodel.TextShape;
import org.apache.poi.xslf.usermodel.SlideLayout;
import org.apache.poi.xslf.usermodel.XMLSlideShow;
import org.apache.poi.xslf.usermodel.XSLFShape;
import org.apache.poi.xslf.usermodel.XSLFSlide;
import org.apache.poi.xslf.usermodel.XSLFSlideLayout;
import org.apache.poi.xslf.usermodel.XSLFTextShape;
import org.junit.jupiter.api.AfterEach;
import org.junit.jupiter.api.BeforeEach;
import org.junit.jupiter.api.Test;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTextBodyProperties;
import org.openxmlformats.schemas.presentationml.x2006.main.CTShape;

import java.io.IOException;

import static org.junit.jupiter.api.Assertions.assertEquals;

/** Autofit herite de la mise en page : voir {@link OverflowAwareTextFitter#effectiveAutofit}. */
class EffectiveAutofitTest {

    private XMLSlideShow ppt;
    private XSLFSlide slide;
    private XSLFTextShape slideShape;
    private XSLFTextShape layoutShape;

    @BeforeEach
    void setUp() {
        ppt = new XMLSlideShow();
        XSLFSlideLayout layout = ppt.getSlideMasters().get(0).getLayout(SlideLayout.TITLE_AND_CONTENT);
        slide = ppt.createSlide(layout);
        XSLFTextShape[] holders = slide.getPlaceholders();
        slideShape = holders[holders.length - 1]; // le corps de texte
        long idx = ph(slideShape);
        layoutShape = null;
        for (XSLFShape s : layout.getShapes()) {
            if (s instanceof XSLFTextShape && s.getXmlObject() instanceof CTShape && ph(s) == idx) {
                layoutShape = (XSLFTextShape) s;
            }
        }
    }

    private static long ph(XSLFShape s) {
        return ((CTShape) s.getXmlObject()).getNvSpPr().getNvPr().getPh().getIdx();
    }

    @AfterEach
    void tearDown() throws IOException {
        ppt.close();
    }

    private static CTTextBodyProperties bodyPr(XSLFTextShape s) {
        return ((CTShape) s.getXmlObject()).getTxBody().getBodyPr();
    }

    private static void clear(CTTextBodyProperties b) {
        if (b.isSetNoAutofit()) {
            b.unsetNoAutofit();
        }
        if (b.isSetNormAutofit()) {
            b.unsetNormAutofit();
        }
        if (b.isSetSpAutoFit()) {
            b.unsetSpAutoFit();
        }
    }

    @Test
    void layoutNoAutofit_makesTheSlideShapeNoAutofit() {
        clear(bodyPr(slideShape));
        clear(bodyPr(layoutShape));
        bodyPr(layoutShape).addNewNoAutofit();
        assertEquals(TextShape.TextAutofit.NONE, OverflowAwareTextFitter.effectiveAutofit(slideShape));
    }

    @Test
    void layoutNormAutofit_keepsTheShrinkBehaviour() {
        clear(bodyPr(slideShape));
        clear(bodyPr(layoutShape));
        bodyPr(layoutShape).addNewNormAutofit();
        assertEquals(TextShape.TextAutofit.NORMAL, OverflowAwareTextFitter.effectiveAutofit(slideShape));
    }

    @Test
    void localNormAutofit_winsOverTheLayout() {
        clear(bodyPr(layoutShape));
        bodyPr(layoutShape).addNewNoAutofit();
        clear(bodyPr(slideShape));
        bodyPr(slideShape).addNewNormAutofit();
        assertEquals(TextShape.TextAutofit.NORMAL, OverflowAwareTextFitter.effectiveAutofit(slideShape));
    }

    @Test
    void localNoAutofit_isReturnedAsIs() {
        clear(bodyPr(slideShape));
        bodyPr(slideShape).addNewNoAutofit();
        assertEquals(TextShape.TextAutofit.NONE, OverflowAwareTextFitter.effectiveAutofit(slideShape));
    }
}
