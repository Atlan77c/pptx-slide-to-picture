package io.github.atlan77c.pptx2picture.internal;

import org.apache.poi.xslf.usermodel.XMLSlideShow;
import org.apache.poi.xslf.usermodel.XSLFSlide;
import org.apache.poi.xslf.usermodel.XSLFTable;
import org.apache.poi.xslf.usermodel.XSLFTableCell;
import org.apache.poi.xslf.usermodel.XSLFTableRow;
import org.junit.jupiter.api.AfterEach;
import org.junit.jupiter.api.BeforeEach;
import org.junit.jupiter.api.Test;

import java.awt.Graphics2D;
import java.awt.geom.Rectangle2D;
import java.awt.image.BufferedImage;
import java.io.IOException;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertTrue;

/** POI ajoute 2 pt apres chaque colonne et chaque ligne ; les cellules doivent etre jointives. */
class TableCellSpacingTest {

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

    private XSLFTable table(int rows, int cols) {
        XSLFTable t = slide.createTable(rows, cols);
        t.setAnchor(new Rectangle2D.Double(10, 10, 100.0 * cols, 30.0 * rows));
        for (int c = 0; c < cols; c++) t.setColumnWidth(c, 100);
        for (XSLFTableRow r : t.getRows()) r.setHeight(30);
        return t;
    }

    @Test
    void cellsAreContiguousAfterUpdateAnchors() {
        XSLFTable t = table(3, 2);
        TableCellLineSpacingFixer.updateAnchors(t);
        double[] x = {10, 110};
        double[] y = {10, 40, 70};
        for (int r = 0; r < 3; r++) {
            for (int c = 0; c < 2; c++) {
                Rectangle2D a = t.getCell(r, c).getAnchor();
                assertEquals(x[c], a.getX(), 0.01, "x " + r + "," + c);
                assertEquals(y[r], a.getY(), 0.01, "y " + r + "," + c);
                assertEquals(100, a.getWidth(), 0.01);
                assertEquals(30, a.getHeight(), 0.01);
            }
        }
    }

    @Test
    void mergedCellSpansWithoutGap() {
        XSLFTable t = table(2, 3);
        t.mergeCells(0, 0, 0, 1);
        TableCellLineSpacingFixer.updateAnchors(t);
        Rectangle2D merged = t.getCell(0, 0).getAnchor();
        assertEquals(10, merged.getX(), 0.01);
        assertEquals(200, merged.getWidth(), 0.01);
        assertEquals(210, t.getCell(0, 2).getAnchor().getX(), 0.01);
    }

    @Test
    void applyRowHeightsPlacesRowsContiguously() {
        XSLFTable t = table(3, 2);
        TableCellLineSpacingFixer.applyRowHeights(t, new double[] {20, 50, 30});
        assertEquals(10, t.getCell(0, 0).getAnchor().getY(), 0.01);
        assertEquals(30, t.getCell(1, 0).getAnchor().getY(), 0.01);
        assertEquals(80, t.getCell(2, 1).getAnchor().getY(), 0.01);
        assertEquals(50, t.getCell(1, 1).getAnchor().getHeight(), 0.01);
        assertEquals(110, t.getCell(2, 1).getAnchor().getX(), 0.01);
    }

    /** Une ligne trop basse pour son texte reel est agrandie, au detriment du jeu des autres lignes. */
    @Test
    void rowTooLowForItsTextIsGrown() {
        XSLFTable t = table(2, 1);
        t.getCell(0, 0).setText("Un texte assez long pour passer sur plusieurs lignes dans une cellule etroite de cent points");
        t.getCell(1, 0).setText("x");
        t.getRows().get(0).setHeight(5);
        t.getRows().get(1).setHeight(5);
        BufferedImage img = new BufferedImage(10, 10, BufferedImage.TYPE_INT_ARGB);
        Graphics2D g = img.createGraphics();
        try {
            TableCellLineSpacingFixer.applyRowHeights(t, new double[] {15, 100});
            java.util.List<XSLFTableCell> cells = TableCellLineSpacingFixer.collectCellsWithVisibleText(t);
            Rectangle2D frame = t.getAnchor();
            TableCellLineSpacingFixer.fitRowsToRealTextHeight(t, cells, g, frame, 115);
            double need = OverflowAwareTextFitter.measureTextHeightSafely(t.getCell(0, 0), g);
            Rectangle2D a0 = t.getCell(0, 0).getAnchor();
            Rectangle2D a1 = t.getCell(1, 0).getAnchor();
            assertTrue(a0.getHeight() + 0.5 >= need, "ligne 0 : " + a0.getHeight() + " < " + need);
            assertEquals(a0.getY() + a0.getHeight(), a1.getY(), 0.01);
            assertTrue(a0.getHeight() + a1.getHeight() <= 115.5, "le total ne depasse pas la hauteur declaree");
        } finally {
            g.dispose();
        }
    }
}
