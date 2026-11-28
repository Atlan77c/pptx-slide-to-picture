package io.github.atlan77c.pptx2picture.internal;

import org.apache.poi.xslf.usermodel.XMLSlideShow;
import org.apache.poi.xslf.usermodel.XSLFGroupShape;
import org.apache.poi.xslf.usermodel.XSLFShape;
import org.apache.poi.xslf.usermodel.XSLFSlide;
import org.apache.poi.xslf.usermodel.XSLFTable;
import org.apache.poi.xslf.usermodel.XSLFTableCell;
import org.apache.xmlbeans.XmlCursor;
import org.apache.xmlbeans.XmlObject;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTableStyle;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

import javax.xml.namespace.QName;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.List;

/**
 * Applique aux cellules les <b>bordures definies par le style de tableau</b>
 * ({@code ppt/tableStyles.xml}, {@code <a:tcBdr>}), que POI ignore : il ne lit que les
 * bordures ecrites dans la cellule ({@code <a:tcPr><a:lnL…>}).
 *
 * <p>Cas typique : les styles « Style moyen 2 » de PowerPoint separent les cellules par un
 * trait blanc de 1 pt (3 pt sous la ligne d'en-tete). Sans ce correctif, ce trait n'est
 * jamais dessine ; avant {@link TableCellLineSpacingFixer#removeCellSpacing}, l'ecart parasite
 * de 2 pt ajoute par POI en tenait lieu, de facon fausse (trop large et cumulatif).
 *
 * <p>Priorite, comme dans PowerPoint : {@code wholeTbl} &lt; bandes &lt; premiere/derniere
 * colonne &lt; premiere/derniere ligne. Une bordure deja declaree dans la cellule (meme
 * {@code noFill}) n'est jamais modifiee. Sur une arete partagee par deux cellules, la
 * bordure la plus epaisse est retenue pour les deux.
 *
 * <p>Le XML est manipule de facon generique (XmlBeans) car le jar {@code poi-ooxml-lite}
 * ne contient pas les types {@code CTTableCellBorderStyle} / {@code CTThemeableLineStyle}.
 */
public final class TableStyleBorderFixer {

    private static final Logger LOG = LoggerFactory.getLogger(TableStyleBorderFixer.class);

    private static final String NS = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static final String DECL = "declare namespace a='" + NS + "'; ";
    private static final double DEFAULT_WIDTH_EMU = 12700;
    /** Ordre des enfants de {@code a:tcPr} concernant les bordures (schema DrawingML). */
    private static final List<String> H_OWNERS = Arrays.asList("firstRow", "lastRow");
    private static final List<String> V_OWNERS = Arrays.asList("firstCol", "lastCol");
    private static final List<String> LINE_ORDER = Arrays.asList("lnL", "lnR", "lnT", "lnB", "lnTlToBr", "lnBlToTr");

    private TableStyleBorderFixer() {
    }

    /** @return le nombre de bordures de cellule ajoutees. */
    public static int applyStyleBorders(XSLFSlide slide) {
        XMLSlideShow ppt = slide.getSlideShow();
        if (ppt == null || ppt.getTableStyles() == null) {
            return 0;
        }
        List<XSLFTable> tables = new ArrayList<>();
        collect(slide.getShapes(), tables);
        int count = 0;
        for (XSLFTable table : tables) {
            try {
                count += applyToTable(table, ppt);
            } catch (RuntimeException e) {
                LOG.debug("Bordures de style de tableau ignorees : {}", e.toString());
            }
        }
        return count;
    }

    private static void collect(List<XSLFShape> shapes, List<XSLFTable> out) {
        for (XSLFShape s : shapes) {
            if (s instanceof XSLFTable t) {
                out.add(t);
            } else if (s instanceof XSLFGroupShape g) {
                collect(g.getShapes(), out);
            }
        }
    }

    static int applyToTable(XSLFTable table, XMLSlideShow ppt) {
        XmlObject[] tblPrs = table.getXmlObject().selectPath(DECL + ".//a:tbl/a:tblPr");
        if (tblPrs.length == 0) {
            return 0;
        }
        XmlObject tblPr = tblPrs[0];
        XmlObject[] ids = tblPr.selectPath(DECL + "./a:tableStyleId");
        if (ids.length == 0) {
            return 0;
        }
        String id = text(ids[0]).trim();
        XmlObject style = null;
        // lecture directe du XML (getStyles() est une liste figee a l'ouverture du fichier)
        for (CTTableStyle s : ppt.getTableStyles().getXmlObject().getTblStyleArray()) {
            if (id.equalsIgnoreCase(s.getStyleId())) {
                style = s;
                break;
            }
        }
        if (style == null) {
            return 0;
        }
        boolean firstRow = flag(tblPr, "firstRow");
        boolean lastRow = flag(tblPr, "lastRow");
        boolean firstCol = flag(tblPr, "firstCol");
        boolean lastCol = flag(tblPr, "lastCol");
        boolean bandRow = flag(tblPr, "bandRow");
        boolean bandCol = flag(tblPr, "bandCol");

        int nRows = table.getNumberOfRows();
        int nCols = table.getNumberOfColumns();
        if (nRows == 0 || nCols == 0) {
            return 0;
        }
        // v[r][c] : arete verticale a gauche de la colonne c ; h[r][c] : arete horizontale au-dessus de la ligne r
        Ln[][] v = new Ln[nRows][nCols + 1];
        Ln[][] h = new Ln[nRows + 1][nCols];
        for (int r = 0; r < nRows; r++) {
            for (int c = 0; c < nCols; c++) {
                List<String> parts = new ArrayList<>();
                parts.add("wholeTbl");
                if (bandRow && !(firstRow && r == 0)) {
                    parts.add(((firstRow ? r - 1 : r) % 2 == 0) ? "band1H" : "band2H");
                }
                if (bandCol && !(firstCol && c == 0)) {
                    parts.add(((firstCol ? c - 1 : c) % 2 == 0) ? "band1V" : "band2V");
                }
                if (firstCol && c == 0) {
                    parts.add("firstCol");
                }
                if (lastCol && c == nCols - 1) {
                    parts.add("lastCol");
                }
                if (firstRow && r == 0) {
                    parts.add("firstRow");
                }
                if (lastRow && r == nRows - 1) {
                    parts.add("lastRow");
                }
                v[r][c] = thicker(v[r][c], resolve(style, parts, "left", "insideV", c == 0, V_OWNERS));
                v[r][c + 1] = thicker(v[r][c + 1], resolve(style, parts, "right", "insideV", c == nCols - 1, V_OWNERS));
                h[r][c] = thicker(h[r][c], resolve(style, parts, "top", "insideH", r == 0, H_OWNERS));
                h[r + 1][c] = thicker(h[r + 1][c], resolve(style, parts, "bottom", "insideH", r == nRows - 1, H_OWNERS));
            }
        }
        int added = 0;
        for (int r = 0; r < nRows; r++) {
            for (int c = 0; c < nCols; c++) {
                XSLFTableCell cell = table.getCell(r, c);
                if (cell == null) {
                    continue;
                }
                XmlObject tc = cell.getXmlObject();
                added += addLine(tc, "lnL", v[r][c]);
                added += addLine(tc, "lnR", v[r][c + 1]);
                added += addLine(tc, "lnT", h[r][c]);
                added += addLine(tc, "lnB", h[r + 1][c]);
            }
        }
        return added;
    }

    /** Copie {@code ln} sous {@code a:tcPr/<name>} (cree {@code tcPr} si besoin) si la cellule n'a pas deja cette bordure. */
    private static int addLine(XmlObject tc, String name, Ln ln) {
        if (ln == null) {
            return 0;
        }
        XmlObject[] tcPrs = tc.selectPath(DECL + "./a:tcPr");
        if (tcPrs.length == 0) {
            try (XmlCursor cur = tc.newCursor()) {
                cur.toEndToken(); // tcPr est le dernier enfant de a:tc (apres txBody)
                cur.insertElement(new QName(NS, "tcPr"));
            }
            tcPrs = tc.selectPath(DECL + "./a:tcPr");
        }
        XmlObject tcPr = tcPrs[0];
        if (tcPr.selectPath(DECL + "./a:" + name).length > 0) {
            return 0;
        }
        int myRank = LINE_ORDER.indexOf(name);
        try (XmlCursor cur = tcPr.newCursor()) {
            boolean placed = false;
            if (cur.toFirstChild()) {
                do {
                    int rank = LINE_ORDER.indexOf(cur.getName().getLocalPart());
                    if (rank < 0 || rank > myRank) { // premier enfant "posterieur" : on s'insere avant lui
                        placed = true;
                        break;
                    }
                } while (cur.toNextSibling());
            }
            if (!placed) {
                // la boucle a pu laisser le curseur sur un enfant : on repart du conteneur
                cur.toCursor(tcPr.newCursor());
                cur.toEndToken();
            }
            // beginElement place le curseur juste apres le debut du nouvel element
            cur.beginElement(new QName(NS, name));
            copyContent(ln.at, cur);
        }
        return 1;
    }

    /** Recopie attributs puis enfants de {@code src} (a:ln) dans l'element ou se trouve {@code dst} (juste apres son debut). */
    private static void copyContent(XmlCursor src, XmlCursor dst) {
        try (XmlCursor a = src.newCursor()) {
            if (a.toFirstAttribute()) {
                do {
                    dst.insertAttributeWithValue(a.getName(), a.getTextValue());
                } while (a.toNextAttribute());
            }
        }
        try (XmlCursor ch = src.newCursor()) {
            if (ch.toFirstChild()) {
                do {
                    ch.copyXml(dst);
                } while (ch.toNextSibling());
            }
        }
    }

    /** Bordure {@code a:ln} retenue : position dans le XML du style (curseur) et epaisseur en EMU. */
    private static final class Ln {
        final XmlCursor at;
        final double w;

        Ln(XmlCursor at, double w) {
            this.at = at;
            this.w = w;
        }
    }

    /**
     * Bordure la plus prioritaire declaree pour l'arete donnee, ou null (aucune / noFill).
     * Navigation par curseurs : {@code selectPath} instancie les types XmlBeans de tout le
     * chemin, dont certains manquent dans {@code poi-ooxml-lite}.
     */
    private static Ln resolve(XmlObject style, List<String> parts, String outerKey, String innerKey,
                              boolean tableOuter, List<String> owners) {
        Ln found = null;
        for (String part : parts) {
            // firstRow/lastRow (resp. firstCol/lastCol) possedent leurs aretes haute/basse (resp. gauche/droite)
            String edge = (owners.contains(part) || tableOuter) ? outerKey : innerKey;
            XmlCursor cur = style.newCursor();
            boolean ok = true;
            for (String step : new String[] {part, "tcStyle", "tcBdr", edge, "ln"}) {
                if (!childOf(cur, step)) {
                    ok = false;
                    break;
                }
            }
            if (!ok) {
                cur.dispose();
                continue;
            }
            found = new Ln(cur, width(cur));
        }
        if (found == null) {
            return null;
        }
        XmlCursor probe = found.at.newCursor();
        try {
            return childOf(probe, "noFill") ? null : found;
        } finally {
            probe.dispose();
        }
    }

    private static boolean childOf(XmlCursor cur, String local) {
        if (!cur.toFirstChild()) {
            return false;
        }
        do {
            if (local.equals(cur.getName().getLocalPart())) {
                return true;
            }
        } while (cur.toNextSibling());
        return false;
    }

    private static Ln thicker(Ln a, Ln b) {
        if (a == null) {
            return b;
        }
        if (b == null) {
            return a;
        }
        return b.w > a.w ? b : a;
    }

    private static double width(XmlCursor ln) {
        String w = ln.getAttributeText(new QName("w"));
        try {
            return w == null ? DEFAULT_WIDTH_EMU : Double.parseDouble(w);
        } catch (NumberFormatException e) {
            return DEFAULT_WIDTH_EMU;
        }
    }

    private static boolean flag(XmlObject o, String attr) {
        try (XmlCursor c = o.newCursor()) {
            String v = c.getAttributeText(new QName(attr));
            return "1".equals(v) || "true".equalsIgnoreCase(v);
        }
    }

    private static String text(XmlObject o) {
        try (XmlCursor c = o.newCursor()) {
            return c.getTextValue();
        }
    }
}
