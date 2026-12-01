package io.github.atlan77c.pptx2picture.internal;

import org.apache.poi.sl.draw.DrawGraphicalFrame;
import org.apache.poi.sl.usermodel.GraphicalFrame;
import org.apache.poi.xslf.usermodel.XSLFChart;
import org.apache.poi.xslf.usermodel.XSLFGraphicFrame;
import org.apache.poi.xslf.usermodel.XSLFTheme;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTAxDataSource;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTCatAx;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTChart;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTLayout;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTManualLayout;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTNumVal;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTPlotArea;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTRadarChart;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTRadarSer;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTStrVal;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTValAx;
import org.openxmlformats.schemas.drawingml.x2006.chart.STMarkerStyle;
import org.openxmlformats.schemas.drawingml.x2006.chart.STRadarStyle;
import org.openxmlformats.schemas.drawingml.x2006.main.CTColor;
import org.openxmlformats.schemas.drawingml.x2006.main.CTColorScheme;
import org.openxmlformats.schemas.drawingml.x2006.main.CTLineProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTSolidColorFillProperties;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

import java.awt.BasicStroke;
import java.awt.Color;
import java.awt.Font;
import java.awt.FontMetrics;
import java.awt.Graphics2D;
import java.awt.RenderingHints;
import java.awt.geom.Ellipse2D;
import java.awt.geom.Line2D;
import java.awt.geom.Path2D;
import java.awt.geom.Rectangle2D;
import java.util.ArrayList;
import java.util.List;
import java.util.Locale;

/**
 * Dessine les <b>graphiques integres</b> ({@code <c:chart>} d'un {@code p:graphicFrame}), que
 * {@code XSLFSlide.draw()} d'Apache POI ne rend jamais (espace vide a la place ; ticket POI
 * #60201).
 *
 * <p>Perimetre actuel : le graphique <b>radar</b> ({@code <c:radarChart>}, styles {@code marker},
 * {@code standard} et {@code filled}), qui est le seul type present dans le corpus de test (le
 * "radar de la connaissance"). Tout autre type de graphique (barres, courbes, secteurs...) est
 * repere et remplace par un cadre en pointilles "Graphique non rendu" plutot que par un vide
 * silencieux ; chaque nouveau type pourra etre ajoute separement.
 *
 * <p><b>Source des donnees</b> : le cache de valeurs du graphique ({@code numCache}/{@code
 * strCache}) - le classeur Excel integre n'est jamais lu.
 *
 * <p><b>Fidelite</b> : la zone de trace ({@code manualLayout}, cible {@code inner}) et celle de la
 * legende sont reprises telles quelles du fichier, de sorte que le centre et le rayon du radar
 * coincident avec ceux de PowerPoint (les pictogrammes de l'auteur sont places a la main autour de
 * ce radar). Les valeurs par defaut du style PowerPoint 2007 ({@code c:style 2}) sont approchees :
 * couleurs des series = couleurs d'accentuation du theme, trait de serie de 2,25 pt, grille grise de
 * 0,75 pt, texte de 10 pt. Une serie dont {@code c:spPr} fixe explicitement la couleur/epaisseur du
 * trait (couleur RVB ou couleur de theme sans modificateur) est respectee.
 *
 * <p>Branche dans {@link DrawFactoryComposer} via {@code DrawFactory#getDrawable(GraphicalFrame)} :
 * le graphique est ainsi dessine a sa place dans l'ordre d'empilement des formes, comme n'importe
 * quelle autre forme.
 */
public final class ChartFrameRenderer {

    private static final Logger LOG = LoggerFactory.getLogger(ChartFrameRenderer.class);

    private static final Color GRID_COLOR = new Color(0x86, 0x86, 0x86);
    private static final float GRID_WIDTH = 0.75f;
    private static final float SERIES_WIDTH = 2.25f;
    private static final float TEXT_SIZE = 10f;
    private static final String[] ACCENTS = {"accent1", "accent2", "accent3", "accent4", "accent5", "accent6"};

    private ChartFrameRenderer() {
    }

    /**
     * @return un dessinateur pour ce cadre s'il contient un graphique, sinon {@code null} (le
     * comportement standard de POI s'applique).
     */
    public static DrawGraphicalFrame wrapIfQualifies(GraphicalFrame<?, ?> frame) {
        if (!(frame instanceof XSLFGraphicFrame) || !((XSLFGraphicFrame) frame).hasChart()) {
            return null;
        }
        return new DrawGraphicalFrame(frame) {
            @Override
            public void draw(Graphics2D graphics) {
                Graphics2D g = (Graphics2D) graphics.create();
                try {
                    g.setRenderingHint(RenderingHints.KEY_ANTIALIASING, RenderingHints.VALUE_ANTIALIAS_ON);
                    g.setRenderingHint(RenderingHints.KEY_STROKE_CONTROL, RenderingHints.VALUE_STROKE_PURE);
                    g.setRenderingHint(RenderingHints.KEY_TEXT_ANTIALIASING, RenderingHints.VALUE_TEXT_ANTIALIAS_ON);
                    drawChart(g, (XSLFGraphicFrame) frame);
                } catch (RuntimeException e) {
                    LOG.debug("graphique non rendu (erreur) : {}", e.toString());
                } finally {
                    g.dispose();
                }
            }
        };
    }

    // ------------------------------------------------------------------------------------------

    private static void drawChart(Graphics2D g, XSLFGraphicFrame frame) {
        XSLFChart chart = frame.getChart();
        if (chart == null || chart.getCTChart() == null) {
            return;
        }
        CTChart ctChart = chart.getCTChart();
        CTPlotArea plot = ctChart.getPlotArea();
        Rectangle2D box = frame.getAnchor();
        XSLFTheme theme = frame.getSheet() != null ? frame.getSheet().getTheme() : null;

        if (plot.sizeOfRadarChartArray() > 0) {
            drawRadar(g, box, ctChart, plot, plot.getRadarChartArray(0), theme);
        } else {
            drawPlaceholder(g, box, describeType(plot), theme);
        }
    }

    private static String describeType(CTPlotArea p) {
        if (p.sizeOfBarChartArray() + p.sizeOfBar3DChartArray() > 0) return "barres";
        if (p.sizeOfLineChartArray() + p.sizeOfLine3DChartArray() > 0) return "courbes";
        if (p.sizeOfPieChartArray() + p.sizeOfPie3DChartArray() + p.sizeOfOfPieChartArray() > 0) return "secteurs";
        if (p.sizeOfDoughnutChartArray() > 0) return "anneau";
        if (p.sizeOfAreaChartArray() + p.sizeOfArea3DChartArray() > 0) return "aires";
        if (p.sizeOfScatterChartArray() > 0) return "nuage de points";
        if (p.sizeOfBubbleChartArray() > 0) return "bulles";
        if (p.sizeOfStockChartArray() > 0) return "cours";
        if (p.sizeOfSurfaceChartArray() + p.sizeOfSurface3DChartArray() > 0) return "surface";
        return "inconnu";
    }

    private static void drawPlaceholder(Graphics2D g, Rectangle2D box, String type, XSLFTheme theme) {
        g.setColor(new Color(0xA6, 0xA6, 0xA6));
        g.setStroke(new BasicStroke(1f, BasicStroke.CAP_BUTT, BasicStroke.JOIN_MITER, 10f, new float[]{4f, 3f}, 0f));
        g.draw(new Rectangle2D.Double(box.getX(), box.getY(), box.getWidth(), box.getHeight()));
        g.setFont(font(theme, TEXT_SIZE));
        String text = "Graphique (" + type + ") non rendu";
        FontMetrics fm = g.getFontMetrics();
        g.drawString(text, (float) (box.getCenterX() - fm.stringWidth(text) / 2.0),
                (float) (box.getCenterY() + fm.getAscent() / 2.0));
    }

    // ---------------------------------------------------------------------------- radar ------

    private static void drawRadar(Graphics2D g, Rectangle2D box, CTChart ctChart, CTPlotArea plot,
                                  CTRadarChart radar, XSLFTheme theme) {
        List<CTRadarSer> series = radar.getSerList();
        List<String> categories = categories(series);
        int n = categories.size();
        if (series.isEmpty() || n < 3) {
            return;
        }
        CTValAx valAx = plot.sizeOfValAxArray() > 0 ? plot.getValAxArray(0) : null;
        CTCatAx catAx = plot.sizeOfCatAxArray() > 0 ? plot.getCatAxArray(0) : null;

        // ---- echelle des valeurs ----
        List<double[]> values = new ArrayList<>();
        double dataMax = 0;
        for (CTRadarSer s : series) {
            double[] v = values(s, n);
            values.add(v);
            for (double d : v) {
                dataMax = Math.max(dataMax, d);
            }
        }
        double min = valAx != null && valAx.getScaling().isSetMin() ? valAx.getScaling().getMin().getVal() : 0;
        double major = valAx != null && valAx.isSetMajorUnit() ? valAx.getMajorUnit().getVal() : niceStep(dataMax - min);
        double max = valAx != null && valAx.getScaling().isSetMax()
                ? valAx.getScaling().getMax().getVal() : Math.ceil(dataMax / major) * major;
        if (max <= min || major <= 0) {
            return;
        }

        // ---- zone de trace (interieure) et centre/rayon du radar ----
        Rectangle2D legendRect = manual(plot, null, ctChart, box, true);
        Rectangle2D inner = manual(plot, plot.getLayout(), ctChart, box, false);
        if (inner == null) {
            double legendW = ctChart.isSetLegend() ? 0.2 * box.getWidth() : 0;
            inner = new Rectangle2D.Double(box.getX() + 0.08 * box.getWidth(), box.getY() + 0.08 * box.getHeight(),
                    box.getWidth() * 0.84 - legendW, box.getHeight() * 0.84);
        }
        double cx = inner.getCenterX();
        double cy = inner.getCenterY();
        double radius = Math.min(inner.getWidth(), inner.getHeight()) / 2.0;

        // ---- grille : anneaux polygonaux (axe des valeurs) et rayons (axe des categories) ----
        int rings = (int) Math.round((max - min) / major);
        g.setColor(GRID_COLOR);
        g.setStroke(new BasicStroke(GRID_WIDTH, BasicStroke.CAP_BUTT, BasicStroke.JOIN_MITER));
        if (valAx == null || valAx.isSetMajorGridlines()) {
            for (int k = 1; k <= rings; k++) {
                g.draw(polygon(cx, cy, radius * k / rings, n));
            }
        }
        if (catAx == null || catAx.isSetMajorGridlines()) {
            for (int i = 0; i < n; i++) {
                double a = angle(i, n);
                g.draw(new Line2D.Double(cx, cy, cx + radius * Math.sin(a), cy - radius * Math.cos(a)));
            }
        }

        // ---- axe des valeurs : trait vertical, graduations, etiquettes a gauche ----
        boolean valueAxisVisible = valAx != null && !(valAx.isSetDelete() && valAx.getDelete().getVal());
        if (valueAxisVisible) {
            g.setColor(GRID_COLOR);
            g.draw(new Line2D.Double(cx, cy, cx, cy - radius));
            Font f = font(theme, TEXT_SIZE);
            g.setFont(f);
            g.setColor(textColor(theme));
            FontMetrics fm = g.getFontMetrics();
            for (int k = 0; k <= rings; k++) {
                double y = cy - radius * k / rings;
                g.setColor(GRID_COLOR);
                g.draw(new Line2D.Double(cx - 2.5, y, cx + 2.5, y));
                String label = formatValue(min + k * major);
                g.setColor(textColor(theme));
                g.drawString(label, (float) (cx - 5 - fm.stringWidth(label)), (float) (y + (fm.getAscent() - fm.getDescent()) / 2.0));
            }
        }

        // ---- series ----
        STRadarStyle.Enum style = radar.getRadarStyle() != null ? radar.getRadarStyle().getVal() : STRadarStyle.MARKER;
        boolean filled = STRadarStyle.FILLED.equals(style);
        for (int si = 0; si < series.size(); si++) {
            CTRadarSer s = series.get(si);
            double[] v = values.get(si);
            Color color = seriesColor(s, si, theme);
            float width = seriesWidth(s);
            Path2D.Double path = new Path2D.Double();
            for (int i = 0; i < n; i++) {
                double r = radius * clamp((v[i] - min) / (max - min));
                double a = angle(i, n);
                double x = cx + r * Math.sin(a);
                double y = cy - r * Math.cos(a);
                if (i == 0) {
                    path.moveTo(x, y);
                } else {
                    path.lineTo(x, y);
                }
            }
            path.closePath();
            if (filled) {
                g.setColor(new Color(color.getRed(), color.getGreen(), color.getBlue(), 128));
                g.fill(path);
            }
            g.setColor(color);
            g.setStroke(new BasicStroke(width, BasicStroke.CAP_ROUND, BasicStroke.JOIN_ROUND));
            g.draw(path);
            if (hasMarkers(s, style)) {
                double m = markerSize(s);
                for (int i = 0; i < n; i++) {
                    double r = radius * clamp((v[i] - min) / (max - min));
                    double a = angle(i, n);
                    g.fill(new Ellipse2D.Double(cx + r * Math.sin(a) - m / 2, cy - r * Math.cos(a) - m / 2, m, m));
                }
            }
        }

        // ---- legende ----
        if (ctChart.isSetLegend() && ctChart.getLegend().getLegendPos() != null) {
            drawLegend(g, box, legendRect, series, theme);
        }
    }

    private static void drawLegend(Graphics2D g, Rectangle2D box, Rectangle2D rect, List<CTRadarSer> series, XSLFTheme theme) {
        Font f = font(theme, TEXT_SIZE);
        g.setFont(f);
        FontMetrics fm = g.getFontMetrics();
        double rowH = fm.getHeight() * 1.15;
        double key = 18;
        double gap = 5;
        double maxText = 0;
        List<String> names = new ArrayList<>();
        for (int i = 0; i < series.size(); i++) {
            String name = seriesName(series.get(i), i);
            names.add(name);
            maxText = Math.max(maxText, fm.stringWidth(name));
        }
        double contentW = key + gap + maxText;
        double contentH = rowH * names.size();
        double x0;
        double y0;
        if (rect != null) {
            x0 = rect.getX() + Math.max(0, (rect.getWidth() - contentW) / 2.0);
            y0 = rect.getY() + Math.max(0, (rect.getHeight() - contentH) / 2.0);
        } else {
            x0 = box.getMaxX() - contentW - 0.04 * box.getWidth();
            y0 = box.getCenterY() - contentH / 2.0;
        }
        for (int i = 0; i < names.size(); i++) {
            double y = y0 + rowH * i + rowH / 2.0;
            Color c = seriesColor(series.get(i), i, theme);
            g.setColor(c);
            g.setStroke(new BasicStroke(seriesWidth(series.get(i)), BasicStroke.CAP_BUTT, BasicStroke.JOIN_ROUND));
            g.draw(new Line2D.Double(x0, y, x0 + key, y));
            g.setColor(textColor(theme));
            g.drawString(names.get(i), (float) (x0 + key + gap), (float) (y + (fm.getAscent() - fm.getDescent()) / 2.0));
        }
    }

    // ------------------------------------------------------------------------- donnees --------

    private static List<String> categories(List<CTRadarSer> series) {
        for (CTRadarSer s : series) {
            if (!s.isSetCat()) {
                continue;
            }
            CTAxDataSource cat = s.getCat();
            List<String> out = new ArrayList<>();
            if (cat.isSetStrRef() && cat.getStrRef().isSetStrCache()) {
                int count = (int) cat.getStrRef().getStrCache().getPtCount().getVal();
                for (int i = 0; i < count; i++) {
                    out.add("");
                }
                for (CTStrVal pt : cat.getStrRef().getStrCache().getPtList()) {
                    if (pt.getIdx() < count) {
                        out.set((int) pt.getIdx(), pt.getV());
                    }
                }
                return out;
            }
            if (cat.isSetNumRef() && cat.getNumRef().isSetNumCache()) {
                int count = (int) cat.getNumRef().getNumCache().getPtCount().getVal();
                for (int i = 0; i < count; i++) {
                    out.add("");
                }
                return out;
            }
        }
        // Sans categories : autant de branches que de valeurs de la premiere serie.
        List<String> out = new ArrayList<>();
        if (!series.isEmpty() && series.get(0).isSetVal() && series.get(0).getVal().isSetNumRef()
                && series.get(0).getVal().getNumRef().isSetNumCache()) {
            int count = (int) series.get(0).getVal().getNumRef().getNumCache().getPtCount().getVal();
            for (int i = 0; i < count; i++) {
                out.add("");
            }
        }
        return out;
    }

    private static double[] values(CTRadarSer s, int n) {
        double[] v = new double[n];
        if (s.isSetVal() && s.getVal().isSetNumRef() && s.getVal().getNumRef().isSetNumCache()) {
            for (CTNumVal pt : s.getVal().getNumRef().getNumCache().getPtList()) {
                if (pt.getIdx() < n) {
                    try {
                        v[(int) pt.getIdx()] = Double.parseDouble(pt.getV());
                    } catch (NumberFormatException ignored) {
                        // valeur illisible : traitee comme 0
                    }
                }
            }
        }
        return v;
    }

    private static String seriesName(CTRadarSer s, int index) {
        if (s.isSetTx() && s.getTx().isSetStrRef() && s.getTx().getStrRef().isSetStrCache()
                && s.getTx().getStrRef().getStrCache().sizeOfPtArray() > 0) {
            return s.getTx().getStrRef().getStrCache().getPtArray(0).getV();
        }
        if (s.isSetTx() && s.getTx().isSetV()) {
            return s.getTx().getV();
        }
        return "Serie" + (index + 1);
    }

    // --------------------------------------------------------------------------- mise en forme --

    /** Rectangle {@code manualLayout} (fractions du cadre du graphique) ou {@code null}. */
    private static Rectangle2D manual(CTPlotArea plot, CTLayout layout, CTChart chart, Rectangle2D box, boolean legend) {
        CTLayout l = legend ? (chart.isSetLegend() && chart.getLegend().isSetLayout() ? chart.getLegend().getLayout() : null) : layout;
        if (l == null || !l.isSetManualLayout()) {
            return null;
        }
        CTManualLayout m = l.getManualLayout();
        if (!(m.isSetX() && m.isSetY() && m.isSetW() && m.isSetH())) {
            return null;
        }
        return new Rectangle2D.Double(box.getX() + m.getX().getVal() * box.getWidth(),
                box.getY() + m.getY().getVal() * box.getHeight(),
                m.getW().getVal() * box.getWidth(), m.getH().getVal() * box.getHeight());
    }

    private static Color seriesColor(CTRadarSer s, int index, XSLFTheme theme) {
        if (s.isSetSpPr() && s.getSpPr().isSetLn() && s.getSpPr().getLn().isSetSolidFill()) {
            Color c = fill(s.getSpPr().getLn().getSolidFill(), theme);
            if (c != null) {
                return c;
            }
        }
        Color c = themeColor(theme, ACCENTS[index % ACCENTS.length]);
        return c != null ? c : new Color(0x4F, 0x81, 0xBD);
    }

    private static float seriesWidth(CTRadarSer s) {
        if (s.isSetSpPr() && s.getSpPr().isSetLn()) {
            CTLineProperties ln = s.getSpPr().getLn();
            if (ln.isSetW() && ln.getW() > 0) {
                return ln.getW() / 12700f;
            }
        }
        return SERIES_WIDTH;
    }

    private static boolean hasMarkers(CTRadarSer s, STRadarStyle.Enum style) {
        if (s.isSetMarker() && s.getMarker().isSetSymbol()) {
            return !STMarkerStyle.NONE.equals(s.getMarker().getSymbol().getVal());
        }
        return STRadarStyle.MARKER.equals(style);
    }

    private static double markerSize(CTRadarSer s) {
        if (s.isSetMarker() && s.getMarker().isSetSize()) {
            return s.getMarker().getSize().getVal();
        }
        return 5;
    }

    private static Color fill(CTSolidColorFillProperties f, XSLFTheme theme) {
        if (f.isSetSrgbClr()) {
            return new Color(Integer.parseInt(f.getSrgbClr().xgetVal().getStringValue(), 16));
        }
        if (f.isSetSchemeClr()) {
            String name = f.getSchemeClr().getVal().toString();
            return themeColor(theme, name);
        }
        return null;
    }

    private static Color textColor(XSLFTheme theme) {
        Color c = themeColor(theme, "dk1");
        return c != null ? c : Color.BLACK;
    }

    private static Color themeColor(XSLFTheme theme, String name) {
        if (theme == null || theme.getXmlObject() == null || theme.getXmlObject().getThemeElements() == null) {
            return null;
        }
        CTColorScheme cs = theme.getXmlObject().getThemeElements().getClrScheme();
        CTColor c;
        switch (name.toLowerCase(Locale.ROOT)) {
            case "accent1": c = cs.getAccent1(); break;
            case "accent2": c = cs.getAccent2(); break;
            case "accent3": c = cs.getAccent3(); break;
            case "accent4": c = cs.getAccent4(); break;
            case "accent5": c = cs.getAccent5(); break;
            case "accent6": c = cs.getAccent6(); break;
            case "dk1": case "tx1": c = cs.getDk1(); break;
            case "lt1": case "bg1": c = cs.getLt1(); break;
            case "dk2": case "tx2": c = cs.getDk2(); break;
            case "lt2": case "bg2": c = cs.getLt2(); break;
            default: return null;
        }
        if (c == null) {
            return null;
        }
        if (c.isSetSrgbClr()) {
            return new Color(Integer.parseInt(c.getSrgbClr().xgetVal().getStringValue(), 16));
        }
        if (c.isSetSysClr() && c.getSysClr().isSetLastClr()) {
            return new Color(Integer.parseInt(c.getSysClr().xgetLastClr().getStringValue(), 16));
        }
        return null;
    }

    private static Font font(XSLFTheme theme, float size) {
        String family = theme != null ? theme.getMinorFont() : null;
        family = FontSubstitutionFixer.resolveFamily(family);
        return new Font(family != null ? family : Font.SANS_SERIF, Font.PLAIN, 1).deriveFont(size);
    }

    // ----------------------------------------------------------------------------- geometrie ----

    private static double angle(int i, int n) {
        return 2 * Math.PI * i / n;
    }

    private static Path2D polygon(double cx, double cy, double r, int n) {
        Path2D.Double p = new Path2D.Double();
        for (int i = 0; i < n; i++) {
            double a = angle(i, n);
            double x = cx + r * Math.sin(a);
            double y = cy - r * Math.cos(a);
            if (i == 0) {
                p.moveTo(x, y);
            } else {
                p.lineTo(x, y);
            }
        }
        p.closePath();
        return p;
    }

    private static double clamp(double v) {
        return Math.max(0, Math.min(1, v));
    }

    /** Pas "agreable" (1, 2, 5 x 10^k) pour environ 5 graduations. */
    private static double niceStep(double range) {
        if (range <= 0) {
            return 1;
        }
        double raw = range / 5.0;
        double mag = Math.pow(10, Math.floor(Math.log10(raw)));
        double norm = raw / mag;
        double step = norm <= 1 ? 1 : norm <= 2 ? 2 : norm <= 5 ? 5 : 10;
        return step * mag;
    }

    private static String formatValue(double v) {
        return v == Math.rint(v) ? Long.toString((long) v) : String.format(Locale.ROOT, "%s", v);
    }
}
