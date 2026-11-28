package io.github.atlan77c.pptx2picture.internal;

import org.apache.poi.sl.draw.DrawFreeformShape;
import org.apache.poi.sl.draw.geom.Outline;
import org.apache.poi.sl.draw.geom.Path;
import org.apache.poi.sl.usermodel.FreeformShape;
import org.apache.poi.sl.usermodel.LineDecoration;
import org.apache.poi.sl.usermodel.LineDecoration.DecorationShape;
import org.apache.poi.sl.usermodel.LineDecoration.DecorationSize;
import org.apache.poi.sl.usermodel.PaintStyle.PaintModifier;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

import java.awt.BasicStroke;
import java.awt.Graphics2D;
import java.awt.Shape;
import java.awt.geom.AffineTransform;
import java.awt.geom.Ellipse2D;
import java.awt.geom.Path2D;
import java.awt.geom.PathIterator;
import java.awt.geom.Rectangle2D;
import java.util.Collection;

/**
 * Corrige l'orientation des pointes de fleche des <b>formes libres</b>
 * ({@code p:sp} + {@code a:custGeom}, typiquement une courbe de Bezier
 * dessinee a la main avec {@code a:headEnd}/{@code a:tailEnd}).
 *
 * <p><b>Bug de POI</b> : {@code DrawSimpleShape.getHeadDecoration/
 * getTailDecoration} calculent l'angle de la pointe comme {@code
 * atan(hauteur/largeur)} de la boite englobante de la forme (valable
 * uniquement pour un segment droit en diagonale) et l'ancrent au coin de cette
 * boite. Pour une courbe, la pointe est donc mal orientee (ex. 76 deg au lieu
 * de 29 deg). C'est le meme defaut que celui corrige par {@link
 * ConnectorArrowFixer} pour les connecteurs, mais ces derniers ne couvrent pas
 * les formes libres.
 *
 * <p><b>Correction</b> : la pointe est ancree sur l'extremite reelle du trace
 * et orientee selon la tangente en ce point (extremite moins dernier point de
 * controle, comme PowerPoint). Le dessin du trait lui-meme reste celui de POI.
 */
final class FreeformArrowFixer {

    private static final Logger LOG = LoggerFactory.getLogger(FreeformArrowFixer.class);

    private static final double DECO_SIZE_POW = 1.5d;

    private FreeformArrowFixer() {
    }

    /**
     * @return un dessinateur corrige si la forme libre declare une pointe de
     * fleche, sinon {@code null} (POI garde alors son comportement standard).
     */
    static DrawFreeformShape wrapIfQualifies(FreeformShape<?, ?> shape) {
        LineDecoration deco = shape.getLineDecoration();
        if (deco == null) {
            return null;
        }
        boolean head = deco.getHeadShape() != null && deco.getHeadShape() != DecorationShape.NONE;
        boolean tail = deco.getTailShape() != null && deco.getTailShape() != DecorationShape.NONE;
        return (head || tail) ? new TangentFreeform(shape) : null;
    }

    private static final class TangentFreeform extends DrawFreeformShape {

        TangentFreeform(FreeformShape<?, ?> shape) {
            super(shape);
        }

        @Override
        protected Outline getHeadDecoration(Graphics2D graphics, LineDecoration deco, BasicStroke stroke) {
            Outline o = build(graphics, deco, stroke, true);
            return o != null ? o : super.getHeadDecoration(graphics, deco, stroke);
        }

        @Override
        protected Outline getTailDecoration(Graphics2D graphics, LineDecoration deco, BasicStroke stroke) {
            Outline o = build(graphics, deco, stroke, false);
            return o != null ? o : super.getTailDecoration(graphics, deco, stroke);
        }

        private Outline build(Graphics2D graphics, LineDecoration deco, BasicStroke stroke, boolean head) {
            if (deco == null || stroke == null) {
                return null;
            }
            DecorationShape decoShape = head ? deco.getHeadShape() : deco.getTailShape();
            if (decoShape == null || decoShape == DecorationShape.NONE) {
                return null;
            }
            DecorationSize width = head ? deco.getHeadWidth() : deco.getTailWidth();
            DecorationSize length = head ? deco.getHeadLength() : deco.getTailLength();
            if (width == null) {
                width = DecorationSize.MEDIUM;
            }
            if (length == null) {
                length = DecorationSize.MEDIUM;
            }

            double[] tip = endTangent(computeOutlines(graphics), head);
            if (tip == null) {
                return null;
            }
            double tipX = tip[0], tipY = tip[1], alpha = tip[2];
            double lineWidth = Math.max(2.5, stroke.getLineWidth());
            double scaleY = Math.pow(DECO_SIZE_POW, width.ordinal() + 1.);
            double scaleX = Math.pow(DECO_SIZE_POW, length.ordinal() + 1.);
            double sign = head ? 1 : -1;

            AffineTransform at = new AffineTransform();
            Shape geom;
            Path p = new Path();
            switch (decoShape) {
                case OVAL: {
                    p.setStroke(false);
                    Ellipse2D oval = new Ellipse2D.Double(0, 0, lineWidth * scaleX, lineWidth * scaleY);
                    Rectangle2D b = oval.getBounds2D();
                    at.translate(tipX - b.getWidth() / 2, tipY - b.getHeight() / 2);
                    at.rotate(alpha, b.getCenterX(), b.getCenterY());
                    geom = oval;
                    break;
                }
                case ARROW: {
                    p.setFill(PaintModifier.NONE);
                    p.setStroke(true);
                    Path2D.Double a = new Path2D.Double();
                    a.moveTo(sign * lineWidth * scaleX, -lineWidth * scaleY / 2);
                    a.lineTo(0, 0);
                    a.lineTo(sign * lineWidth * scaleX, lineWidth * scaleY / 2);
                    geom = a;
                    at.translate(tipX, tipY);
                    at.rotate(alpha);
                    break;
                }
                case STEALTH: {
                    p.setStroke(false);
                    double l = lineWidth * scaleX, w = lineWidth * scaleY;
                    Path2D.Double s = new Path2D.Double();
                    s.moveTo(0, 0);
                    s.lineTo(sign * l, -w / 2);
                    s.lineTo(sign * l * 0.5, 0);
                    s.lineTo(sign * l, w / 2);
                    s.closePath();
                    geom = s;
                    at.translate(tipX, tipY);
                    at.rotate(alpha);
                    break;
                }
                case TRIANGLE: {
                    p.setStroke(false);
                    Path2D.Double t = new Path2D.Double();
                    t.moveTo(sign * lineWidth * scaleX, -lineWidth * scaleY / 2);
                    t.lineTo(0, 0);
                    t.lineTo(sign * lineWidth * scaleX, lineWidth * scaleY / 2);
                    t.closePath();
                    geom = t;
                    at.translate(tipX, tipY);
                    at.rotate(alpha);
                    break;
                }
                default:
                    return null;
            }
            if (LOG.isDebugEnabled()) {
                LOG.debug("Forme libre : pointe {} recalculee sur la tangente reelle - extremite ({}, {}), angle {} deg",
                        head ? "tete" : "queue", Math.round(tipX * 100) / 100d, Math.round(tipY * 100) / 100d,
                        Math.round(Math.toDegrees(alpha) * 10) / 10d);
            }
            return new Outline(at.createTransformedShape(geom), p);
        }

        /**
         * {@code {x, y, alpha}} : extremite reelle du trace (debut du premier
         * segment pour une tete, fin du dernier pour une queue) et direction
         * de la tangente en ce point, orientee comme dans
         * {@link ConnectorArrowFixer} (de la pointe vers l'interieur pour une
         * tete, vers la pointe pour une queue). {@code null} si indeterminable.
         */
        private static double[] endTangent(Collection<Outline> outlines, boolean head) {
            for (Outline outline : outlines) {
                if (outline.getPath() != null && !outline.getPath().isStroked()) {
                    continue;
                }
                double[] c = new double[6];
                double curX = Double.NaN, curY = Double.NaN;
                double[][] first = null, last = null;
                PathIterator it = outline.getOutline().getPathIterator(null);
                for (; !it.isDone(); it.next()) {
                    double[][] seg;
                    switch (it.currentSegment(c)) {
                        case PathIterator.SEG_MOVETO:
                            curX = c[0];
                            curY = c[1];
                            continue;
                        case PathIterator.SEG_LINETO:
                            seg = new double[][]{{curX, curY}, {c[0], c[1]}};
                            break;
                        case PathIterator.SEG_QUADTO:
                            seg = new double[][]{{curX, curY}, {c[0], c[1]}, {c[2], c[3]}};
                            break;
                        case PathIterator.SEG_CUBICTO:
                            seg = new double[][]{{curX, curY}, {c[0], c[1]}, {c[2], c[3]}, {c[4], c[5]}};
                            break;
                        default:
                            continue;
                    }
                    if (first == null) {
                        first = seg;
                    }
                    last = seg;
                    curX = seg[seg.length - 1][0];
                    curY = seg[seg.length - 1][1];
                }
                double[][] seg = head ? first : last;
                if (seg == null) {
                    continue;
                }
                double[] tipPt = head ? seg[0] : seg[seg.length - 1];
                // premier point de controle distinct de l'extremite (gere les points de
                // controle confondus avec l'extremite)
                for (int k = 1; k < seg.length; k++) {
                    double[] other = head ? seg[k] : seg[seg.length - 1 - k];
                    double dx = head ? other[0] - tipPt[0] : tipPt[0] - other[0];
                    double dy = head ? other[1] - tipPt[1] : tipPt[1] - other[1];
                    if (Math.abs(dx) > 1e-9 || Math.abs(dy) > 1e-9) {
                        return new double[]{tipPt[0], tipPt[1], Math.atan2(dy, dx)};
                    }
                }
            }
            return null;
        }
    }
}
