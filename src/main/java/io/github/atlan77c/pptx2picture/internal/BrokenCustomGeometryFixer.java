package io.github.atlan77c.pptx2picture.internal;

import org.apache.poi.xslf.usermodel.XSLFFreeformShape;
import org.apache.poi.xslf.usermodel.XSLFGroupShape;
import org.apache.poi.xslf.usermodel.XSLFShape;
import org.apache.poi.xslf.usermodel.XSLFSlide;
import org.openxmlformats.schemas.drawingml.x2006.main.CTAdjPoint2D;
import org.openxmlformats.schemas.drawingml.x2006.main.CTCustomGeometry2D;
import org.openxmlformats.schemas.drawingml.x2006.main.CTGeomRect;
import org.openxmlformats.schemas.drawingml.x2006.main.CTPath2D;
import org.openxmlformats.schemas.drawingml.x2006.main.CTPath2DArcTo;
import org.openxmlformats.schemas.drawingml.x2006.main.CTShapeProperties;
import org.openxmlformats.schemas.presentationml.x2006.main.CTShape;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

import java.util.ArrayList;
import java.util.List;

/**
 * Remplace par un rectangle a coins arrondis standard une geometrie personnalisee ({@code
 * <a:custGeom>}) que POI ne sait pas evaluer.
 *
 * <p><b>Ecart constate</b> (fichier reel, slide "Big picture", 12 formes "Rectangle a coins arrondis") :
 * ces formes sont enregistrees (export d'un autre outil) sous forme de {@code custGeom} a base de
 * formules : les points du trace sont des NOMS de formules ({@code <a:pt x="f48" .../>}) au lieu de
 * coordonnees litterales. POI 5.2.5 leve une {@code ClassCastException} en lisant cette geometrie ;
 * l'exception est avalee au dessin et NI le remplissage NI le contour ne sont peints - seul le texte reste visible.
 *
 * <p><b>Traitement</b> (borne) : seules les formes dont {@link XSLFFreeformShape#getPath()} echoue
 * <em>reellement</em> sont concernees, et seulement si le trace a la topologie d'un rectangle arrondi
 * (un seul chemin : 1 {@code moveTo}, 3 ou 4 {@code lnTo}, 4 {@code arcTo}, fermeture). Leur trace est
 * reecrit en rectangle arrondi a coordonnees litterales (rayon par defaut, identique a celui de ces
 * fichiers : 3600/21600) ; remplissage, contour et texte restent ceux du fichier. Les autres geometries defaillantes sont
 * laissees telles quelles (message DEBUG). Modifie le XML en memoire seulement.
 */
public final class BrokenCustomGeometryFixer {

    private static final Logger LOG = LoggerFactory.getLogger(BrokenCustomGeometryFixer.class);

    private BrokenCustomGeometryFixer() {
    }

    /** @return le nombre de formes dont la geometrie a ete remplacee. */
    public static int fixGeometries(XSLFSlide slide) {
        return fixShapes(slide.getShapes());
    }

    private static int fixShapes(List<XSLFShape> shapes) {
        int count = 0;
        for (XSLFShape shape : new ArrayList<>(shapes)) {
            if (shape instanceof XSLFGroupShape) {
                count += fixShapes(((XSLFGroupShape) shape).getShapes());
            } else if (shape instanceof XSLFFreeformShape && fix((XSLFFreeformShape) shape)) {
                count++;
            }
        }
        return count;
    }

    private static boolean fix(XSLFFreeformShape shape) {
        try {
            shape.getPath();
            return false; // POI sait tracer cette geometrie : on n'y touche pas
        } catch (RuntimeException | LinkageError e) {
            // geometrie illisible par POI : voir ci-dessous
        }
        Object xml = shape.getXmlObject();
        if (!(xml instanceof CTShape)) {
            return false;
        }
        CTShapeProperties spPr = ((CTShape) xml).getSpPr();
        if (spPr == null || !spPr.isSetCustGeom() || !isRoundedRectangle(spPr.getCustGeom())) {
            LOG.debug("Forme '{}' : geometrie personnalisee illisible par POI et non remplacable (pas un "
                    + "rectangle arrondi) - laissee telle quelle", shape.getShapeName());
            return false;
        }
        rebuildAsRoundedRectangle(spPr, shape);
        LOG.debug("Forme '{}' : geometrie personnalisee illisible par POI reecrite en rectangle arrondi "
                + "sans formules", shape.getShapeName());
        return true;
    }

    /**
     * Reecrit la geometrie en rectangle arrondi a coordonnees LITTERALES (aucune formule, que POI ne
     * sait pas evaluer ici) : chemin dans l'espace de la forme en EMU, rayon = 3600/21600 du petit
     * cote (valeur par defaut d'un {@code roundRect}), zone de texte reduite comme le fait {@code
     * roundRect}. On garde un {@code custGeom} : l'objet POI de la forme est de type "forme libre" et
     * exige sa presence.
     */
    private static void rebuildAsRoundedRectangle(CTShapeProperties spPr, XSLFFreeformShape shape) {
        long w = Math.max(1, Math.round(shape.getAnchor().getWidth() * 12700));
        long h = Math.max(1, Math.round(shape.getAnchor().getHeight() * 12700));
        long r = Math.round(Math.min(w, h) * 3600.0 / 21600.0);
        long inset = Math.round(r * 0.29289);
        spPr.unsetCustGeom();
        CTCustomGeometry2D g = spPr.addNewCustGeom();
        g.addNewAvLst();
        g.addNewGdLst();
        g.addNewAhLst();
        g.addNewCxnLst();
        CTGeomRect rect = g.addNewRect();
        rect.setL(Long.toString(inset));
        rect.setT(Long.toString(inset));
        rect.setR(Long.toString(w - inset));
        rect.setB(Long.toString(h - inset));
        CTPath2D path = g.addNewPathLst().addNewPath();
        path.setW(w);
        path.setH(h);
        pt(path.addNewMoveTo().addNewPt(), 0, r);
        arc(path, r, 10800000);
        pt(path.addNewLnTo().addNewPt(), w - r, 0);
        arc(path, r, 16200000);
        pt(path.addNewLnTo().addNewPt(), w, h - r);
        arc(path, r, 0);
        pt(path.addNewLnTo().addNewPt(), r, h);
        arc(path, r, 5400000);
        path.addNewClose();
    }

    private static void pt(CTAdjPoint2D p, long x, long y) {
        p.setX(Long.toString(x));
        p.setY(Long.toString(y));
    }

    private static void arc(CTPath2D path, long r, long startAngle) {
        CTPath2DArcTo a = path.addNewArcTo();
        a.setWR(Long.toString(r));
        a.setHR(Long.toString(r));
        a.setStAng(Long.toString(startAngle));
        a.setSwAng("5400000");
    }

    /** Un chemin unique : 1 moveTo, 3 ou 4 lnTo (le dernier cote peut etre porte par la fermeture), 4 arcTo, ferme. */
    static boolean isRoundedRectangle(CTCustomGeometry2D geom) {
        if (geom == null || geom.getPathLst() == null || geom.getPathLst().sizeOfPathArray() != 1) {
            return false;
        }
        CTPath2D p = geom.getPathLst().getPathArray(0);
        return p.sizeOfMoveToArray() == 1 && p.sizeOfLnToArray() >= 3 && p.sizeOfLnToArray() <= 4 && p.sizeOfArcToArray() == 4
                && p.sizeOfCloseArray() == 1 && p.sizeOfCubicBezToArray() == 0 && p.sizeOfQuadBezToArray() == 0;
    }
}
