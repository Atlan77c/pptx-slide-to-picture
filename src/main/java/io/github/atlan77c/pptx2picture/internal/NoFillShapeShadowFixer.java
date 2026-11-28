package io.github.atlan77c.pptx2picture.internal;

import org.apache.poi.xslf.usermodel.XSLFGroupShape;
import org.apache.poi.xslf.usermodel.XSLFShape;
import org.apache.poi.xslf.usermodel.XSLFSimpleShape;
import org.apache.poi.xslf.usermodel.XSLFSlide;
import org.apache.poi.xslf.usermodel.XSLFTextShape;
import org.openxmlformats.schemas.drawingml.x2006.main.CTEffectList;
import org.openxmlformats.schemas.drawingml.x2006.main.CTShapeProperties;
import org.openxmlformats.schemas.presentationml.x2006.main.CTShape;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

import java.util.ArrayList;
import java.util.List;

/**
 * Supprime l'ombre portee d'une forme de TEXTE sans remplissage ni contour.
 *
 * <p><b>Ecart constate</b> (fichier reel, zone de texte portant {@code <a:outerShdw>} sans
 * remplissage ni contour) : Apache POI 5.2.5 ({@code DrawSimpleShape.drawShadow}) peint l'ombre
 * comme la silhouette RECTANGULAIRE de la forme, remplie de la couleur de l'ombre - un gros bloc
 * plein derriere le texte -, alors que PowerPoint, pour une forme transparente, n'ombre que les
 * lettres. POI ne sait pas produire cette ombre de glyphes ; faute de mieux, la bonne
 * approximation du rendu PowerPoint est de ne pas dessiner de bloc du tout (le texte reste net,
 * a plat, sans halo). Les formes qui ONT un remplissage ou un contour gardent leur ombre.
 *
 * <p>Modifie le XML en memoire de la diapositive (jamais le fichier source), comme les autres
 * correctifs de pre-traitement de cette bibliotheque.
 */
public final class NoFillShapeShadowFixer {

    private static final Logger LOG = LoggerFactory.getLogger(NoFillShapeShadowFixer.class);

    private NoFillShapeShadowFixer() {
    }

    /** @return le nombre de formes dont l'ombre a ete supprimee. */
    public static int fixShadows(XSLFSlide slide) {
        return fixShapes(slide.getShapes());
    }

    private static int fixShapes(List<XSLFShape> shapes) {
        int count = 0;
        for (XSLFShape shape : new ArrayList<>(shapes)) {
            if (shape instanceof XSLFGroupShape) {
                count += fixShapes(((XSLFGroupShape) shape).getShapes());
            } else if (shape instanceof XSLFTextShape && fix((XSLFTextShape) shape)) {
                count++;
            }
        }
        return count;
    }

    private static boolean fix(XSLFTextShape shape) {
        XSLFSimpleShape simple = shape;
        if (simple.getShadow() == null) {
            return false;
        }
        if (simple.getFillStyle().getPaint() != null || simple.getStrokeStyle().getPaint() != null) {
            return false; // forme visible : son ombre est legitime
        }
        Object xml = shape.getXmlObject();
        if (!(xml instanceof CTShape)) {
            return false;
        }
        CTShapeProperties spPr = ((CTShape) xml).getSpPr();
        if (spPr == null) {
            return false;
        }
        CTEffectList effects = spPr.isSetEffectLst() ? spPr.getEffectLst() : spPr.addNewEffectLst();
        if (effects.isSetOuterShdw()) {
            effects.unsetOuterShdw();
        }
        // ombre heritee (style/placeholder) : une liste d'effets locale vide la masque
        if (simple.getShadow() != null) {
            return false;
        }
        if (LOG.isDebugEnabled()) {
            LOG.debug("Forme '{}' : ombre portee ignoree (forme de texte sans remplissage ni contour : POI en "
                    + "dessinerait un bloc plein, PowerPoint n'ombre que le texte)", shape.getShapeName());
        }
        return true;
    }
}
