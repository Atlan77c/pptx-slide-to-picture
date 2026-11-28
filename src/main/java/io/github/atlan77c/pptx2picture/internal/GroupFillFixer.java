package io.github.atlan77c.pptx2picture.internal;

import org.apache.poi.xslf.usermodel.XSLFGroupShape;
import org.apache.poi.xslf.usermodel.XSLFShapeContainer;
import org.apache.poi.xslf.usermodel.XSLFSimpleShape;
import org.openxmlformats.schemas.drawingml.x2006.main.CTGroupShapeProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTShapeProperties;
import org.openxmlformats.schemas.presentationml.x2006.main.CTGroupShape;
import org.openxmlformats.schemas.presentationml.x2006.main.CTShape;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

/**
 * Prise en charge du remplissage {@code <a:grpFill/>} ("remplissage du
 * groupe") : une forme qui le declare doit prendre le remplissage defini sur
 * le groupe parent ({@code p:grpSpPr}).
 *
 * <p><b>Bug de POI</b> : {@code grpFill} n'est pas gere ; POI ne trouve alors
 * aucun remplissage explicite et se rabat sur le style de la forme ({@code
 * fillRef} -&gt; couleur d'accent du theme), d'ou une couleur differente de
 * celle de PowerPoint. ({@code DrawSimpleShape.fillArea} relit directement
 * {@code shape.getFillStyle()}, il n'est donc pas possible de surcharger
 * {@code getFillPaint}.)
 *
 * <p><b>Correction</b> : avant le dessin de la forme, son {@code grpFill} est
 * remplace, <i>dans le modele XML charge en memoire uniquement</i> (le
 * fichier PPTX n'est jamais reecrit), par une copie du remplissage du premier
 * groupe ancetre qui en definit un (uni, degrade, image, motif ou aucun) ;
 * un {@code grpFill} imbrique remonte d'un niveau de plus.
 */
final class GroupFillFixer {

    private static final Logger LOG = LoggerFactory.getLogger(GroupFillFixer.class);

    private GroupFillFixer() {
    }

    static void applyIfNeeded(Object shapeObj) {
        try {
            if (!(shapeObj instanceof XSLFSimpleShape)) {
                return;
            }
            XSLFSimpleShape shape = (XSLFSimpleShape) shapeObj;
            if (!(shape.getXmlObject() instanceof CTShape)) {
                return;
            }
            CTShapeProperties spPr = ((CTShape) shape.getXmlObject()).getSpPr();
            if (spPr == null || !spPr.isSetGrpFill()) {
                return;
            }
            Object parent = shape.getParent();
            while (parent instanceof XSLFGroupShape) {
                XSLFGroupShape group = (XSLFGroupShape) parent;
                CTGroupShapeProperties gp = ((CTGroupShape) group.getXmlObject()).getGrpSpPr();
                if (gp != null) {
                    if (gp.isSetNoFill()) {
                        spPr.unsetGrpFill();
                        spPr.addNewNoFill();
                        return;
                    }
                    if (gp.isSetSolidFill()) {
                        spPr.unsetGrpFill();
                        spPr.addNewSolidFill().set(gp.getSolidFill());
                        return;
                    }
                    if (gp.isSetGradFill()) {
                        spPr.unsetGrpFill();
                        spPr.addNewGradFill().set(gp.getGradFill());
                        return;
                    }
                    if (gp.isSetBlipFill()) {
                        spPr.unsetGrpFill();
                        spPr.addNewBlipFill().set(gp.getBlipFill());
                        return;
                    }
                    if (gp.isSetPattFill()) {
                        spPr.unsetGrpFill();
                        spPr.addNewPattFill().set(gp.getPattFill());
                        return;
                    }
                }
                Object next = group.getParent();
                parent = next instanceof XSLFShapeContainer ? next : null;
            }
        } catch (RuntimeException | LinkageError e) {
            LOG.debug("grpFill non resolu, comportement POI conserve : {}", e.toString());
        }
    }
}
