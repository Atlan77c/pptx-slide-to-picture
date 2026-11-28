package io.github.atlan77c.pptx2picture.internal;

import org.apache.poi.sl.usermodel.PlaceableShape;
import org.apache.poi.xslf.usermodel.XSLFGroupShape;
import org.apache.poi.xslf.usermodel.XSLFShape;
import org.apache.poi.xslf.usermodel.XSLFSlide;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

import java.awt.geom.Rectangle2D;
import java.util.ArrayList;
import java.util.List;

/**
 * Ramene les formes contenues dans un groupe PowerPoint ({@link XSLFGroupShape}) en
 * coordonnees de la slide, comme le fait la commande "Dissocier" de PowerPoint pour la
 * geometrie, tout en laissant le groupe en place (ordre d'empilement, rotation du groupe).
 *
 * <h2>Probleme corrige</h2>
 * <p>Un groupe possede deux repères : sa taille affichee sur la slide ({@code off/ext}) et
 * l'espace interne dans lequel ses enfants sont stockes ({@code chOff/chExt}). Quand les deux
 * different (groupe redimensionne, copie, etc.), {@code getAnchor()} d'un enfant renvoie des
 * coordonnees de l'espace INTERNE. POI dessine correctement le groupe, mais tous les
 * correctifs de texte de cette bibliotheque (collisions avec les formes voisines, debordement,
 * calage de hauteur) et la mesure du texte par POI lui-meme (largeur de retour a la ligne)
 * lisent cette ancre comme si elle etait en coordonnees slide : faux chevauchements, police
 * reduite a tort, calages ignores. PowerPoint, lui, ne modifie jamais la taille du texte.
 *
 * <h2>Principe</h2>
 * <p>Pour chaque groupe, de l'exterieur vers l'interieur (les groupes imbriques composent
 * ainsi leurs echelles) : l'ancre de chaque enfant est transformee
 * {@code off + (x - chOff) * ext/chExt} (idem en Y, largeurs et hauteurs mises a l'echelle),
 * puis l'espace interne du groupe est regle sur sa propre ancre (echelle 1). Les polices, les
 * epaisseurs de trait et l'ordre des formes ne sont pas touches. L'operation est idempotente.
 *
 * <p>Limite volontaire : un groupe tourne ou retourne n'est pas modifie (son enfant ne peut pas
 * etre ramene en coordonnees slide par une simple mise a l'echelle des ancres) ; un log de
 * debogage le signale.
 */
public final class GroupGeometryNormalizer {

    private static final Logger LOG = LoggerFactory.getLogger(GroupGeometryNormalizer.class);
    private static final double EPS = 1e-4;

    private GroupGeometryNormalizer() {
    }

    /** @return le nombre de groupes dont les enfants ont ete ramenes en coordonnees slide. */
    public static int normalize(XSLFSlide slide) {
        return normalizeShapes(slide.getShapes());
    }

    private static int normalizeShapes(List<XSLFShape> shapes) {
        int count = 0;
        for (XSLFShape shape : new ArrayList<>(shapes)) {
            if (shape instanceof XSLFGroupShape) {
                count += normalizeGroup((XSLFGroupShape) shape);
            }
        }
        return count;
    }

    private static int normalizeGroup(XSLFGroupShape group) {
        int count = 0;
        Rectangle2D anchor = group.getAnchor();
        Rectangle2D interior = group.getInteriorAnchor();
        if (anchor != null && interior != null && interior.getWidth() > 0 && interior.getHeight() > 0) {
            double sx = anchor.getWidth() / interior.getWidth();
            double sy = anchor.getHeight() / interior.getHeight();
            boolean identity = Math.abs(sx - 1) < EPS && Math.abs(sy - 1) < EPS
                    && Math.abs(anchor.getX() - interior.getX()) < EPS
                    && Math.abs(anchor.getY() - interior.getY()) < EPS;
            if (!identity) {
                if (group.getRotation() != 0 || group.getFlipHorizontal() || group.getFlipVertical()) {
                    if (LOG.isDebugEnabled()) {
                        LOG.debug("Groupe '{}' tourne ou retourne : coordonnees des enfants non normalisees",
                                group.getShapeName());
                    }
                } else {
                    for (XSLFShape child : group.getShapes()) {
                        Rectangle2D a = child.getAnchor();
                        if (a == null || !(child instanceof PlaceableShape)) {
                            continue;
                        }
                        ((PlaceableShape<?, ?>) child).setAnchor(new Rectangle2D.Double(
                                anchor.getX() + (a.getX() - interior.getX()) * sx,
                                anchor.getY() + (a.getY() - interior.getY()) * sy,
                                a.getWidth() * sx,
                                a.getHeight() * sy));
                    }
                    group.setInteriorAnchor(new Rectangle2D.Double(
                            anchor.getX(), anchor.getY(), anchor.getWidth(), anchor.getHeight()));
                    count++;
                    if (LOG.isDebugEnabled()) {
                        LOG.debug("Groupe '{}' : enfants ramenes en coordonnees slide (echelle {} x {})",
                                group.getShapeName(), Math.round(sx * 1000) / 1000.0, Math.round(sy * 1000) / 1000.0);
                    }
                }
            }
        }
        // Groupes imbriques : leur ancre est desormais en coordonnees slide, leur propre
        // espace interne reste a normaliser.
        count += normalizeShapes(group.getShapes());
        return count;
    }
}
