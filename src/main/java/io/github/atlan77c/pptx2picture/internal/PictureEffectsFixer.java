package io.github.atlan77c.pptx2picture.internal;

import org.apache.poi.sl.draw.BitmapImageRenderer;
import org.apache.poi.sl.draw.DrawFactory;
import org.apache.poi.sl.draw.DrawPaint;
import org.apache.poi.sl.draw.DrawPictureShape;
import org.apache.poi.sl.draw.Drawable;
import org.apache.poi.sl.usermodel.PictureShape;
import org.apache.poi.xslf.usermodel.XSLFColor;
import org.apache.poi.xslf.usermodel.XSLFShape;
import org.apache.poi.xslf.usermodel.XSLFSheet;
import org.apache.poi.xslf.usermodel.XSLFTheme;
import org.apache.xmlbeans.XmlCursor;
import org.apache.xmlbeans.XmlObject;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

import java.awt.AlphaComposite;
import java.awt.Color;
import java.awt.Dimension;
import java.awt.Graphics2D;
import java.awt.RenderingHints;
import java.awt.geom.AffineTransform;
import java.awt.geom.Point2D;
import java.awt.geom.Rectangle2D;
import java.awt.image.BufferedImage;
import java.io.IOException;
import java.io.InputStream;
import java.util.ArrayList;
import java.util.List;

/**
 * Rend les EFFETS D'IMAGE que le rendu standard d'Apache POI 5.2.5 ignore (decouverts sur un
 * fichier reel : une image portant une rotation 3D PowerPoint ressortait a plat, sans ombre) :
 *
 * <ul>
 *   <li><b>rotation 3D</b> ({@code <a:scene3d><a:camera><a:rot lat lon rev/>}), orthographique ou
 *       en perspective - voir {@link PerspectiveWarp} pour la convention, calibree sur une capture
 *       PowerPoint ;</li>
 *   <li><b>ombre portee</b> ({@code <a:outerShdw>}) complete : flou, distance, direction, echelle
 *       ({@code sx/sy}), inclinaison ({@code kx/ky}), ancrage ({@code algn}), couleur et
 *       transparence - calculee sur la silhouette DEJA projetee ;</li>
 *   <li><b>ombre interieure</b> ({@code <a:innerShdw>}) ;</li>
 *   <li><b>bords adoucis</b> ({@code <a:softEdge>}) ;</li>
 *   <li><b>effets de couleur du blip</b> : {@code duotone}, {@code clrChange}, {@code clrRepl},
 *       {@code grayscl}, {@code biLevel}, {@code lum}, {@code tint} (approximation) - appliques
 *       sur l'image SOURCE, avant tout redimensionnement, via un {@code ImageRenderer} de
 *       remplacement.</li>
 * </ul>
 *
 * <p><b>Perimetre</b> : images ({@code <p:pic>}) uniquement. Ne sont PAS reproduits, et sont
 * signales en DEBUG avec le nom de l'image : biseau, extrusion, matiere et eclairage 3D
 * ({@code a:sp3d}, {@code a:lightRig}), lueur, reflet, flou d'effet, ombre predefinie
 * ({@code prstShdw}), les effets artistiques/correction de Microsoft 365 (extension {@code
 * a14:imgProps}) et les effets de blip non listes ci-dessus.
 *
 * <p><b>Comment</b> : l'image est d'abord dessinee A PLAT (avec sa decoupe, sa transparence et son
 * contour, par le {@code DrawPictureShape} deja choisi) dans une image hors ecran ; les effets y
 * sont appliques ; le resultat est repose sur le {@code Graphics2D} courant (donc avec la
 * rotation/le retournement 2D de la forme). Seules les formes qui portent un de ces effets
 * passent par ce chemin - les autres restent dessinees directement, sans cout. Ne lit que les
 * enfants DIRECTS de {@code p:spPr} : les {@code a14:hiddenEffects} d'une extension, que
 * PowerPoint conserve mais n'applique pas, sont ignores.
 *
 * <p><b>Limites assumees</b> : la distance focale de la perspective (diagonale de la diapositive
 * / (2.tan(fov/2)), fov = 45 deg par defaut pour les cameras {@code perspective*}) est calibree
 * sur UN seul echantillon ; les cameras predefinies sans {@code a:rot} explicite (hors face)
 * n'ont pas de rotation connue et sont signalees ; un retournement de la forme n'est pas pris en
 * compte dans la direction de l'ombre.
 */
public final class PictureEffectsFixer {

    private static final Logger LOG = LoggerFactory.getLogger(PictureEffectsFixer.class);

    private static final double EMU_PER_POINT = 12700.0;
    private static final double DEFAULT_FOV_DEG = 45.0;
    private static final int MAX_OFFSCREEN_SIDE = 4096;
    /** Tolerance par canal de {@code clrChange} (0-255) : tolere les bords legerement lissses. */
    private static final int COLOR_CHANGE_TOLERANCE = 6;

    private PictureEffectsFixer() {
    }

    // =====================================================================================
    //  Point d'entree
    // =====================================================================================

    /**
     * Enveloppe {@code delegate} si {@code shape} porte au moins un effet pris en charge ; sinon
     * renvoie {@code delegate} tel quel. Signale en DEBUG les effets non pris en charge.
     */
    static DrawPictureShape wrap(PictureShape<?, ?> shape, DrawPictureShape delegate) {
        Object raw = shape;
        if (!(raw instanceof XSLFShape)) {
            return delegate;
        }
        XSLFShape xs = (XSLFShape) raw;
        Spec spec;
        try {
            spec = parse(xs);
        } catch (RuntimeException e) {
            if (LOG.isDebugEnabled()) {
                LOG.debug("Image '{}' : effets illisibles, ignores ({})", shape.getShapeName(), e.toString());
            }
            return delegate;
        }
        if (LOG.isDebugEnabled()) {
            if (!spec.supported.isEmpty()) {
                LOG.debug("Image '{}' : effets rendus : {}", shape.getShapeName(), String.join(", ", spec.supported));
            }
            if (!spec.unsupported.isEmpty()) {
                LOG.debug("Image '{}' : effets NON geres (ignores) : {}", shape.getShapeName(),
                        String.join(", ", spec.unsupported));
            }
        }
        if (!spec.active()) {
            return delegate;
        }
        return new EffectsPictureShape(shape, delegate, spec);
    }

    /**
     * Distance focale (en points) de la perspective : diagonale de la diapositive divisee par
     * {@code 2.tan(fov/2)} - voir {@link PerspectiveWarp}, section "Perspective".
     */
    static double focalLength(double slideDiagonalPt, double fovDeg) {
        return slideDiagonalPt / (2 * Math.tan(Math.toRadians(fovDeg) / 2));
    }

    // =====================================================================================
    //  Lecture du XML
    // =====================================================================================

    /** Effets resolus d'une image. */
    static final class Spec {
        double[][] rotation;          // null = pas de rotation 3D
        boolean perspective;
        double fovDeg = DEFAULT_FOV_DEG;
        Shadow outer;
        Shadow inner;
        double softEdgePt;
        final List<RasterOp> blipOps = new ArrayList<>();
        final List<String> supported = new ArrayList<>();
        final List<String> unsupported = new ArrayList<>();
        Dimension pageSize = new Dimension(720, 405);

        boolean needsOffscreen() {
            return rotation != null || outer != null || inner != null || softEdgePt > 0;
        }

        boolean active() {
            return needsOffscreen() || !blipOps.isEmpty();
        }
    }

    /** Ombre ({@code outerShdw} ou {@code innerShdw}). */
    static final class Shadow {
        double blurPt;
        double distPt;
        double dirRad;
        double sx = 1, sy = 1;
        double kxRad, kyRad;
        String algn = "b";
        boolean rotWithShape = true;
        Color color = new Color(0, 0, 0, 128);
    }

    @FunctionalInterface
    interface RasterOp {
        void apply(BufferedImage argbPre);
    }

    static Spec parse(XSLFShape shape) {
        Spec spec = new Spec();
        XSLFSheet sheet = shape.getSheet();
        XSLFTheme theme = null;
        if (sheet != null) {
            try {
                theme = sheet.getTheme();
                Dimension d = sheet.getSlideShow().getPageSize();
                if (d != null && d.width > 0 && d.height > 0) {
                    spec.pageSize = d;
                }
            } catch (RuntimeException ignored) {
                // theme/taille indisponibles : valeurs par defaut
            }
        }
        XmlCursor pc = shape.getXmlObject().newCursor();
        Node pic;
        try {
            pic = build(pc);
        } finally {
            pc.dispose();
        }
        Node spPr = child(pic, "spPr");
        if (spPr != null) {
            parseScene3d(spPr, spec);
            parseSp3d(spPr, spec);
            parseEffectList(spPr, spec, theme, sheet);
        }
        Node blipFill = child(pic, "blipFill");
        Node blip = blipFill == null ? null : child(blipFill, "blip");
        if (blip != null) {
            parseBlip(blip, spec, theme, sheet);
        }
        return spec;
    }

    private static void parseScene3d(Node spPr, Spec spec) {
        Node scene = child(spPr, "scene3d");
        if (scene == null) {
            return;
        }
        Node camera = child(scene, "camera");
        if (camera == null) {
            return;
        }
        String prst = attr(camera, "prst");
        if (prst == null) {
            prst = "orthographicFront";
        }
        Node rot = child(camera, "rot");
        boolean perspective = prst.startsWith("perspective");
        String fov = attr(camera, "fov");
        if (fov != null) {
            spec.fovDeg = parseDouble(fov, DEFAULT_FOV_DEG * 60000) / 60000.0;
            perspective = spec.fovDeg > 0;
        }
        if (rot == null) {
            if (!"orthographicFront".equals(prst) && !"perspectiveFront".equals(prst)) {
                spec.unsupported.add("camera 3D predefinie '" + prst + "' sans <a:rot> (rotation implicite inconnue)");
            }
            return;
        }
        double lat = angleRad(attr(rot, "lat"));
        double lon = angleRad(attr(rot, "lon"));
        double rev = angleRad(attr(rot, "rev"));
        if (Math.abs(lat) < 1e-6 && Math.abs(lon) < 1e-6 && Math.abs(rev) < 1e-6) {
            return;
        }
        spec.rotation = PerspectiveWarp.rotation(lat, lon, rev);
        spec.perspective = perspective && !prst.startsWith("legacy");
        if (prst.startsWith("legacy")) {
            spec.unsupported.add("camera '" + prst + "' (perspective heritee) : rendue en orthographique");
        }
        spec.supported.add(String.format("rotation 3D (%s, lat=%.0f lon=%.0f rev=%.0f deg%s)", prst,
                Math.toDegrees(lat), Math.toDegrees(lon), Math.toDegrees(rev),
                spec.perspective ? ", perspective " + Math.round(spec.fovDeg) + " deg" : ""));
    }

    private static void parseSp3d(Node spPr, Spec spec) {
        Node sp3d = child(spPr, "sp3d");
        if (sp3d == null) {
            return;
        }
        List<String> parts = new ArrayList<>();
        for (Node c : children(sp3d)) {
            String n = localName(c);
            if ("bevelT".equals(n) || "bevelB".equals(n) || "extrusionClr".equals(n) || "contourClr".equals(n)) {
                if (!parts.contains("biseau/contour")) {
                    parts.add("biseau/contour");
                }
            }
        }
        double ext = parseDouble(attr(sp3d, "extrusionH"), 0);
        if (ext > 0) {
            parts.add("extrusion");
        }
        String mat = attr(sp3d, "prstMaterial");
        if (mat != null && !"warmMatte".equals(mat) && (!parts.isEmpty())) {
            parts.add("matiere " + mat);
        }
        if (!parts.isEmpty()) {
            spec.unsupported.add("a:sp3d (" + String.join(", ", parts) + ") et eclairage a:lightRig");
        }
    }

    private static void parseEffectList(Node spPr, Spec spec, XSLFTheme theme, XSLFSheet sheet) {
        Node list = child(spPr, "effectLst");
        if (list == null) {
            return;
        }
        for (Node e : children(list)) {
            String n = localName(e);
            switch (n) {
                case "outerShdw": {
                    spec.outer = readShadow(e, theme, sheet);
                    spec.supported.add(String.format("ombre portee (flou %.1f pt, distance %.1f pt%s)",
                            spec.outer.blurPt, spec.outer.distPt,
                            spec.outer.kxRad != 0 || spec.outer.kyRad != 0 ? ", inclinee" : ""));
                    break;
                }
                case "innerShdw": {
                    spec.inner = readShadow(e, theme, sheet);
                    spec.supported.add("ombre interieure");
                    break;
                }
                case "softEdge": {
                    spec.softEdgePt = parseDouble(attr(e, "rad"), 0) / EMU_PER_POINT;
                    if (spec.softEdgePt > 0) {
                        spec.supported.add(String.format("bords adoucis (%.1f pt)", spec.softEdgePt));
                    }
                    break;
                }
                default:
                    spec.unsupported.add("effet a:" + n);
            }
        }
    }

    private static Shadow readShadow(Node e, XSLFTheme theme, XSLFSheet sheet) {
        Shadow s = new Shadow();
        s.blurPt = parseDouble(attr(e, "blurRad"), 0) / EMU_PER_POINT;
        s.distPt = parseDouble(attr(e, "dist"), 0) / EMU_PER_POINT;
        s.dirRad = angleRad(attr(e, "dir"));
        s.sx = parseDouble(attr(e, "sx"), 100000) / 100000.0;
        s.sy = parseDouble(attr(e, "sy"), 100000) / 100000.0;
        s.kxRad = angleRad(attr(e, "kx"));
        s.kyRad = angleRad(attr(e, "ky"));
        String algn = attr(e, "algn");
        if (algn != null) {
            s.algn = algn;
        }
        String rws = attr(e, "rotWithShape");
        s.rotWithShape = rws == null || "1".equals(rws) || "true".equals(rws);
        Color c = firstColor(e, theme, sheet);
        if (c != null) {
            s.color = c;
        }
        return s;
    }

    private static void parseBlip(Node blip, Spec spec, XSLFTheme theme, XSLFSheet sheet) {
        for (Node e : children(blip)) {
            String n = localName(e);
            switch (n) {
                case "grayscl":
                    spec.blipOps.add(RasterEffects::grayscale);
                    spec.supported.add("niveaux de gris");
                    break;
                case "biLevel": {
                    double t = parseDouble(attr(e, "thresh"), 50000) / 100000.0;
                    spec.blipOps.add(img -> RasterEffects.biLevel(img, t));
                    spec.supported.add("bi-niveau");
                    break;
                }
                case "lum": {
                    double b = parseDouble(attr(e, "bright"), 0) / 100000.0;
                    double c = parseDouble(attr(e, "contrast"), 0) / 100000.0;
                    spec.blipOps.add(img -> RasterEffects.brightnessContrast(img, b, c));
                    spec.supported.add("luminosite/contraste");
                    break;
                }
                case "duotone": {
                    List<Color> cols = colors(e, theme, sheet);
                    if (cols.size() >= 2) {
                        Color dark = cols.get(0), light = cols.get(1);
                        spec.blipOps.add(img -> RasterEffects.duotone(img, dark, light));
                        spec.supported.add("duotone");
                    } else {
                        spec.unsupported.add("a:duotone (couleurs illisibles)");
                    }
                    break;
                }
                case "clrRepl": {
                    Color c = firstColor(e, theme, sheet);
                    if (c != null) {
                        spec.blipOps.add(img -> RasterEffects.duotone(img, c, c));
                        spec.supported.add("remplacement de couleur");
                    }
                    break;
                }
                case "clrChange": {
                    Node from = child(e, "clrFrom");
                    Node to = child(e, "clrTo");
                    Color cf = from == null ? null : firstColor(from, theme, sheet);
                    Color ct = to == null ? null : firstColor(to, theme, sheet);
                    if (cf != null && ct != null) {
                        spec.blipOps.add(img -> RasterEffects.changeColor(img, cf, ct, COLOR_CHANGE_TOLERANCE));
                        spec.supported.add("couleur transparente/remplacee");
                    } else {
                        spec.unsupported.add("a:clrChange (couleurs illisibles)");
                    }
                    break;
                }
                case "tint": {
                    double hue = parseDouble(attr(e, "hue"), 0) / 60000.0;
                    double amt = parseDouble(attr(e, "amt"), 0) / 100000.0;
                    spec.blipOps.add(img -> RasterEffects.tint(img, hue, amt));
                    spec.supported.add("teinte (approximee)");
                    break;
                }
                case "alphaModFix":
                case "extLst":
                    if ("extLst".equals(n)) {
                        parseBlipExtensions(e, spec);
                    }
                    break; // alphaModFix : PictureAlphaModFixer
                default:
                    spec.unsupported.add("effet d'image a:" + n);
            }
        }
    }

    /** Effets artistiques / corrections Microsoft 365 ({@code a14:imgProps/imgLayer/imgEffect}). */
    private static void parseBlipExtensions(Node extLst, Spec spec) {
        for (Node ext : children(extLst)) {
            for (Node c : children(ext)) {
                if ("imgProps".equals(localName(c))) {
                    for (Node layer : children(c)) {
                        for (Node eff : children(layer)) {
                            for (Node fx : children(eff)) {
                                spec.unsupported.add("effet d'image Microsoft 365 a14:" + localName(fx));
                            }
                        }
                    }
                }
            }
        }
    }

    // ----- lecture du XML en arbre leger (par curseur). Aucun objet type genere par XmlBeans n'est
    // cree, sauf pour les elements de couleur : poi-ooxml-lite ne fournit pas toutes les classes de
    // schema (ex. CTSphereCoords, enfant de a:rot), et getObject() leve alors
    // SchemaTypeLoaderException.

    /** Element XML allege : nom local, attributs, enfants ; {@code obj} seulement pour une couleur. */
    static final class Node {
        String name = "";
        final java.util.Map<String, String> attrs = new java.util.HashMap<>();
        final List<Node> kids = new ArrayList<>();
        XmlObject obj;
    }

    private static Node build(XmlCursor c) {
        Node n = new Node();
        n.name = c.getName() == null ? "" : c.getName().getLocalPart();
        XmlCursor a = c.newCursor();
        try {
            if (a.toFirstAttribute()) {
                do {
                    n.attrs.put(a.getName().getLocalPart(), a.getTextValue());
                } while (a.toNextAttribute());
            }
        } finally {
            a.dispose();
        }
        if (isColorElement(n.name)) {
            try {
                n.obj = c.getObject();
            } catch (RuntimeException e) {
                n.obj = null;
            }
        }
        XmlCursor k = c.newCursor();
        try {
            if (k.toFirstChild()) {
                do {
                    n.kids.add(build(k));
                } while (k.toNextSibling());
            }
        } finally {
            k.dispose();
        }
        return n;
    }

    private static Node child(Node parent, String local) {
        if (parent == null) {
            return null;
        }
        for (Node k : parent.kids) {
            if (k.name.equals(local)) {
                return k;
            }
        }
        return null;
    }

    private static List<Node> children(Node parent) {
        return parent.kids;
    }

    private static String localName(Node o) {
        return o.name;
    }

    private static String attr(Node o, String name) {
        return o.attrs.get(name);
    }

    private static double parseDouble(String s, double def) {
        if (s == null) {
            return def;
        }
        try {
            return Double.parseDouble(s.trim());
        } catch (NumberFormatException e) {
            return def;
        }
    }

    /** Angle OOXML (60000e de degre) -&gt; radians, ramene dans ]-180, 180]. */
    private static double angleRad(String v) {
        double deg = parseDouble(v, 0) / 60000.0;
        deg = deg % 360.0;
        if (deg > 180) {
            deg -= 360;
        } else if (deg <= -180) {
            deg += 360;
        }
        return Math.toRadians(deg);
    }

    private static boolean isColorElement(String n) {
        return n.equals("srgbClr") || n.equals("schemeClr") || n.equals("prstClr") || n.equals("sysClr")
                || n.equals("scrgbClr") || n.equals("hslClr");
    }

    private static List<Color> colors(Node parent, XSLFTheme theme, XSLFSheet sheet) {
        List<Color> out = new ArrayList<>();
        for (Node c : children(parent)) {
            if (isColorElement(localName(c))) {
                Color col = resolve(c, theme, sheet);
                if (col != null) {
                    out.add(col);
                }
            }
        }
        return out;
    }

    private static Color firstColor(Node parent, XSLFTheme theme, XSLFSheet sheet) {
        List<Color> cols = colors(parent, theme, sheet);
        return cols.isEmpty() ? null : cols.get(0);
    }

    /** Couleur OOXML avec ses modificateurs (shade, satMod, lumMod, alpha...) resolue par POI. */
    private static Color resolve(Node colorElement, XSLFTheme theme, XSLFSheet sheet) {
        if (colorElement.obj == null) {
            return null;
        }
        try {
            XSLFColor xc = new XSLFColor(colorElement.obj, theme, null, sheet);
            return DrawPaint.applyColorTransform(xc.getColorStyle());
        } catch (RuntimeException e) {
            if (LOG.isDebugEnabled()) {
                LOG.debug("Couleur d'effet illisible ({}) - ignoree", e.toString());
            }
            return null;
        }
    }

    // =====================================================================================
    //  Rendu
    // =====================================================================================

    /** Dessinateur qui applique les effets de {@link Spec} autour du rendu a plat de {@code delegate}. */
    private static final class EffectsPictureShape extends DrawPictureShape {

        private final DrawPictureShape delegate;
        private final Spec spec;

        EffectsPictureShape(PictureShape<?, ?> shape, DrawPictureShape delegate, Spec spec) {
            super(shape);
            this.delegate = delegate;
            this.spec = spec;
        }

        @Override
        public void drawContent(Graphics2D graphics) {
            delegate.drawContent(graphics);
        }

        @Override
        public void draw(Graphics2D graphics) {
            if (!spec.needsOffscreen()) {
                drawFlat(graphics);
                return;
            }
            try {
                drawWithEffects(graphics);
            } catch (RuntimeException | OutOfMemoryError e) {
                // Jamais bloquer le rendu d'une diapositive pour un effet : retour au rendu a plat.
                LOG.debug("Image '{}' : echec des effets ({}), rendu a plat", getShape().getShapeName(), e.toString());
                drawFlat(graphics);
            }
        }

        /** Dessine {@code delegate} sur {@code target}, avec les effets de couleur du blip s'il y en a. */
        private void drawFlat(Graphics2D target) {
            if (spec.blipOps.isEmpty()) {
                delegate.draw(target);
                return;
            }
            Object previous = target.getRenderingHint(Drawable.IMAGE_RENDERER);
            target.setRenderingHint(Drawable.IMAGE_RENDERER, new BlipEffectsImageRenderer(spec.blipOps));
            try {
                delegate.draw(target);
            } finally {
                target.setRenderingHint(Drawable.IMAGE_RENDERER, previous);
            }
        }

        private void drawWithEffects(Graphics2D g) {
            Rectangle2D anchor = getAnchor(g, getShape());
            double lineWidth = 0;
            try {
                org.apache.poi.sl.usermodel.StrokeStyle stroke = getShape().getStrokeStyle();
                lineWidth = stroke == null ? 0 : Math.max(0, stroke.getLineWidth());
            } catch (RuntimeException ignored) {
                // pas de ligne
            }
            double pad = 2 + lineWidth;
            Rectangle2D face = new Rectangle2D.Double(anchor.getX() - pad, anchor.getY() - pad,
                    anchor.getWidth() + 2 * pad, anchor.getHeight() + 2 * pad);
            double cx = anchor.getCenterX(), cy = anchor.getCenterY();

            AffineTransform t = g.getTransform();
            double deviceScale = Math.sqrt(Math.abs(t.getDeterminant()));
            if (!(deviceScale > 1e-6)) {
                deviceScale = 1;
            }
            double faceScale = Math.min(deviceScale,
                    Math.min(MAX_OFFSCREEN_SIDE / face.getWidth(), MAX_OFFSCREEN_SIDE / face.getHeight()));

            // ---- homographie plan -> ecran
            double[] h = null;
            if (spec.rotation != null) {
                double focal = spec.perspective
                        ? focalLength(Math.hypot(spec.pageSize.width, spec.pageSize.height), spec.fovDeg) : 0;
                h = PerspectiveWarp.planeToScreen(spec.rotation, focal);
                if (!PerspectiveWarp.cornersInFront(h, face.getWidth() / 2, face.getHeight() / 2)) {
                    LOG.debug("Image '{}' : rotation 3D trop forte (la forme passe derriere la camera), ignoree",
                            getShape().getShapeName());
                    h = null;
                }
            }

            // ---- emprise de la forme projetee
            Rectangle2D shapeBounds;
            if (h == null) {
                shapeBounds = face;
            } else {
                double[][] corners = {{-face.getWidth() / 2, -face.getHeight() / 2},
                        {face.getWidth() / 2, -face.getHeight() / 2},
                        {face.getWidth() / 2, face.getHeight() / 2},
                        {-face.getWidth() / 2, face.getHeight() / 2}};
                shapeBounds = null;
                for (double[] c : corners) {
                    Point2D p = PerspectiveWarp.project(h, c[0], c[1]);
                    Rectangle2D r = new Rectangle2D.Double(cx + p.getX(), cy + p.getY(), 0, 0);
                    shapeBounds = shapeBounds == null ? r : shapeBounds.createUnion(r);
                }
            }
            Rectangle2D outer = shapeBounds;
            AffineTransform outerShadowTx = null;
            if (spec.outer != null) {
                outerShadowTx = shadowTransform(spec.outer, shapeBounds);
                outer = outer.createUnion(outerShadowTx.createTransformedShape(shapeBounds).getBounds2D());
            }
            double margin = 2;
            if (spec.outer != null) {
                margin = Math.max(margin, 3 * spec.outer.blurPt / 2 + 2);
            }
            if (spec.inner != null) {
                margin = Math.max(margin, 3 * spec.inner.blurPt / 2 + spec.inner.distPt + 2);
            }
            double outScale = Math.min(deviceScale, Math.min(MAX_OFFSCREEN_SIDE / (outer.getWidth() + 2 * margin),
                    MAX_OFFSCREEN_SIDE / (outer.getHeight() + 2 * margin)));

            // ---- 1. la forme a plat
            int fw = Math.max(1, (int) Math.ceil(face.getWidth() * faceScale));
            int fh = Math.max(1, (int) Math.ceil(face.getHeight() * faceScale));
            BufferedImage flat = new BufferedImage(fw, fh, BufferedImage.TYPE_INT_ARGB_PRE);
            Graphics2D g2 = flat.createGraphics();
            try {
                g2.setRenderingHints(g.getRenderingHints());
                g2.setRenderingHint(RenderingHints.KEY_ANTIALIASING, RenderingHints.VALUE_ANTIALIAS_ON);
                g2.setRenderingHint(RenderingHints.KEY_INTERPOLATION, RenderingHints.VALUE_INTERPOLATION_BICUBIC);
                g2.setTransform(AffineTransform.getScaleInstance(faceScale, faceScale));
                g2.translate(-face.getX(), -face.getY());
                drawFlat(g2);
            } finally {
                g2.dispose();
            }
            if (spec.softEdgePt > 0) {
                RasterEffects.softEdge(flat, spec.softEdgePt * faceScale);
            }

            // ---- 2. projection (ou simple pose) dans l'image de sortie
            double bx = outer.getX() - margin, by = outer.getY() - margin;
            int ow, oh;
            BufferedImage projected;
            if (h != null) {
                ow = Math.max(1, (int) Math.ceil((outer.getWidth() + 2 * margin) * outScale));
                oh = Math.max(1, (int) Math.ceil((outer.getHeight() + 2 * margin) * outScale));
                projected = PerspectiveWarp.warp(flat, face.getX(), face.getY(), faceScale,
                        bx, by, outScale, ow, oh, h, cx, cy);
            } else {
                // pose sans reechantillonnage : la forme a plat tombe sur des pixels entiers de la sortie
                outScale = faceScale;
                int ix = (int) Math.ceil((face.getX() - outer.getX() + margin) * outScale);
                int iy = (int) Math.ceil((face.getY() - outer.getY() + margin) * outScale);
                bx = face.getX() - ix / outScale;
                by = face.getY() - iy / outScale;
                ow = Math.max(1, (int) Math.ceil((outer.getMaxX() + margin - bx) * outScale));
                oh = Math.max(1, (int) Math.ceil((outer.getMaxY() + margin - by) * outScale));
                projected = new BufferedImage(ow, oh, BufferedImage.TYPE_INT_ARGB_PRE);
                Graphics2D gp = projected.createGraphics();
                gp.setComposite(AlphaComposite.Src);
                gp.drawImage(flat, ix, iy, null);
                gp.dispose();
            }

            // ---- 3. ombre interieure, puis ombre portee (dessous)
            AffineTransform toPixels = new AffineTransform();
            toPixels.scale(outScale, outScale);
            toPixels.translate(-bx, -by);
            double shapeRotation = shapeRotationRad();
            if (spec.inner != null) {
                double[] d = shadowOffset(spec.inner, shapeRotation);
                RasterEffects.innerShadow(projected, d[0] * outScale, d[1] * outScale,
                        spec.inner.blurPt / 2 * outScale, spec.inner.color);
            }
            BufferedImage result;
            if (outerShadowTx != null) {
                // transformation de l'ombre exprimee en pixels : P . S . P^-1
                AffineTransform px = new AffineTransform(toPixels);
                px.concatenate(adjustForRotation(outerShadowTx, spec.outer, shapeBounds, shapeRotation));
                try {
                    px.concatenate(toPixels.createInverse());
                } catch (java.awt.geom.NoninvertibleTransformException e) {
                    throw new IllegalStateException(e);
                }
                BufferedImage shadow = RasterEffects.shadow(projected, px, spec.outer.color,
                        spec.outer.blurPt / 2 * outScale);
                result = new BufferedImage(projected.getWidth(), projected.getHeight(),
                        BufferedImage.TYPE_INT_ARGB_PRE);
                Graphics2D gr = result.createGraphics();
                gr.drawImage(shadow, 0, 0, null);
                gr.drawImage(projected, 0, 0, null);
                gr.dispose();
            } else {
                result = projected;
            }

            // ---- 4. pose sur le Graphics2D courant (qui porte la rotation/retournement 2D de la forme)
            AffineTransform saved = g.getTransform();
            Object savedInterp = g.getRenderingHint(RenderingHints.KEY_INTERPOLATION);
            try {
                g.translate(bx, by);
                g.scale(1.0 / outScale, 1.0 / outScale);
                g.setRenderingHint(RenderingHints.KEY_INTERPOLATION, RenderingHints.VALUE_INTERPOLATION_BILINEAR);
                g.drawImage(result, 0, 0, null);
            } finally {
                g.setTransform(saved);
                if (savedInterp != null) {
                    g.setRenderingHint(RenderingHints.KEY_INTERPOLATION, savedInterp);
                }
            }
        }

        private double shapeRotationRad() {
            try {
                return Math.toRadians(getShape().getRotation());
            } catch (RuntimeException e) {
                return 0;
            }
        }

        /** Decalage (dx, dy) de l'ombre dans le repere local, en tenant compte de {@code rotWithShape}. */
        private double[] shadowOffset(Shadow s, double shapeRotation) {
            double dx = s.distPt * Math.cos(s.dirRad), dy = s.distPt * Math.sin(s.dirRad);
            if (!s.rotWithShape && shapeRotation != 0) {
                double c = Math.cos(-shapeRotation), sn = Math.sin(-shapeRotation);
                return new double[] {dx * c - dy * sn, dx * sn + dy * c};
            }
            return new double[] {dx, dy};
        }

        /** Complete {@link #shadowTransform} par la correction de direction due a la rotation de la forme. */
        private AffineTransform adjustForRotation(AffineTransform base, Shadow s, Rectangle2D bounds,
                                                  double shapeRotation) {
            if (s.rotWithShape || shapeRotation == 0) {
                return base;
            }
            double[] d = shadowOffset(s, shapeRotation);
            double[] flat = new double[6];
            base.getMatrix(flat);
            flat[4] += d[0] - s.distPt * Math.cos(s.dirRad);
            flat[5] += d[1] - s.distPt * Math.sin(s.dirRad);
            return new AffineTransform(flat);
        }
    }

    /**
     * Transformation (repere local) qui envoie la silhouette de la forme sur son ombre : mise a
     * l'echelle ({@code sx/sy}) puis inclinaison ({@code kx/ky}) autour du point d'ancrage
     * {@code algn} de {@code bounds}, puis translation de {@code dist} dans la direction
     * {@code dir}.
     */
    static AffineTransform shadowTransform(Shadow s, Rectangle2D bounds) {
        double ax = bounds.getX(), ay = bounds.getY();
        String a = s.algn == null ? "b" : s.algn;
        if (a.contains("r")) {
            ax = bounds.getMaxX();
        } else if (a.equals("t") || a.equals("b") || a.equals("ctr")) {
            ax = bounds.getCenterX();
        }
        if (a.startsWith("b")) {
            ay = bounds.getMaxY();
        } else if (a.equals("l") || a.equals("r") || a.equals("ctr")) {
            ay = bounds.getCenterY();
        }
        AffineTransform tx = new AffineTransform();
        tx.translate(s.distPt * Math.cos(s.dirRad), s.distPt * Math.sin(s.dirRad));
        tx.translate(ax, ay);
        tx.concatenate(new AffineTransform(s.sx, Math.tan(s.kyRad), Math.tan(s.kxRad), s.sy, 0, 0));
        tx.translate(-ax, -ay);
        return tx;
    }

    // =====================================================================================
    //  Effets de couleur du blip : ImageRenderer de remplacement
    // =====================================================================================

    /**
     * {@code ImageRenderer} bitmap qui applique les effets de couleur du blip a l'image SOURCE des
     * son chargement (avant tout redimensionnement, donc sans halo de reechantillonnage). Installe
     * via le hint {@code Drawable.IMAGE_RENDERER} - ne concerne que les formats bitmap
     * ({@code canRender}) ; SVG/EMF/WMF restent rendus tels quels par POI.
     */
    private static final class BlipEffectsImageRenderer extends BitmapImageRenderer {
        private final List<RasterOp> ops;

        BlipEffectsImageRenderer(List<RasterOp> ops) {
            this.ops = ops;
        }

        @Override
        public void loadImage(InputStream data, String contentType) throws IOException {
            super.loadImage(data, contentType);
            applyOps();
        }

        @Override
        public void loadImage(byte[] data, String contentType) throws IOException {
            super.loadImage(data, contentType);
            applyOps();
        }

        private void applyOps() {
            if (img == null) {
                return;
            }
            BufferedImage argb = RasterEffects.toArgbPre(img);
            for (RasterOp op : ops) {
                op.apply(argb);
            }
            img = argb;
        }
    }

    // =====================================================================================
    //  Installation isolee (tests)
    // =====================================================================================

    /** {@code DrawFactory} qui n'applique QUE ce correctif - reserve aux tests isoles. */
    static DrawFactory createDrawFactory() {
        return new DrawFactory() {
            @Override
            public DrawPictureShape getDrawable(PictureShape<?, ?> shape) {
                return wrap(shape, super.getDrawable(shape));
            }
        };
    }
}
