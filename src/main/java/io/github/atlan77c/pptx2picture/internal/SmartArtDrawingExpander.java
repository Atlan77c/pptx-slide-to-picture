package io.github.atlan77c.pptx2picture.internal;

import org.slf4j.Logger;
import org.slf4j.LoggerFactory;
import org.w3c.dom.Document;
import org.w3c.dom.Element;
import org.w3c.dom.Node;
import org.w3c.dom.NodeList;

import javax.xml.XMLConstants;
import javax.xml.parsers.DocumentBuilder;
import javax.xml.parsers.DocumentBuilderFactory;
import javax.xml.transform.OutputKeys;
import javax.xml.transform.Transformer;
import javax.xml.transform.TransformerFactory;
import javax.xml.transform.dom.DOMSource;
import javax.xml.transform.stream.StreamResult;
import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.IOException;
import java.io.InputStream;
import java.nio.charset.StandardCharsets;
import java.util.ArrayList;
import java.util.Enumeration;
import java.util.HashMap;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.regex.Matcher;
import java.util.regex.Pattern;
import java.util.zip.ZipEntry;
import java.util.zip.ZipFile;
import java.util.zip.ZipOutputStream;

/**
 * Rend les diagrammes SmartArt, qu'Apache POI ignore completement : le cadre du diagramme
 * ({@code <p:graphicFrame>} de type {@code diagram}) est remplace, dans le XML de la
 * diapositive, par les formes ordinaires que PowerPoint a DEJA calculees et conservees dans la
 * piece {@code ppt/diagrams/drawingN.xml} ("rendu en cache" du diagramme).
 *
 * <p><b>Isolation, pour ne pas risquer de regression</b> : ce traitement agit AVANT l'ouverture
 * du fichier par POI, sur le seul flux du fichier .pptx, et seulement s'il contient au moins une
 * piece {@code ppt/diagrams/drawing*.xml}. Sans SmartArt, {@link #expandIfNeeded} renvoie {@code
 * null} et le fichier est ouvert exactement comme avant. Toute erreur (XML inattendu, piece
 * manquante...) est avalee et renvoie aussi {@code null} : le rendu retombe sur le comportement
 * historique (diagramme absent), jamais sur un echec. Seuls les XML des diapositives qui portent
 * un SmartArt sont reecrits ; les autres entrees du zip sont recopiees telles quelles.
 *
 * <p><b>Conversion</b> : chaque {@code dsp:sp} du rendu en cache devient un {@code p:sp} (memes
 * enfants : {@code nvSpPr}, {@code spPr}, {@code style}, {@code txBody}), positionne en ajoutant le
 * decalage du cadre du diagramme a son {@code a:xfrm} (le rendu en cache est exprime dans le
 * repere du cadre). La zone de texte propre du SmartArt ({@code dsp:txXfrm}, differente de la
 * forme) est reproduite en ajustant les marges internes ({@code lIns/tIns/rIns/bIns}) du corps de
 * texte. Les formes remplacent le cadre a sa place dans l'arbre des formes : l'ordre
 * d'empilement est conserve.
 *
 * <p><b>Limites assumees</b> : seul le rendu en cache est utilise - un SmartArt sans cache (fichier
 * jamais ouvert dans PowerPoint apres modification) est signale en DEBUG et reste absent ; les
 * groupes ({@code dsp:grpSp}) et images ({@code dsp:pic}) du cache ne sont pas convertis.
 */
public final class SmartArtDrawingExpander {

    /** Marqueur insere dans le nom des formes issues d'un SmartArt ({@code "<cadre> [SmartArt n]"}). */
    static final String NAME_MARKER = " [SmartArt ";

    private static final Logger LOG = LoggerFactory.getLogger(SmartArtDrawingExpander.class);

    /**
     * {@code true} si la forme provient d'un SmartArt developpe par cette classe. Le retour a la
     * ligne de son cache est deja celui de PowerPoint : il ne faut pas le "stabiliser" en
     * reduisant la police (voir {@code OverflowAwareTextFitter}).
     */
    public static boolean isExpandedShape(org.apache.poi.xslf.usermodel.XSLFShape shape) {
        String n = shape == null ? null : shape.getShapeName();
        return n != null && n.contains(NAME_MARKER);
    }

    private static final String NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main";
    private static final String NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static final String NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static final String NS_DGM = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
    private static final String NS_DSP = "http://schemas.microsoft.com/office/drawing/2008/diagram";
    private static final String NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships";
    private static final String TYPE_DRAWING = "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing";

    private static final Pattern SLIDE_ENTRY = Pattern.compile("ppt/slides/slide\\d+\\.xml");
    private static final Pattern DRAWING_ENTRY = Pattern.compile("ppt/diagrams/drawing\\d+\\.xml");
    private static final Pattern DRAWING_REL_ID = Pattern.compile("relId=\"([^\"]+)\"");

    private static final long DEFAULT_LR_INSET = 91440;
    private static final long DEFAULT_TB_INSET = 45720;

    private SmartArtDrawingExpander() {
    }

    /**
     * @return le contenu d'un .pptx equivalent a {@code pptx} dont les SmartArt sont remplaces par
     * leurs formes, ou {@code null} s'il n'y a rien a faire (aucun SmartArt avec rendu en cache) ou
     * en cas d'erreur - auquel cas l'appelant ouvre le fichier d'origine.
     */
    public static byte[] expandIfNeeded(File pptx) {
        try (ZipFile zip = new ZipFile(pptx)) {
            if (!hasDrawingPart(zip)) {
                return null;
            }
            Map<String, byte[]> replacements = new LinkedHashMap<>();
            Enumeration<? extends ZipEntry> en = zip.entries();
            while (en.hasMoreElements()) {
                ZipEntry e = en.nextElement();
                if (SLIDE_ENTRY.matcher(e.getName()).matches()) {
                    byte[] xml = read(zip, e.getName());
                    if (new String(xml, StandardCharsets.UTF_8).contains(NS_DGM)) {
                        byte[] expanded = expandSlide(zip, e.getName(), xml);
                        if (expanded != null) {
                            replacements.put(e.getName(), expanded);
                        }
                    }
                }
            }
            if (replacements.isEmpty()) {
                return null;
            }
            return rewrite(zip, replacements);
        } catch (Exception | StackOverflowError e) {
            LOG.debug("SmartArt : traitement abandonne, fichier ouvert tel quel ({})", e.toString());
            return null;
        }
    }

    private static boolean hasDrawingPart(ZipFile zip) {
        Enumeration<? extends ZipEntry> en = zip.entries();
        while (en.hasMoreElements()) {
            if (DRAWING_ENTRY.matcher(en.nextElement().getName()).matches()) {
                return true;
            }
        }
        return false;
    }

    // ------------------------------------------------------------------ une diapositive

    /** @return le XML reecrit de la diapositive, ou {@code null} si aucun SmartArt n'a pu etre converti. */
    static byte[] expandSlide(ZipFile zip, String slidePath, byte[] slideXml) throws Exception {
        Document slide = parse(slideXml);
        Map<String, String[]> rels = readRels(zip, slidePath); // id -> {type, chemin absolu}
        List<Element> frames = new ArrayList<>();
        collectDiagramFrames(slide.getDocumentElement(), frames);
        if (frames.isEmpty()) {
            return null;
        }
        long nextId = maxShapeId(slide) + 1;
        int converted = 0;
        for (Element frame : frames) {
            String drawingPath = resolveDrawingPath(zip, frame, rels, frames.size());
            String frameName = frameName(frame);
            if (drawingPath == null || zip.getEntry(drawingPath) == null) {
                LOG.debug("SmartArt '{}' ({}) : pas de rendu en cache (drawing*.xml absent) - diagramme ignore",
                        frameName, slidePath);
                continue;
            }
            List<Element> shapes = buildShapes(slide, frame, parse(read(zip, drawingPath)), nextId, frameName);
            if (shapes.isEmpty()) {
                LOG.debug("SmartArt '{}' ({}) : rendu en cache sans forme convertible - diagramme ignore",
                        frameName, slidePath);
                continue;
            }
            nextId += shapes.size();
            Node parent = frame.getParentNode();
            for (Element sp : shapes) {
                parent.insertBefore(sp, frame);
            }
            parent.removeChild(frame);
            converted++;
            LOG.debug("SmartArt '{}' ({}) : {} forme(s) recreee(s) depuis {}", frameName, slidePath, shapes.size(),
                    drawingPath);
        }
        return converted == 0 ? null : serialize(slide);
    }

    private static void collectDiagramFrames(Element e, List<Element> out) {
        NodeList kids = e.getChildNodes();
        for (int i = 0; i < kids.getLength(); i++) {
            if (!(kids.item(i) instanceof Element)) {
                continue;
            }
            Element k = (Element) kids.item(i);
            if (isNs(k, NS_P, "graphicFrame") && isDiagramFrame(k)) {
                out.add(k);
            } else if (isNs(k, NS_P, "spTree") || isNs(k, NS_P, "grpSp") || isNs(k, NS_P, "cSld")) {
                collectDiagramFrames(k, out);
            }
        }
    }

    private static boolean isDiagramFrame(Element frame) {
        NodeList gd = frame.getElementsByTagNameNS(NS_A, "graphicData");
        return gd.getLength() > 0 && NS_DGM.equals(((Element) gd.item(0)).getAttribute("uri"));
    }

    private static String frameName(Element frame) {
        NodeList nv = frame.getElementsByTagNameNS(NS_P, "cNvPr");
        return nv.getLength() > 0 ? ((Element) nv.item(0)).getAttribute("name") : "?";
    }

    /**
     * Chemin de la piece {@code drawingN.xml} d'un cadre : la piece de donnees du diagramme
     * ({@code r:dm}) cite la relation de la diapositive vers son rendu en cache ({@code
     * dsp:dataModelExt relId}). A defaut, repli sur la seule relation {@code diagramDrawing} de la
     * diapositive quand elle n'a qu'un diagramme.
     */
    private static String resolveDrawingPath(ZipFile zip, Element frame, Map<String, String[]> rels, int frameCount)
            throws Exception {
        NodeList ids = frame.getElementsByTagNameNS(NS_DGM, "relIds");
        if (ids.getLength() > 0) {
            String dmId = ((Element) ids.item(0)).getAttributeNS(NS_R, "dm");
            String[] dm = rels.get(dmId);
            if (dm != null && zip.getEntry(dm[1]) != null) {
                Matcher m = DRAWING_REL_ID.matcher(new String(read(zip, dm[1]), StandardCharsets.UTF_8));
                while (m.find()) {
                    String[] r = rels.get(m.group(1));
                    if (r != null && r[0].equals(TYPE_DRAWING)) {
                        return r[1];
                    }
                }
            }
        }
        if (frameCount == 1) {
            String found = null;
            for (String[] r : rels.values()) {
                if (r[0].equals(TYPE_DRAWING)) {
                    if (found != null) {
                        return null;
                    }
                    found = r[1];
                }
            }
            return found;
        }
        return null;
    }

    // ------------------------------------------------------------------ conversion dsp:sp -> p:sp

    private static List<Element> buildShapes(Document slide, Element frame, Document drawing, long firstId,
                                             String frameName) {
        long[] off = frameOffset(frame);
        List<Element> out = new ArrayList<>();
        Element tree = firstChildNs(drawing.getDocumentElement(), NS_DSP, "spTree");
        if (tree == null) {
            return out;
        }
        NodeList kids = tree.getChildNodes();
        for (int i = 0; i < kids.getLength(); i++) {
            if (!(kids.item(i) instanceof Element)) {
                continue;
            }
            Element k = (Element) kids.item(i);
            if (!isNs(k, NS_DSP, "sp")) {
                if (isNs(k, NS_DSP, "grpSp") || isNs(k, NS_DSP, "pic")) {
                    LOG.debug("SmartArt '{}' : element dsp:{} du rendu en cache non converti", frameName,
                            k.getLocalName());
                }
                continue;
            }
            out.add(convertShape(slide, k, off, firstId + out.size(), frameName + NAME_MARKER + (out.size() + 1) + "]"));
        }
        return out;
    }

    private static long[] frameOffset(Element frame) {
        NodeList offs = frame.getElementsByTagNameNS(NS_A, "off");
        if (offs.getLength() == 0) {
            return new long[] {0, 0};
        }
        Element o = (Element) offs.item(0);
        return new long[] {parseLong(o.getAttribute("x")), parseLong(o.getAttribute("y"))};
    }

    private static Element convertShape(Document slide, Element dspSp, long[] frameOff, long id, String name) {
        Element sp = slide.createElementNS(NS_P, "p:sp");
        for (Node c = dspSp.getFirstChild(); c != null; c = c.getNextSibling()) {
            if (!(c instanceof Element)) {
                continue;
            }
            Element ce = (Element) c;
            if (isNs(ce, NS_DSP, "txXfrm")) {
                continue; // traite plus bas, via les marges du corps de texte
            }
            sp.appendChild(convertNode(slide, ce));
        }
        // identite : id unique et nom lisible
        NodeList nv = sp.getElementsByTagNameNS(NS_P, "cNvPr");
        if (nv.getLength() > 0) {
            Element cNv = (Element) nv.item(0);
            cNv.setAttribute("id", Long.toString(id));
            cNv.setAttribute("name", name);
        }
        // position : decalage du cadre
        Element spPr = firstChildNs(sp, NS_P, "spPr");
        long[] xfrm = null; // x, y, cx, cy
        if (spPr != null) {
            Element x = firstChildNs(spPr, NS_A, "xfrm");
            if (x != null) {
                Element off = firstChildNs(x, NS_A, "off");
                Element ext = firstChildNs(x, NS_A, "ext");
                if (off != null && ext != null) {
                    xfrm = new long[] {parseLong(off.getAttribute("x")), parseLong(off.getAttribute("y")),
                            parseLong(ext.getAttribute("cx")), parseLong(ext.getAttribute("cy"))};
                    off.setAttribute("x", Long.toString(xfrm[0] + frameOff[0]));
                    off.setAttribute("y", Long.toString(xfrm[1] + frameOff[1]));
                }
            }
        }
        // PowerPoint ajuste lui-meme la taille du texte d'un SmartArt a sa forme ("noAutofit" dans le
        // cache = deja ajuste). Les metriques Java2D surestimant la hauteur du texte, on declare un
        // retrecissement automatique : le correcteur de debordement ne reduit alors le texte que pour
        // le faire tenir dans sa PROPRE forme, jamais pour eviter une forme voisine (chevauchement voulu).
        Element txBodyAuto = firstChildNs(sp, NS_P, "txBody");
        Element bodyPrAuto = txBodyAuto == null ? null : firstChildNs(txBodyAuto, NS_A, "bodyPr");
        if (bodyPrAuto != null) {
            Element no = firstChildNs(bodyPrAuto, NS_A, "noAutofit");
            if (no != null) {
                bodyPrAuto.replaceChild(target_normAutofit(sp.getOwnerDocument()), no);
            }
        }
        if (txBodyAuto != null) {
            materializeEmptyParagraphs(txBodyAuto);
        }
        // zone de texte propre du SmartArt -> marges internes
        Element txXfrm = firstChildNs(dspSp, NS_DSP, "txXfrm");
        Element txBody = firstChildNs(sp, NS_P, "txBody");
        if (txXfrm != null && txBody != null && xfrm != null) {
            Element bodyPr = firstChildNs(txBody, NS_A, "bodyPr");
            Element off = firstChildNs(txXfrm, NS_A, "off");
            Element ext = firstChildNs(txXfrm, NS_A, "ext");
            if (bodyPr != null && off != null && ext != null) {
                long tx = parseLong(off.getAttribute("x")), ty = parseLong(off.getAttribute("y"));
                long tcx = parseLong(ext.getAttribute("cx")), tcy = parseLong(ext.getAttribute("cy"));
                long l = inset(bodyPr, "lIns", DEFAULT_LR_INSET), t = inset(bodyPr, "tIns", DEFAULT_TB_INSET);
                long r = inset(bodyPr, "rIns", DEFAULT_LR_INSET), b = inset(bodyPr, "bIns", DEFAULT_TB_INSET);
                bodyPr.setAttribute("lIns", Long.toString(Math.max(0, tx - xfrm[0] + l)));
                bodyPr.setAttribute("tIns", Long.toString(Math.max(0, ty - xfrm[1] + t)));
                bodyPr.setAttribute("rIns", Long.toString(Math.max(0, xfrm[0] + xfrm[2] - (tx + tcx) + r)));
                bodyPr.setAttribute("bIns", Long.toString(Math.max(0, xfrm[1] + xfrm[3] - (ty + tcy) + b)));
            }
        }
        return sp;
    }

    /**
     * Un paragraphe vide (seul {@code a:endParaRPr}) est mesure par POI avec la taille de police PAR
     * DEFAUT (18 pt) et non celle de {@code endParaRPr} : dans une petite forme SmartArt (texte 7 pt)
     * il occupe alors plusieurs lignes et fait reduire tout le texte. On le remplace par un paragraphe
     * d'une espace a la taille voulue, sans puce (PowerPoint n'en dessine pas pour un paragraphe vide).
     */
    private static void materializeEmptyParagraphs(Element txBody) {
        NodeList paras = txBody.getElementsByTagNameNS(NS_A, "p");
        for (int i = 0; i < paras.getLength(); i++) {
            Element p = (Element) paras.item(i);
            Element end = firstChildNs(p, NS_A, "endParaRPr");
            if (end == null || firstChildNs(p, NS_A, "r") != null || firstChildNs(p, NS_A, "fld") != null
                    || firstChildNs(p, NS_A, "br") != null) {
                continue;
            }
            Document doc = p.getOwnerDocument();
            Element r = doc.createElementNS(NS_A, "a:r");
            Element rPr = (Element) doc.importNode(end, true);
            doc = p.getOwnerDocument();
            Element rPrRenamed = doc.createElementNS(NS_A, "a:rPr");
            org.w3c.dom.NamedNodeMap at = rPr.getAttributes();
            for (int k = 0; k < at.getLength(); k++) {
                rPrRenamed.setAttribute(at.item(k).getNodeName(), at.item(k).getNodeValue());
            }
            for (Node c = rPr.getFirstChild(); c != null; c = c.getNextSibling()) {
                rPrRenamed.appendChild(c.cloneNode(true));
            }
            r.appendChild(rPrRenamed);
            Element t = doc.createElementNS(NS_A, "a:t");
            t.setTextContent(" ");
            r.appendChild(t);
            p.insertBefore(r, end);
            Element pPr = firstChildNs(p, NS_A, "pPr");
            if (pPr != null) {
                for (String bu : new String[] {"buChar", "buAutoNum", "buBlip"}) {
                    Element e = firstChildNs(pPr, NS_A, bu);
                    if (e != null) {
                        pPr.replaceChild(doc.createElementNS(NS_A, "a:buNone"), e);
                    }
                }
            }
        }
    }

    private static Element target_normAutofit(Document doc) {
        return doc.createElementNS(NS_A, "a:normAutofit");
    }

    /** Copie profonde ; les elements {@code dsp:*} deviennent {@code p:*}, le reste ({@code a:*}) est importe tel quel. */
    private static Node convertNode(Document target, Element src) {
        if (!NS_DSP.equals(src.getNamespaceURI())) {
            return target.importNode(src, true);
        }
        Element copy = target.createElementNS(NS_P, "p:" + src.getLocalName());
        org.w3c.dom.NamedNodeMap attrs = src.getAttributes();
        for (int i = 0; i < attrs.getLength(); i++) {
            Node a = attrs.item(i);
            if (a.getNodeName().startsWith("xmlns") || "modelId".equals(a.getLocalName())) {
                continue;
            }
            copy.setAttribute(a.getNodeName(), a.getNodeValue());
        }
        for (Node c = src.getFirstChild(); c != null; c = c.getNextSibling()) {
            if (c instanceof Element) {
                copy.appendChild(convertNode(target, (Element) c));
            } else if (c.getNodeType() == Node.TEXT_NODE) {
                copy.appendChild(target.createTextNode(c.getNodeValue()));
            }
        }
        return copy;
    }

    private static long inset(Element bodyPr, String attr, long def) {
        return bodyPr.hasAttribute(attr) ? parseLong(bodyPr.getAttribute(attr)) : def;
    }

    // ------------------------------------------------------------------ utilitaires

    private static long maxShapeId(Document slide) {
        long max = 0;
        NodeList nv = slide.getElementsByTagNameNS(NS_P, "cNvPr");
        for (int i = 0; i < nv.getLength(); i++) {
            max = Math.max(max, parseLong(((Element) nv.item(i)).getAttribute("id")));
        }
        return max;
    }

    private static long parseLong(String s) {
        try {
            return Long.parseLong(s.trim());
        } catch (RuntimeException e) {
            return 0;
        }
    }

    private static boolean isNs(Element e, String ns, String local) {
        return ns.equals(e.getNamespaceURI()) && local.equals(e.getLocalName());
    }

    private static Element firstChildNs(Element parent, String ns, String local) {
        for (Node c = parent.getFirstChild(); c != null; c = c.getNextSibling()) {
            if (c instanceof Element && isNs((Element) c, ns, local)) {
                return (Element) c;
            }
        }
        return null;
    }

    /** Relations d'une piece : id -> {type, chemin absolu dans le zip}. */
    private static Map<String, String[]> readRels(ZipFile zip, String partPath) throws Exception {
        int slash = partPath.lastIndexOf('/');
        String dir = partPath.substring(0, slash);
        String relPath = dir + "/_rels/" + partPath.substring(slash + 1) + ".rels";
        Map<String, String[]> out = new HashMap<>();
        if (zip.getEntry(relPath) == null) {
            return out;
        }
        Document doc = parse(read(zip, relPath));
        NodeList list = doc.getElementsByTagNameNS(NS_REL, "Relationship");
        for (int i = 0; i < list.getLength(); i++) {
            Element r = (Element) list.item(i);
            if ("External".equals(r.getAttribute("TargetMode"))) {
                continue;
            }
            out.put(r.getAttribute("Id"), new String[] {r.getAttribute("Type"), resolve(dir, r.getAttribute("Target"))});
        }
        return out;
    }

    private static String resolve(String baseDir, String target) {
        if (target.startsWith("/")) {
            return target.substring(1);
        }
        List<String> parts = new ArrayList<>();
        for (String p : (baseDir + "/" + target).split("/")) {
            if (p.equals("..")) {
                if (!parts.isEmpty()) {
                    parts.remove(parts.size() - 1);
                }
            } else if (!p.isEmpty() && !p.equals(".")) {
                parts.add(p);
            }
        }
        return String.join("/", parts);
    }

    private static byte[] read(ZipFile zip, String name) throws IOException {
        try (InputStream in = zip.getInputStream(zip.getEntry(name))) {
            return in.readAllBytes();
        }
    }

    private static Document parse(byte[] xml) throws Exception {
        DocumentBuilderFactory f = DocumentBuilderFactory.newInstance();
        f.setNamespaceAware(true);
        f.setFeature(XMLConstants.FEATURE_SECURE_PROCESSING, true);
        f.setFeature("http://apache.org/xml/features/disallow-doctype-decl", true);
        DocumentBuilder b = f.newDocumentBuilder();
        return b.parse(new ByteArrayInputStream(xml));
    }

    private static byte[] serialize(Document doc) throws Exception {
        Transformer t = TransformerFactory.newInstance().newTransformer();
        t.setOutputProperty(OutputKeys.ENCODING, "UTF-8");
        t.setOutputProperty(OutputKeys.STANDALONE, "yes");
        ByteArrayOutputStream out = new ByteArrayOutputStream();
        t.transform(new DOMSource(doc), new StreamResult(out));
        return out.toByteArray();
    }

    private static byte[] rewrite(ZipFile zip, Map<String, byte[]> replacements) throws IOException {
        ByteArrayOutputStream bytes = new ByteArrayOutputStream();
        try (ZipOutputStream out = new ZipOutputStream(bytes)) {
            Enumeration<? extends ZipEntry> en = zip.entries();
            while (en.hasMoreElements()) {
                ZipEntry e = en.nextElement();
                out.putNextEntry(new ZipEntry(e.getName()));
                byte[] repl = replacements.get(e.getName());
                if (repl != null) {
                    out.write(repl);
                } else {
                    try (InputStream in = zip.getInputStream(e)) {
                        in.transferTo(out);
                    }
                }
                out.closeEntry();
            }
        }
        return bytes.toByteArray();
    }
}
