package io.github.atlan77c.pptx2picture.internal;

import org.apache.poi.sl.usermodel.TextRun;
import org.apache.poi.xslf.usermodel.XSLFGroupShape;
import org.apache.poi.xslf.usermodel.XSLFShape;
import org.apache.poi.xslf.usermodel.XSLFSlide;
import org.apache.poi.xslf.usermodel.XSLFTable;
import org.apache.poi.xslf.usermodel.XSLFTableCell;
import org.apache.poi.xslf.usermodel.XSLFTableRow;
import org.apache.poi.xslf.usermodel.XSLFTextParagraph;
import org.apache.poi.xslf.usermodel.XSLFTextRun;
import org.apache.poi.xslf.usermodel.XSLFTextShape;
import org.openxmlformats.schemas.drawingml.x2006.main.CTRegularTextRun;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTextCharacterProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.STTextCapsType;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

import java.util.ArrayList;
import java.util.List;
import java.util.Locale;

/**
 * Rend les <b>petites majuscules</b> ({@code <a:rPr cap="small">}).
 *
 * <p>Constat : Apache POI traduit {@code cap="small"} par un simple
 * {@code toLowerCase()} du texte du run (et {@code cap="all"} par un
 * {@code toUpperCase()}). Un texte "Bloc «TITRE »" en petites majuscules dans
 * PowerPoint s'affiche donc en minuscules a taille normale ("bloc «titre »")
 * dans l'image produite, ce qui ne ressemble pas du tout a l'original.
 *
 * <p>Rendu PowerPoint reproduit ici : chaque <em>lettre minuscule</em> est
 * dessinee en capitale reduite (facteur {@link #SMALL_CAPS_SCALE}) ; les
 * majuscules, chiffres, ponctuation et espaces gardent leur taille normale.
 * Les espaces suivent le segment qui les precede, pour ne pas multiplier les
 * runs.
 *
 * <p>Correctif, applique avant le rendu et la mesure du texte par les autres
 * correctifs :
 * <ul>
 *   <li>run sans lettre minuscule melangee (tout en minuscules, ou sans
 *       minuscule du tout) : modification sur place - {@code cap} force a
 *       {@code none}, texte passe en majuscules et taille reduite s'il
 *       s'agissait de minuscules ;</li>
 *   <li>run <em>mixte</em> (ex. "Regle si donnee") : il doit etre scinde en
 *       plusieurs runs de tailles differentes. Comme pour
 *       {@link SymbolFontRunFixer}, la seule insertion fiable passe par
 *       {@link XSLFTextParagraph#addNewTextRun()} (ajout en fin de
 *       paragraphe) ; on reconstruit donc toute la zone du premier run mixte
 *       jusqu'a la fin du paragraphe. Les proprietes de caractere de chaque run
 *       d'origine (police, couleur, gras, souligne, langue...) sont recopiees
 *       a l'identique par copie du XML de ses {@code rPr}, plutot que
 *       propriete par propriete.</li>
 * </ul>
 *
 * <p><b>Limite assumee</b> : si la zone a reconstruire contient autre chose
 * qu'un run ordinaire (saut de ligne {@code <a:br>}, champ automatique), le
 * paragraphe est laisse tel quel (rendu en minuscules, comme avant ce
 * correctif) plutot que de risquer de corrompre l'ordre du texte.
 */
public final class SmallCapsFixer {

    private static final Logger LOG = LoggerFactory.getLogger(SmallCapsFixer.class);

    /** Taille relative des capitales reduites par rapport au texte normal (valeur utilisee par PowerPoint). */
    static final double SMALL_CAPS_SCALE = 0.8;

    private static final double DEFAULT_FONT_SIZE = 18.0;

    private SmallCapsFixer() {
    }

    /**
     * Corrige, in-place, le rendu des runs en petites majuscules du slide.
     * A appeler avant {@code slide.draw(graphics)}.
     *
     * @return le nombre de runs d'origine concernes par une correction.
     */
    public static int fixSmallCaps(XSLFSlide slide) {
        int fixed = 0;
        for (XSLFShape shape : collectTextShapes(slide.getShapes())) {
            XSLFTextShape ts = (XSLFTextShape) shape;
            for (XSLFTextParagraph para : ts.getTextParagraphs()) {
                fixed += fixParagraph(para);
            }
        }
        return fixed;
    }

    /** Un morceau de texte et le fait qu'il faille l'afficher en capitales reduites. */
    private static final class Segment {
        final String text;
        final boolean small;

        Segment(String text, boolean small) {
            this.text = text;
            this.small = small;
        }
    }

    private static int fixParagraph(XSLFTextParagraph para) {
        List<XSLFTextRun> runs = new ArrayList<>(para.getTextRuns());
        int n = runs.size();

        // segments[i] == null : run a laisser intact (pas en petites majuscules, vide ou non ordinaire).
        List<List<Segment>> segments = new ArrayList<>(n);
        int firstMixed = -1;
        boolean any = false;
        for (int i = 0; i < n; i++) {
            List<Segment> segs = isSmallCapsRun(runs.get(i)) ? split(runs.get(i).getRawText()) : null;
            segments.add(segs);
            if (segs != null) {
                any = true;
                if (firstMixed == -1 && segs.size() > 1) {
                    firstMixed = i;
                }
            }
        }
        if (!any) {
            return 0;
        }

        int inPlaceEnd = firstMixed == -1 ? n : firstMixed;
        int touched = 0;
        for (int i = 0; i < inPlaceEnd; i++) {
            List<Segment> segs = segments.get(i);
            if (segs != null) {
                apply(runs.get(i), segs.get(0), baseSize(runs.get(i)));
                touched++;
            }
        }
        if (firstMixed == -1) {
            return touched;
        }

        // Zone a reconstruire : du premier run mixte jusqu'a la fin du paragraphe.
        for (int i = firstMixed; i < n; i++) {
            if (asRegularTextRun(runs.get(i)) == null) {
                if (LOG.isDebugEnabled()) {
                    LOG.debug("run non reconstructible (saut de ligne ou champ) apres un run en petites majuscules "
                            + "melangees, paragraphe laisse intact");
                }
                return touched;
            }
        }

        List<List<Segment>> pendingSegments = new ArrayList<>();
        List<CTTextCharacterProperties> pendingProps = new ArrayList<>();
        List<Double> pendingBase = new ArrayList<>();
        List<Boolean> pendingFromSmallCapsRun = new ArrayList<>();

        for (int i = firstMixed; i < n; i++) {
            XSLFTextRun run = runs.get(i);
            List<Segment> segs = segments.get(i);
            boolean smallCapsRun = segs != null;
            String raw = run.getRawText();
            if (!smallCapsRun) {
                if (raw == null || raw.isEmpty()) {
                    continue; // run vide : rien a recreer, il reste en place sans rien rendre
                }
                segs = new ArrayList<>();
                segs.add(new Segment(raw, false));
            }
            Double base = baseSize(run);
            CTTextCharacterProperties props = copyProps(run);
            int from = 0;
            if (i == firstMixed) {
                // Le premier run mixte est reutilise pour son premier segment.
                apply(run, segs.get(0), base);
                from = 1;
            } else {
                run.setText(""); // contenu repris par les runs ajoutes plus bas, dans le bon ordre
            }
            for (int s = from; s < segs.size(); s++) {
                List<Segment> one = new ArrayList<>(1);
                one.add(segs.get(s));
                pendingSegments.add(one);
                pendingProps.add(props);
                pendingBase.add(base);
                pendingFromSmallCapsRun.add(smallCapsRun);
            }
            touched++;
        }

        for (int p = 0; p < pendingSegments.size(); p++) {
            Segment seg = pendingSegments.get(p).get(0);
            XSLFTextRun newRun = para.addNewTextRun();
            CTRegularTextRun ct = asRegularTextRun(newRun);
            if (pendingProps.get(p) != null) {
                ct.setRPr((CTTextCharacterProperties) pendingProps.get(p).copy());
            }
            newRun.setText(seg.text);
            if (pendingFromSmallCapsRun.get(p)) {
                applyCaps(newRun, seg, pendingBase.get(p));
            }
        }

        if (LOG.isDebugEnabled()) {
            LOG.debug("paragraphe en petites majuscules melangees reconstruit : {} run(s) traite(s), {} ajoute(s)",
                    touched, pendingSegments.size());
        }
        return touched;
    }

    /** Applique le segment a un run existant (premier segment d'un run, ou run sans melange). */
    private static void apply(XSLFTextRun run, Segment seg, Double base) {
        run.setText(seg.text);
        applyCaps(run, seg, base);
    }

    /** Force {@code cap="none"}, et pour un segment de minuscules : majuscules + taille reduite. */
    private static void applyCaps(XSLFTextRun run, Segment seg, Double base) {
        CTRegularTextRun ct = asRegularTextRun(run);
        CTTextCharacterProperties rPr = ct.isSetRPr() ? ct.getRPr() : ct.addNewRPr();
        rPr.setCap(STTextCapsType.NONE);
        if (seg.small) {
            run.setText(seg.text.toUpperCase(Locale.ROOT));
            double size = (base != null ? base : DEFAULT_FONT_SIZE) * SMALL_CAPS_SCALE;
            run.setFontSize(Math.round(size * 100.0) / 100.0);
        }
    }

    private static Double baseSize(XSLFTextRun run) {
        return run.getFontSize();
    }

    private static CTTextCharacterProperties copyProps(XSLFTextRun run) {
        CTRegularTextRun ct = asRegularTextRun(run);
        return ct != null && ct.isSetRPr() ? (CTTextCharacterProperties) ct.getRPr().copy() : null;
    }

    private static boolean isSmallCapsRun(XSLFTextRun run) {
        if (asRegularTextRun(run) == null) {
            return false;
        }
        String text = run.getRawText();
        return text != null && !text.isEmpty() && run.getTextCap() == TextRun.TextCap.SMALL;
    }

    /**
     * Decoupe en segments consecutifs : lettres minuscules (a reduire) d'un cote, tout le
     * reste (majuscules, chiffres, ponctuation) de l'autre. Les espaces suivent le segment
     * precedent (ou le suivant en tete de texte).
     */
    static List<Segment> split(String text) {
        int len = text.length();
        boolean[] small = new boolean[len];
        boolean[] decided = new boolean[len];
        for (int i = 0; i < len; i++) {
            char c = text.charAt(i);
            if (!Character.isWhitespace(c)) {
                small[i] = Character.isLowerCase(c);
                decided[i] = true;
            }
        }
        boolean previous = false;
        boolean havePrevious = false;
        for (int i = 0; i < len; i++) {
            if (decided[i]) {
                previous = small[i];
                havePrevious = true;
            } else if (havePrevious) {
                small[i] = previous;
            }
        }
        int firstDecided = firstDecided(decided);
        for (int i = 0; i < firstDecided && firstDecided < len; i++) {
            small[i] = small[firstDecided]; // espaces de tete : suivent le premier caractere non blanc
        }
        List<Segment> result = new ArrayList<>();
        int start = 0;
        for (int i = 1; i <= len; i++) {
            if (i == len || small[i] != small[start]) {
                result.add(new Segment(text.substring(start, i), small[start]));
                start = i;
            }
        }
        return result;
    }

    private static int firstDecided(boolean[] decided) {
        for (int i = 0; i < decided.length; i++) {
            if (decided[i]) {
                return i;
            }
        }
        return decided.length;
    }

    private static CTRegularTextRun asRegularTextRun(XSLFTextRun run) {
        Object xmlObject = run.getXmlObject();
        return (xmlObject instanceof CTRegularTextRun) ? (CTRegularTextRun) xmlObject : null;
    }

    /** Formes portant du texte, y compris dans les groupes et les cellules de tableau. */
    private static List<XSLFShape> collectTextShapes(List<XSLFShape> shapes) {
        List<XSLFShape> result = new ArrayList<>();
        for (XSLFShape shape : shapes) {
            if (shape instanceof XSLFGroupShape) {
                result.addAll(collectTextShapes(((XSLFGroupShape) shape).getShapes()));
            } else if (shape instanceof XSLFTable) {
                for (XSLFTableRow row : ((XSLFTable) shape).getRows()) {
                    for (XSLFTableCell cell : row.getCells()) {
                        result.add(cell);
                    }
                }
            } else if (shape instanceof XSLFTextShape) {
                result.add(shape);
            }
        }
        return result;
    }
}
