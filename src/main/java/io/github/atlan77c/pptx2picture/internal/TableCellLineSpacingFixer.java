package io.github.atlan77c.pptx2picture.internal;

import org.apache.poi.xslf.usermodel.XSLFGroupShape;
import org.apache.poi.xslf.usermodel.XSLFShape;
import org.apache.poi.xslf.usermodel.XSLFSlide;
import org.apache.poi.xslf.usermodel.XSLFTable;
import org.apache.poi.xslf.usermodel.XSLFTableCell;
import org.apache.poi.xslf.usermodel.XSLFTableRow;
import org.apache.poi.xslf.usermodel.XSLFTextParagraph;
import org.apache.poi.xslf.usermodel.XSLFTextRun;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

import java.awt.Graphics2D;
import java.awt.geom.Rectangle2D;
import java.util.ArrayList;
import java.util.Collections;
import java.util.IdentityHashMap;
import java.util.List;
import java.util.Map;
import java.util.Set;

/**
 * Applique aux cellules d'un tableau natif ({@link XSLFTable}) le meme correctif de
 * fidelite d'interligne que {@link OverflowAwareTextFitter#correctPercentLineSpacingForFidelity}
 * applique deja aux formes de texte autonomes - voir la section "Hors de portee : les
 * cellules de tableau natif" de la Javadoc de cette derniere pour le constat complet.
 *
 * <h2>Cas reel a l'origine de ce correctif (2026-09-04)</h2>
 * <p>Signale par l'utilisateur : sur un document interne reel, slide 18,
 * tableau "Tableau 6". Une cellule de la colonne "Analyse"
 * (3 paragraphes, aucun {@code <a:pPr>} local - interligne entierement herite, donc en
 * pourcentage) affichait un texte visiblement plus haut que chez PowerPoint, au point de
 * chevaucher la cellule de la ligne suivante dans la meme colonne. Diagnostic de
 * l'utilisateur, confirme par lecture du XML et du code source POI 5.2.5 (miroir GitHub
 * officiel) : pas un veritable chevauchement de mise en page, mais le meme repli interne
 * +15% de POI (au lieu du modele reel de PowerPoint, {@code taille x
 * LINE_HEIGHT_FIDELITY_FACTOR}) deja documente et corrige pour les formes de texte
 * normales - jamais applique ici car aucun des correctifs existants ne parcourt les
 * cellules de tableau (voir Javadoc de {@link OverflowAwareTextFitter}, section
 * ci-dessus).
 *
 * <h2>Pourquoi une classe dediee plutot qu'etendre {@link OverflowAwareTextFitter}</h2>
 * <p>{@code XSLFTableCell} EST une {@link org.apache.poi.xslf.usermodel.XSLFTextShape}
 * (elle en herite directement), donc {@link
 * OverflowAwareTextFitter#correctPercentLineSpacingForFidelity} s'applique telle quelle,
 * sans aucune modification, a une cellule. Mais integrer les cellules au parcours
 * generique de {@link OverflowAwareTextFitter#fitOverflowingText} exposerait aussi les
 * cellules a ses AUTRES garde-fous (marge de retour a la ligne horizontale, exemption
 * sommaire/callout, mesure des paragraphes vides en fin de bloc via {@code
 * VisibleTextMeasurer}...), tous calibres et testes uniquement pour des formes autonomes
 * - jamais pour la geometrie particuliere d'un tableau (lignes qui grandissent
 * dynamiquement selon le contenu, cellules fusionnees sur plusieurs lignes/colonnes). Une
 * classe dediee, au perimetre volontairement plus etroit (uniquement le correctif
 * d'interligne, plus un retrecissement de police en toute derniere extremite), evite ce
 * risque de regression non maitrise sur l'ensemble des fichiers deja confirmes par
 * l'utilisateur.
 *
 * <h2>Pourquoi deux passes distinctes sur le meme tableau</h2>
 * <p>{@code XSLFTableCell#getAnchor()} declenche, a son PREMIER appel sur n'importe
 * quelle cellule du tableau, un recalcul de la geometrie de TOUTES ses cellules ({@code
 * XSLFTable#updateCellAnchor()}, qui grandit chaque ligne selon {@code
 * DrawTextShape#getTextHeight()} de ses cellules - voir Javadoc de {@link
 * OverflowAwareTextFitter}). Corriger l'interligne d'une cellule APRES avoir deja lu
 * l'ancre d'une autre cellule du meme tableau appellerait ce recalcul une seconde fois de
 * toute facon (voir plus bas), mais avec un risque d'ordre subtil si un appelant futur
 * lisait une ancre entre-temps pour un autre besoin. Cette classe fixe l'ordre
 * explicitement : {@link #fixTableCellLineSpacing} corrige d'abord l'interligne de
 * TOUTES les cellules du tableau (phase A), puis force explicitement {@code
 * table.updateCellAnchor()} une seule fois (recalcul a partir des interlignes deja
 * corriges), avant de ne mesurer/retrecir que si necessaire (phase B) - jamais l'inverse.
 *
 * <h2>Retrecissement de secours (phase B)</h2>
 * <p>Le correctif d'interligne seul (phase A) resout la tres grande majorite du
 * chevauchement mesure (c'est le mecanisme diagnostique reel, voir ci-dessus). Un residu
 * peut neanmoins subsister : {@code correctPercentLineSpacingForFidelity} ne corrige pas
 * la hauteur propre de la toute premiere ligne d'un bloc (limite deja documentee), et la
 * mesure utilisee par {@code updateCellAnchor()} pour agrandir la ligne ({@code
 * DrawTextShape#getTextHeight()}, sans {@link Graphics2D} explicite) peut differer
 * legerement du {@link Graphics2D} reel utilise pour le rendu final. Phase B mesure donc,
 * pour chaque cellule NON fusionnee ({@code getGridSpan()==1 && getRowSpan()==1} - comme
 * la premiere passe de {@code updateCellAnchor()} elle-meme, qui ignore les cellules
 * fusionnees pour le calcul de hauteur de ligne), si {@code cell.getTextHeight(graphics)}
 * depasse encore sa propre ancre (deja recalculee en phase A) et, si oui, retrecit sa
 * police par paliers - reutilisant {@link OverflowAwareTextFitter#STEP}, {@link
 * OverflowAwareTextFitter#MIN_SCALE}, {@link OverflowAwareTextFitter#MAX_ITER} et {@link
 * OverflowAwareTextFitter#SAFETY_MARGIN} (partages, package-private) plutot que dupliquer
 * ces valeurs calibrees - jusqu'a tenir dans {@code anchor.getHeight() * SAFETY_MARGIN},
 * sans notion de collision avec une forme voisine (a la difference du retrecissement
 * "force" de {@link OverflowAwareTextFitter} pour l'autofit {@code NONE}) : une cellule de
 * tableau n'a pas d'equivalent de debordement volontaire - PowerPoint agrandirait
 * simplement la ligne, ce que notre rendu ne fait pas dynamiquement au dessin (voir
 * Javadoc de {@link OverflowAwareTextFitter}, meme section) - donc tout depassement
 * residuel de sa propre ancre reste toujours un artefact de mesure a corriger.
 *
 * <p><b>Cellules fusionnees, portee non couverte</b> : ni la phase A (qui s'applique a
 * toutes les cellules, fusionnees ou non - la correction d'interligne reste toujours
 * benefique) ni la phase B (volontairement restreinte aux cellules simples, comme {@code
 * updateCellAnchor()} lui-meme) ne traitent le cas d'une cellule fusionnee dont le texte
 * deborderait encore apres correction d'interligne. Non rencontre a ce jour sur les
 * fichiers reels traites par ce projet.
 */
public final class TableCellLineSpacingFixer {

    private static final Logger LOG = LoggerFactory.getLogger(TableCellLineSpacingFixer.class);

    private TableCellLineSpacingFixer() {
    }

    /**
     * Corrige, in-place, l'interligne (et, en dernier recours, la taille de police) des
     * cellules de tableau du slide dont le texte visible deborderait sinon de sa propre
     * ligne - voir Javadoc de la classe. A appeler avant {@code slide.draw(graphics)}.
     *
     * @return le nombre de cellules dont la police a ete retrecie en phase B (voir Javadoc
     *         de la classe) - ne comptabilise PAS les corrections d'interligne de la phase
     *         A (qui n'a pas d'effet visuel mesurable independamment, seulement une
     *         hauteur mesuree corrigee), meme convention que {@link
     *         OverflowAwareTextFitter#fitOverflowingText}, dont le retour ne comptabilise
     *         pas non plus son propre cinquieme garde-fou (interligne).
     */
    public static int fixTableCellLineSpacing(XSLFSlide slide, Graphics2D graphics) {
        int count = 0;
        for (XSLFTable table : collectTables(slide.getShapes())) {
            count += fixTable(table, graphics);
        }
        return count;
    }

    private static int fixTable(XSLFTable table, Graphics2D graphics) {
        List<XSLFTableCell> cells = collectCellsWithVisibleText(table);
        if (cells.isEmpty()) {
            updateAnchors(table); // pas de texte a corriger, mais l'ecart de 2 pt de POI doit disparaitre
            return 0;
        }

        // Hauteur DECLAREE du tableau (cadre graphicFrame) : dans PowerPoint, c'est la hauteur
        // reelle (somme des lignes, grandies selon leur contenu). A lire avant tout recalcul.
        Rectangle2D frame = table.getAnchor();
        double declaredHeight = frame == null ? 0 : frame.getHeight();

        // Phase A : corrige l'interligne de TOUTES les cellules du tableau avant de lire
        // la moindre ancre - voir Javadoc de la classe pour la raison de cet ordre.
        for (XSLFTableCell cell : cells) {
            OverflowAwareTextFitter.correctPercentLineSpacingForFidelity(cell, graphics);
        }

        // Force le recalcul de la geometrie du tableau a partir des interlignes deja
        // corriges (plutot que de compter sur le cache paresseux de getAnchor(), qui
        // pourrait avoir ete rempli plus tot par un autre correctif avec des valeurs
        // non corrigees) - voir Javadoc de la classe.
        updateAnchors(table);

        // Phase B : retrecissement de secours, uniquement pour les cellules simples
        // (voir Javadoc de la classe) dont le texte deborde encore de sa propre ligne
        // apres la correction d'interligne ci-dessus.
        int count = 0;
        for (XSLFTableCell cell : cells) {
            if (cell.getGridSpan() != 1 || cell.getRowSpan() != 1) {
                continue;
            }
            if (shrinkIfStillOverflowing(cell, graphics)) {
                count++;
            }
        }

        // Phase C : calage sur la hauteur declaree du tableau.
        calibrateTableToDeclaredHeight(table, cells, graphics, frame, declaredHeight);

        // Phase D : si les hauteurs de ligne stockees sont fiables, on les impose.
        boolean pinned = pinRowsToStoredHeights(table, frame, declaredHeight);

        // Phase E : si les hauteurs enregistrees ne font pas foi, la compression d'interligne de la
        // phase C ne garantit pas que chaque ligne contienne son texte REEL (mesure avec le vrai
        // Graphics2D de dessin) : on redistribue les hauteurs de ligne.
        if (!pinned) {
            count += fitRowsToRealTextHeight(table, cells, graphics, frame, declaredHeight);
        }

        // Phase F : le cadre enregistre est la hauteur REELLE du tableau chez PowerPoint (somme des
        // lignes, grandies selon leur contenu) ; les formes posees a la main a cote des lignes (points
        // de gravite, icones...) y sont alignees. Les phases C/E s'arretent sous ce cadre (marge de 3 %,
        // lignes au besoin du texte Java2D) : l'ecart est redistribue pour que le bas du tableau et les
        // lignes retombent la ou PowerPoint les dessine.
        if (!pinned) {
            distributeRemainingHeight(table, frame, declaredHeight);
        }
        logRowHeights(table, frame, declaredHeight, pinned);
        return count;
    }

    /** Ecart maximal (part du cadre) redistribue en phase F : au-dela, le cadre est juge peu fiable. */
    static final double MAX_REDISTRIBUTED_SHARE = 0.20;

    /**
     * Phase F : repartit sur les lignes l'ecart entre le cadre declare et la somme actuelle des
     * hauteurs, au prorata de ce dont chaque ligne a deja grandi par rapport a sa hauteur enregistree
     * (une ligne que Java2D a du agrandir l'est aussi chez PowerPoint, en general davantage) ; a
     * defaut, au prorata de la hauteur actuelle. Ne reduit jamais une ligne.
     */
    static void distributeRemainingHeight(XSLFTable table, Rectangle2D frame, double declaredHeight) {
        if (frame == null || declaredHeight <= 0) {
            return;
        }
        List<XSLFTableRow> rows = table.getRows();
        int nRows = rows.size();
        if (nRows == 0) {
            return;
        }
        double[] current = new double[nRows];
        double[] growth = new double[nRows];
        double total = 0;
        double totalGrowth = 0;
        for (int r = 0; r < nRows; r++) {
            for (XSLFTableCell c : rows.get(r).getCells()) {
                Rectangle2D a = c == null ? null : c.getAnchor();
                if (a != null && c.getRowSpan() == 1) {
                    current[r] = Math.max(current[r], a.getHeight());
                }
            }
            current[r] = Math.max(current[r], rows.get(r).getHeight());
            growth[r] = Math.max(0, current[r] - rows.get(r).getHeight());
            total += current[r];
            totalGrowth += growth[r];
        }
        double leftover = declaredHeight - total;
        if (leftover < 0.5 || leftover > declaredHeight * MAX_REDISTRIBUTED_SHARE) {
            return;
        }
        double[] heights = new double[nRows];
        for (int r = 0; r < nRows; r++) {
            double weight = totalGrowth > 0.5 ? growth[r] / totalGrowth : current[r] / total;
            heights[r] = current[r] + leftover * weight;
        }
        applyRowHeights(table, heights);
    }

    /** Journal a la demande (voir {@link DebugLog}) : hauteurs enregistrees / finales de chaque ligne. */
    private static void logRowHeights(XSLFTable table, Rectangle2D frame, double declaredHeight, boolean pinned) {
        if (!DebugLog.isEnabled()) {
            return;
        }
        StringBuilder sb = new StringBuilder();
        double sumStored = 0;
        double sumFinal = 0;
        List<XSLFTableRow> rows = table.getRows();
        for (int r = 0; r < rows.size(); r++) {
            double stored = rows.get(r).getHeight();
            double fin = 0;
            for (XSLFTableCell c : rows.get(r).getCells()) {
                Rectangle2D a = c == null ? null : c.getAnchor();
                if (a != null && c.getRowSpan() == 1) {
                    fin = Math.max(fin, a.getHeight());
                }
            }
            sumStored += stored;
            sumFinal += fin;
            sb.append(String.format(java.util.Locale.ROOT, " L%d=%.1f/%.1f", r + 1, stored, fin));
        }
        DebugLog.log("Tableau %s : cadre declare %.1fpt, somme enregistree %.1fpt, somme finale %.1fpt, "
                + "lignes imposees=%s ; lignes (enregistree/finale) :%s",
                table.getShapeName(), declaredHeight, sumStored, sumFinal, pinned, sb);
    }

    /**
     * Quand la somme des hauteurs de ligne enregistrees dans le fichier egale la hauteur du
     * cadre du tableau (PowerPoint les enregistre alors a leur valeur reelle, grandies selon
     * le contenu), ces hauteurs font foi : les formes posees a la main a cote de chaque ligne
     * (icones, images) sont alignees dessus. La surestimation de Java2D ne doit donc jamais
     * agrandir une ligne : les ancres des cellules sont fixees sur les hauteurs enregistrees.
     * Si la somme est inferieure au cadre (hauteurs minimales seulement), rien n'est fait.
     */
    static boolean pinRowsToStoredHeights(XSLFTable table, Rectangle2D frame, double declaredHeight) {
        if (frame == null || declaredHeight <= 0) {
            return false;
        }
        List<XSLFTableRow> rows = table.getRows();
        double sum = 0;
        for (XSLFTableRow row : rows) {
            sum += row.getHeight();
        }
        if (Math.abs(sum - declaredHeight) > declaredHeight * 0.015) {
            return false;
        }
        double[] top = new double[rows.size() + 1];
        top[0] = frame.getY();
        for (int r = 0; r < rows.size(); r++) {
            top[r + 1] = top[r] + rows.get(r).getHeight();
        }
        Set<XSLFTableCell> seen = Collections.newSetFromMap(new IdentityHashMap<>());
        int pinned = 0;
        for (int r = 0; r < rows.size(); r++) {
            for (XSLFTableCell cell : rows.get(r).getCells()) {
                if (cell == null || !seen.add(cell)) {
                    continue;
                }
                Rectangle2D a = cell.getAnchor();
                if (a == null) {
                    continue;
                }
                int last = Math.min(rows.size(), r + Math.max(1, cell.getRowSpan()));
                Rectangle2D pinnedAnchor = new Rectangle2D.Double(a.getX(), top[r], a.getWidth(), top[last] - top[r]);
                if (Math.abs(pinnedAnchor.getHeight() - a.getHeight()) > 0.01
                        || Math.abs(pinnedAnchor.getY() - a.getY()) > 0.01) {
                    pinned++;
                }
                cell.setAnchor(pinnedAnchor);
            }
        }
        if (pinned > 0 && LOG.isDebugEnabled()) {
            LOG.debug("Tableau {} : {} cellule(s) recalee(s) sur les hauteurs de ligne enregistrees (somme {}pt)",
                    table.getShapeName(), pinned, Math.round(sum));
        }
        return true;
    }

    /**
     * {@code table.updateCellAnchor()} de POI 5.2.5 ajoute 2 pt apres CHAQUE colonne et apres CHAQUE
     * ligne : la derniere colonne d'un tableau de 9 colonnes est decalee de 16 pt, les lignes
     * s'ecartent (PowerPoint les colle). Cette methode relance le calcul de POI puis remet chaque
     * cellule a sa position exacte (cumul des largeurs de colonnes / des hauteurs de lignes, ces
     * dernieres telles que POI les a calculees, grandies selon le texte), cellules fusionnees
     * comprises.
     */
    static void updateAnchors(XSLFTable table) {
        table.updateCellAnchor();
        removeCellSpacing(table);
    }

    static void removeCellSpacing(XSLFTable table) {
        List<XSLFTableRow> rows = table.getRows();
        int nRows = rows.size();
        int nCols = table.getNumberOfColumns();
        Rectangle2D frame = table.getAnchor();
        if (nRows == 0 || nCols == 0 || frame == null) {
            return;
        }
        double[] left = new double[nCols + 1];
        left[0] = frame.getX();
        for (int c = 0; c < nCols; c++) {
            left[c + 1] = left[c] + table.getColumnWidth(c);
        }
        double[] top = new double[nRows + 1];
        top[0] = frame.getY();
        for (int r = 0; r < nRows; r++) {
            double h = rows.get(r).getHeight();
            double grown = 0;
            for (int c = 0; c < nCols; c++) {
                XSLFTableCell cell = table.getCell(r, c);
                Rectangle2D a = cell == null ? null : cell.getAnchor();
                if (a != null && cell.getRowSpan() == 1) {
                    grown = Math.max(grown, a.getHeight());
                }
            }
            top[r + 1] = top[r] + Math.max(h, grown);
        }
        for (int r = 0; r < nRows; r++) {
            for (int c = 0; c < nCols; c++) {
                XSLFTableCell cell = table.getCell(r, c);
                if (cell == null) {
                    continue;
                }
                int c2 = Math.min(nCols, c + Math.max(1, cell.getGridSpan()));
                int r2 = Math.min(nRows, r + Math.max(1, cell.getRowSpan()));
                cell.setAnchor(new Rectangle2D.Double(left[c], top[r], left[c2] - left[c], top[r2] - top[r]));
            }
        }
    }

    /**
     * Phase E. Apres la phase C (compression uniforme de l'interligne jusqu'a 97 % du cadre), certaines
     * lignes sont plus basses que leur texte reel (mesure avec le {@link Graphics2D} de dessin, plus
     * fiable que le calcul sans contexte de POI) : le texte deborde alors sur la ligne suivante, alors
     * que d'autres lignes ont du jeu et que le tableau entier tient souvent dans le cadre declare.
     * Chaque ligne recoit la hauteur dont son texte a besoin ; l'excedent est pris d'abord sur la
     * hauteur declaree encore disponible, puis sur le jeu des autres lignes (jamais sous leur propre
     * besoin ni sous leur hauteur enregistree). Si cela ne suffit pas, la part manquante est repartie
     * au prorata : la hauteur declaree du tableau prime (sinon son bas sortirait de la slide), et le
     * texte residuel qui deborde encore de sa ligne est retreci par paliers comme en phase B.
     *
     * @return le nombre de cellules dont la police a ete retrecie.
     */
    static int fitRowsToRealTextHeight(XSLFTable table, List<XSLFTableCell> cells, Graphics2D graphics,
            Rectangle2D frame, double declaredHeight) {
        List<XSLFTableRow> rows = table.getRows();
        int nRows = rows.size();
        int nCols = table.getNumberOfColumns();
        if (frame == null || declaredHeight <= 0 || nRows == 0 || nCols == 0) {
            return 0;
        }
        Set<XSLFTableCell> withText = Collections.newSetFromMap(new IdentityHashMap<>());
        withText.addAll(cells);
        double[] current = new double[nRows];
        double[] need = new double[nRows];
        for (int r = 0; r < nRows; r++) {
            for (int c = 0; c < nCols; c++) {
                XSLFTableCell cell = table.getCell(r, c);
                Rectangle2D a = cell == null ? null : cell.getAnchor();
                if (a == null || cell.getRowSpan() != 1) {
                    continue;
                }
                current[r] = Math.max(current[r], a.getHeight());
                if (withText.contains(cell)) {
                    double t = OverflowAwareTextFitter.measureTextHeightSafely(cell, graphics);
                    if (!Double.isNaN(t)) {
                        need[r] = Math.max(need[r], t);
                    }
                }
            }
        }
        double[] deficit = new double[nRows];
        double[] slack = new double[nRows];
        double totalDeficit = 0;
        double totalSlack = 0;
        double currentTotal = 0;
        for (int r = 0; r < nRows; r++) {
            currentTotal += current[r];
            deficit[r] = Math.max(0, need[r] - current[r]);
            double floor = Math.max(need[r], rows.get(r).getHeight());
            slack[r] = Math.max(0, current[r] - floor);
            totalDeficit += deficit[r];
            totalSlack += slack[r];
        }
        if (totalDeficit < 0.5) {
            return 0;
        }
        double free = Math.max(0, declaredHeight - currentTotal);
        double available = free + totalSlack;
        double granted = Math.min(totalDeficit, available);
        double ratio = granted / totalDeficit;
        double fromSlack = Math.max(0, granted - free);
        double[] heights = new double[nRows];
        for (int r = 0; r < nRows; r++) {
            heights[r] = current[r] + deficit[r] * ratio
                    - (totalSlack > 0 ? slack[r] * (fromSlack / totalSlack) : 0);
        }
        applyRowHeights(table, heights);
        int shrunk = 0;
        if (ratio < 1.0) {
            for (XSLFTableCell cell : cells) {
                if (cell.getGridSpan() == 1 && cell.getRowSpan() == 1
                        && (tightenSpacingToAnchor(cell, graphics) ? shrinkToAnchor(cell, graphics) : false)) {
                    shrunk++;
                }
            }
        }
        if (LOG.isDebugEnabled()) {
            LOG.debug("Tableau {} : hauteurs de ligne redistribuees selon le texte reel (deficit {}pt, "
                            + "accorde {}pt, declaree {}pt, {} cellule(s) retrecie(s))",
                    table.getShapeName(), Math.round(totalDeficit), Math.round(granted),
                    Math.round(declaredHeight), shrunk);
        }
        return shrunk;
    }

    /** Replace toutes les cellules selon des hauteurs de ligne explicites (largeurs de colonnes inchangees). */
    static void applyRowHeights(XSLFTable table, double[] heights) {
        List<XSLFTableRow> rows = table.getRows();
        int nRows = rows.size();
        int nCols = table.getNumberOfColumns();
        Rectangle2D frame = table.getAnchor();
        if (frame == null || heights.length != nRows) {
            return;
        }
        double[] left = new double[nCols + 1];
        left[0] = frame.getX();
        for (int c = 0; c < nCols; c++) {
            left[c + 1] = left[c] + table.getColumnWidth(c);
        }
        double[] top = new double[nRows + 1];
        top[0] = frame.getY();
        for (int r = 0; r < nRows; r++) {
            top[r + 1] = top[r] + heights[r];
        }
        for (int r = 0; r < nRows; r++) {
            for (int c = 0; c < nCols; c++) {
                XSLFTableCell cell = table.getCell(r, c);
                if (cell == null) {
                    continue;
                }
                int c2 = Math.min(nCols, c + Math.max(1, cell.getGridSpan()));
                int r2 = Math.min(nRows, r + Math.max(1, cell.getRowSpan()));
                cell.setAnchor(new Rectangle2D.Double(left[c], top[r], left[c2] - left[c], top[r2] - top[r]));
            }
        }
    }

    private static double tableBottom(XSLFTable table) {
        double bottom = Double.NEGATIVE_INFINITY;
        for (XSLFTableRow row : table.getRows()) {
            for (XSLFTableCell c : row.getCells()) {
                Rectangle2D a = c == null ? null : c.getAnchor();
                if (a != null) {
                    bottom = Math.max(bottom, a.getMaxY());
                }
            }
        }
        return bottom;
    }

    /**
     * Java2D surestime la hauteur du texte : les lignes du tableau grandissent plus que dans
     * PowerPoint, et le bas du tableau (ex. derniere ligne) sort de la slide. Le cadre du
     * tableau stocke dans le fichier est la hauteur reelle chez PowerPoint : si la hauteur
     * calculee la depasse, l'interligne en pourcentage de toutes les cellules est reduit
     * d'un meme facteur uniforme (dichotomie, plancher 65% absolu), police intacte.
     */
    static void calibrateTableToDeclaredHeight(XSLFTable table, List<XSLFTableCell> cells,
            Graphics2D graphics, Rectangle2D frame, double declaredHeight) {
        if (frame == null || declaredHeight <= 0) {
            return;
        }
        double top = frame.getY();
        // Jamais sous la somme des hauteurs de ligne enregistrees : aucun interligne ne peut les reduire.
        double minRows = 0;
        for (XSLFTableRow row : table.getRows()) {
            minRows += row.getHeight();
        }
        // Marge de 3% (le dessin reel deborde un peu de la hauteur mesuree), sauf si les hauteurs
        // enregistrees font foi (phase D) : les lignes seront alors imposees, la marge est inutile.
        if (Math.abs(minRows - declaredHeight) > declaredHeight * 0.015) {
            declaredHeight *= 0.97;
        }
        declaredHeight = Math.max(declaredHeight, minRows);
        double current = tableBottom(table) - top;
        if (Double.isInfinite(current) || current <= declaredHeight + 0.5) {
            return;
        }
        Map<XSLFTextParagraph, Double> base = new java.util.HashMap<>();
        for (XSLFTableCell cell : cells) {
            for (XSLFTextParagraph para : cell.getTextParagraphs()) {
                Double ls = para.getLineSpacing();
                if (ls == null || ls > 0) {
                    base.put(para, (ls == null || ls <= 0) ? 100.0 : ls);
                }
            }
        }
        if (base.isEmpty()) {
            return;
        }
        double lo = 0.40;
        double hi = 1.0;
        double best = 0.40;
        for (int i = 0; i < 12; i++) {
            double mid = (lo + hi) / 2.0;
            applyFactor(base, mid);
            updateAnchors(table);
            double h = tableBottom(table) - top;
            if (h > declaredHeight) {
                hi = mid;
            } else {
                lo = mid;
                best = mid;
                if (declaredHeight - h < 0.5) {
                    break;
                }
            }
        }
        applyFactor(base, best);
        updateAnchors(table);
        if (LOG.isDebugEnabled()) {
            LOG.debug("Tableau {} : interligne recale (facteur uniforme {}%) - hauteur {}pt -> {}pt (declaree {}pt)",
                    table.getShapeName(), Math.round(best * 100), Math.round(current),
                    Math.round(tableBottom(table) - top), Math.round(declaredHeight));
        }
    }

    private static void applyFactor(Map<XSLFTextParagraph, Double> base, double factor) {
        for (Map.Entry<XSLFTextParagraph, Double> e : base.entrySet()) {
            double v = e.getValue() * factor;
            if (v < 65.0) {
                v = Math.min(65.0, e.getValue());
            }
            e.getKey().setLineSpacing(v);
        }
    }

    /**
     * Reduit l'interligne en pourcentage des paragraphes d'une cellule dont le texte reel depasse
     * son ancre, par pas de 2 %, sans toucher a la police ni aux retours a la ligne (plancher
     * 65 %, comme la phase C). Prefere au retrecissement de police : quelques points de hauteur
     * manquants s'absorbent dans l'interligne, alors qu'une police plus petite change les retours
     * a la ligne et vide la cellule.
     *
     * @return {@code true} si la cellule deborde ENCORE apres cette reduction (il faut alors
     *         {@link #shrinkToAnchor}).
     */
    static boolean tightenSpacingToAnchor(XSLFTableCell cell, Graphics2D graphics) {
        Rectangle2D anchor = cell.getAnchor();
        if (anchor == null || anchor.getHeight() <= 0) {
            return false;
        }
        double textHeight = OverflowAwareTextFitter.measureTextHeightSafely(cell, graphics);
        if (Double.isNaN(textHeight) || textHeight <= anchor.getHeight() + 0.3) {
            return false;
        }
        Map<XSLFTextParagraph, Double> base = new java.util.HashMap<>();
        for (XSLFTextParagraph para : cell.getTextParagraphs()) {
            Double ls = para.getLineSpacing();
            if (ls == null || ls > 0) {
                base.put(para, (ls == null || ls <= 0) ? 100.0 : ls);
            }
        }
        if (base.isEmpty()) {
            return true;
        }
        for (double factor = 0.98; factor >= 0.65 && textHeight > anchor.getHeight() + 0.3; factor -= 0.02) {
            applyFactor(base, factor);
            textHeight = OverflowAwareTextFitter.measureTextHeightSafely(cell, graphics);
            if (Double.isNaN(textHeight)) {
                return false;
            }
        }
        return textHeight > anchor.getHeight() + 0.3;
    }

    /**
     * Retrecit par paliers la police d'une cellule dont le texte reel depasse STRICTEMENT son ancre
     * (tolerance 0,3 pt), jusqu'a ce qu'il y tienne exactement - contrairement a
     * {@link #shrinkIfStillOverflowing}, sans marge de securite : une cellule qui remplit sa ligne au
     * plus juste n'est pas touchee.
     */
    static boolean shrinkToAnchor(XSLFTableCell cell, Graphics2D graphics) {
        Rectangle2D anchor = cell.getAnchor();
        if (anchor == null || anchor.getHeight() <= 0) {
            return false;
        }
        double textHeight = OverflowAwareTextFitter.measureTextHeightSafely(cell, graphics);
        if (Double.isNaN(textHeight) || textHeight <= anchor.getHeight() + 0.3) {
            return false;
        }
        Map<XSLFTextRun, Double> baseline = OverflowAwareTextFitter.captureBaselineFontSizes(cell);
        if (baseline.isEmpty()) {
            return false;
        }
        double factor = 1.0;
        int iter = 0;
        boolean didShrink = false;
        while (textHeight > anchor.getHeight() + 0.3 && factor > OverflowAwareTextFitter.MIN_SCALE
                && iter < OverflowAwareTextFitter.MAX_ITER) {
            factor -= OverflowAwareTextFitter.STEP;
            for (Map.Entry<XSLFTextRun, Double> e : baseline.entrySet()) {
                e.getKey().setFontSize(Math.max(1.0, e.getValue() * factor));
            }
            textHeight = OverflowAwareTextFitter.measureTextHeightSafely(cell, graphics);
            if (Double.isNaN(textHeight)) {
                break;
            }
            iter++;
            didShrink = true;
        }
        return didShrink;
    }

    /**
     * {@code true} si la police de {@code cell} a ete retrecie pour tenir dans sa propre
     * ancre (deja recalculee par {@link XSLFTable#updateCellAnchor()} en phase A).
     * Meme technique que le retrecissement "systematique" (NORMAL/SHAPE) de {@link
     * OverflowAwareTextFitter#fitOverflowingText} - sans etape de detection de collision,
     * voir Javadoc de la classe pour la justification. Visibilite package (pas {@code
     * private}) : teste directement, sur une ancre de cellule fixee a la main, plutot que
     * via la geometrie dynamique complete d'un tableau (voir {@code
     * TableCellLineSpacingFixerTest}, meme convention que {@code
     * OverflowAwareTextFitter#correctPercentLineSpacingForFidelity}).
     */
    static boolean shrinkIfStillOverflowing(XSLFTableCell cell, Graphics2D graphics) {
        Rectangle2D anchor = cell.getAnchor();
        if (anchor == null || anchor.getHeight() <= 0) {
            return false;
        }

        double textHeight = OverflowAwareTextFitter.measureTextHeightSafely(cell, graphics);
        if (Double.isNaN(textHeight)) {
            return false; // mesure impossible (bug JDK de justification)
        }
        double targetHeight = anchor.getHeight() * OverflowAwareTextFitter.SAFETY_MARGIN;
        if (textHeight <= targetHeight) {
            return false;
        }

        Map<XSLFTextRun, Double> baseline = OverflowAwareTextFitter.captureBaselineFontSizes(cell);
        if (baseline.isEmpty()) {
            return false; // tailles heritees du theme/layout, non modifiables ici
        }

        double factor = 1.0;
        int iter = 0;
        boolean didShrink = false;
        while (textHeight > targetHeight && factor > OverflowAwareTextFitter.MIN_SCALE
                && iter < OverflowAwareTextFitter.MAX_ITER) {
            factor -= OverflowAwareTextFitter.STEP;
            for (Map.Entry<XSLFTextRun, Double> e : baseline.entrySet()) {
                e.getKey().setFontSize(Math.max(1.0, e.getValue() * factor));
            }
            textHeight = OverflowAwareTextFitter.measureTextHeightSafely(cell, graphics);
            if (Double.isNaN(textHeight)) {
                break;
            }
            iter++;
            didShrink = true;
        }

        if (didShrink && LOG.isDebugEnabled()) {
            LOG.debug("Cellule de tableau retrecie a {}% (hauteur texte residuelle {}pt -> ligne {}pt) "
                            + "apres correction d'interligne",
                    Math.round(factor * 100), textHeight, anchor.getHeight());
        }
        return didShrink;
    }

    /**
     * Cellules du tableau portant au moins un caractere de texte visible, chacune une
     * seule fois (une cellule fusionnee peut apparaitre a plusieurs positions {@code
     * (row,col)} de la grille - voir {@link XSLFTableRow#getCells()} - dedoublonnee par
     * identite d'objet pour ne jamais lui appliquer deux fois la correction d'interligne,
     * qui n'est pas idempotente).
     */
    static List<XSLFTableCell> collectCellsWithVisibleText(XSLFTable table) {
        Set<XSLFTableCell> seen = Collections.newSetFromMap(new IdentityHashMap<>());
        List<XSLFTableCell> result = new ArrayList<>();
        for (XSLFTableRow row : table.getRows()) {
            for (XSLFTableCell cell : row.getCells()) {
                if (cell == null || !seen.add(cell)) {
                    continue;
                }
                String text = cell.getText();
                if (text != null && !text.trim().isEmpty()) {
                    result.add(cell);
                }
            }
        }
        return result;
    }

    /** Parcourt les formes du slide, y compris a l'interieur des groupes, et ne garde que les tableaux. */
    static List<XSLFTable> collectTables(List<XSLFShape> shapes) {
        List<XSLFTable> result = new ArrayList<>();
        for (XSLFShape shape : shapes) {
            if (shape instanceof XSLFGroupShape) {
                result.addAll(collectTables(((XSLFGroupShape) shape).getShapes()));
            } else if (shape instanceof XSLFTable) {
                result.add((XSLFTable) shape);
            }
        }
        return result;
    }
}
