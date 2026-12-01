package io.github.atlan77c.pptx2picture.tools;

import io.github.atlan77c.pptx2picture.OutputFormat;
import io.github.atlan77c.pptx2picture.PptxSlideRenderer;
import io.github.atlan77c.pptx2picture.RenderOptions;

import java.awt.Color;
import java.io.File;
import java.io.FileDescriptor;
import java.io.FileOutputStream;
import java.io.PrintStream;
import java.nio.charset.StandardCharsets;
import java.util.ArrayList;
import java.util.HashSet;
import java.util.LinkedHashSet;
import java.util.List;
import java.util.Locale;
import java.util.Set;

/**
 * Point d'entree en ligne de commande de la librairie, destine a etre appele
 * depuis un autre langage (Python, scripts, etc.) via le « fat jar » produit
 * par le profil Maven {@code dist}.
 *
 * <p>Contrat de sortie, stable pour les appelants :
 * <ul>
 *   <li>{@code stdout} : une ligne par fichier produit (chemin absolu), ou
 *       le nombre de slides avec {@code --count}. Encodage UTF-8.</li>
 *   <li>{@code stderr} : messages d'erreur et journaux. Encodage UTF-8.</li>
 *   <li>code retour : {@code 0} succes, {@code 1} au moins une slide en echec
 *       (les autres sont quand meme produites), {@code 2} erreur d'usage.</li>
 * </ul>
 */
public final class PptxToImageCli {

    static final int EXIT_OK = 0;
    static final int EXIT_RENDER_FAILED = 1;
    static final int EXIT_USAGE = 2;

    private PptxToImageCli() {
    }

    public static void main(String[] args) {
        System.setProperty("java.awt.headless", "true");
        PrintStream out = new PrintStream(new FileOutputStream(FileDescriptor.out), true, StandardCharsets.UTF_8);
        PrintStream err = new PrintStream(new FileOutputStream(FileDescriptor.err), true, StandardCharsets.UTF_8);
        int code = run(args, out, err);
        out.flush();
        err.flush();
        System.exit(code);
    }

    /** Signale une erreur d'usage (arguments invalides) : le message est affiche avec l'aide. */
    private static final class UsageException extends Exception {
        private static final long serialVersionUID = 1L;

        UsageException(String message) {
            super(message);
        }
    }

    static int run(String[] args, PrintStream out, PrintStream err) {
        try {
            return doRun(args, out, err);
        } catch (UsageException | IllegalArgumentException e) {
            err.println("Erreur: " + e.getMessage());
            err.println();
            usage(err);
            return EXIT_USAGE;
        }
    }

    private static int doRun(String[] args, PrintStream out, PrintStream err) throws UsageException {
        if (args.length == 0) {
            usage(err);
            return EXIT_USAGE;
        }

        String input = null;
        String slidesSpec = null;
        String outPath = null;
        boolean count = false;
        OutputFormat format = null;
        float scale = 2.0f;
        Color background = Color.WHITE;
        float jpegQuality = 0.92f;
        boolean fixTextOverflow = true;
        boolean broadenAutofit = false;

        for (int i = 0; i < args.length; i++) {
            String a = args[i];
            switch (a) {
                case "-h":
                case "--help":
                    usage(out);
                    return EXIT_OK;
                case "--count":
                    count = true;
                    break;
                case "--slides":
                    slidesSpec = value(args, ++i, a);
                    break;
                case "--out":
                    outPath = value(args, ++i, a);
                    break;
                case "--format":
                    format = parseFormat(value(args, ++i, a));
                    break;
                case "--scale":
                    scale = Float.parseFloat(value(args, ++i, a));
                    break;
                case "--background":
                    background = parseColor(value(args, ++i, a));
                    break;
                case "--jpeg-quality":
                    jpegQuality = Float.parseFloat(value(args, ++i, a));
                    break;
                case "--no-fix-text-overflow":
                    fixTextOverflow = false;
                    break;
                case "--broaden-autofit-exemption":
                    broadenAutofit = true;
                    break;
                case "--debug":
                    io.github.atlan77c.pptx2picture.internal.DebugLog.setEnabled(true);
                    break;
                default:
                    if (a.startsWith("--")) {
                        throw new UsageException("Option inconnue: " + a);
                    }
                    if (input != null) {
                        throw new UsageException("Un seul fichier .pptx est accepte (recu: '" + input + "' et '" + a + "')");
                    }
                    input = a;
            }
        }

        if (input == null) {
            throw new UsageException("Fichier .pptx manquant");
        }
        File pptx = new File(input);
        if (!pptx.isFile()) {
            throw new UsageException("Fichier introuvable: " + pptx.getAbsolutePath());
        }

        int slideCount;
        try {
            slideCount = PptxSlideRenderer.getSlideCount(pptx);
        } catch (Exception e) {
            err.println("Erreur: " + describe(e));
            return EXIT_RENDER_FAILED;
        }

        if (count) {
            out.println(slideCount);
            return EXIT_OK;
        }

        if (slidesSpec == null) {
            throw new UsageException("--slides est requis (ex. --slides 3, --slides 1,4-6 ou --slides all)");
        }
        if (outPath == null) {
            throw new UsageException("--out est requis (fichier pour une seule slide, sinon dossier)");
        }
        List<Integer> slides = parseSlides(slidesSpec, slideCount);

        File outFile = new File(outPath);
        boolean singleFile = slides.size() == 1 && !outFile.isDirectory() && extensionOf(outPath) != null;
        if (format == null) {
            format = singleFile ? formatFromExtension(extensionOf(outPath)) : OutputFormat.PNG;
        }

        RenderOptions options = RenderOptions.builder()
                .scale(scale)
                .background(background)
                .format(format)
                .jpegQuality(jpegQuality)
                .fixTextOverflow(fixTextOverflow)
                .broadenAutofitExemption(broadenAutofit)
                .build();

        String ext = extensionFor(format);
        String stem = stemOf(pptx.getName());
        if (singleFile) {
            File parent = outFile.getAbsoluteFile().getParentFile();
            if (parent != null) {
                parent.mkdirs();
            }
        } else if (!outFile.isDirectory() && !outFile.mkdirs()) {
            throw new UsageException("Impossible de creer le dossier de sortie: " + outFile.getAbsolutePath());
        }

        // Le fichier est ouvert et analyse UNE SEULE FOIS pour toutes les slides demandees (voir
        // PptxSlideRenderer#renderSlidesToFiles), au lieu d'une ouverture complete par slide.
        int[] failures = {0};
        Set<Integer> reported = new HashSet<>();
        try {
            PptxSlideRenderer.renderSlidesToFiles(pptx, slides,
                    slide -> singleFile
                            ? outFile.getAbsoluteFile()
                            : new File(outFile, String.format(Locale.ROOT, "%s_slide_%03d.%s", stem, slide, ext)).getAbsoluteFile(),
                    options,
                    new PptxSlideRenderer.SlideRenderListener() {
                        @Override
                        public void onSuccess(int slideIndex, File target) {
                            reported.add(slideIndex);
                            out.println(target.getPath());
                        }

                        @Override
                        public void onFailure(int slideIndex, Exception error) {
                            reported.add(slideIndex);
                            failures[0]++;
                            err.println("Echec slide " + slideIndex + ": " + describe(error));
                        }
                    });
        } catch (Exception e) {
            // Fichier illisible a l'ouverture : meme contrat qu'avant (une ligne d'echec par slide
            // demandee et pas encore signalee).
            for (int slide : slides) {
                if (!reported.contains(slide)) {
                    failures[0]++;
                    err.println("Echec slide " + slide + ": " + describe(e));
                }
            }
        }
        return failures[0] == 0 ? EXIT_OK : EXIT_RENDER_FAILED;
    }

    private static String value(String[] args, int index, String option) throws UsageException {
        if (index >= args.length) {
            throw new UsageException("Valeur manquante pour " + option);
        }
        return args[index];
    }

    private static String describe(Exception e) {
        String msg = e.getMessage();
        Throwable cause = e.getCause();
        if (cause != null && cause.getMessage() != null) {
            return (msg == null ? e.getClass().getSimpleName() : msg) + " (cause: " + cause.getMessage() + ")";
        }
        return msg == null ? e.getClass().getSimpleName() : msg;
    }

    private static OutputFormat parseFormat(String s) throws UsageException {
        switch (s.toLowerCase(Locale.ROOT)) {
            case "png":
                return OutputFormat.PNG;
            case "jpg":
            case "jpeg":
                return OutputFormat.JPEG;
            case "svg":
                return OutputFormat.SVG;
            default:
                throw new UsageException("Format inconnu: '" + s + "' (attendu: png, jpeg, svg)");
        }
    }

    private static OutputFormat formatFromExtension(String ext) throws UsageException {
        return parseFormat(ext);
    }

    private static String extensionFor(OutputFormat format) {
        switch (format) {
            case JPEG:
                return "jpg";
            case SVG:
                return "svg";
            case PNG:
            default:
                return "png";
        }
    }

    private static Color parseColor(String s) throws UsageException {
        String hex = s.startsWith("#") ? s.substring(1) : s;
        if (!hex.matches("[0-9a-fA-F]{6}")) {
            throw new UsageException("Couleur invalide: '" + s + "' (attendu: RRGGBB, ex. FFFFFF)");
        }
        return new Color(Integer.parseInt(hex, 16));
    }

    /** Extension (sans le point) d'un chemin, ou {@code null} s'il n'en a pas. */
    private static String extensionOf(String path) {
        String name = new File(path).getName();
        int dot = name.lastIndexOf('.');
        return (dot > 0 && dot < name.length() - 1) ? name.substring(dot + 1) : null;
    }

    private static String stemOf(String fileName) {
        int dot = fileName.lastIndexOf('.');
        return dot > 0 ? fileName.substring(0, dot) : fileName;
    }

    /** Analyse « all », « 3 », « 1,4 » ou « 2-5,9 » (base 1) ; ordre conserve, doublons supprimes. */
    static List<Integer> parseSlides(String spec, int slideCount) throws UsageException {
        Set<Integer> result = new LinkedHashSet<>();
        if (spec.trim().equalsIgnoreCase("all")) {
            for (int i = 1; i <= slideCount; i++) {
                result.add(i);
            }
            return new ArrayList<>(result);
        }
        for (String part : spec.split(",")) {
            String p = part.trim();
            if (p.isEmpty()) {
                continue;
            }
            int from;
            int to;
            try {
                int dash = p.indexOf('-');
                if (dash > 0) {
                    from = Integer.parseInt(p.substring(0, dash).trim());
                    to = Integer.parseInt(p.substring(dash + 1).trim());
                } else {
                    from = Integer.parseInt(p);
                    to = from;
                }
            } catch (NumberFormatException e) {
                throw new UsageException("Liste de slides invalide: '" + spec + "'");
            }
            if (from < 1 || to < from || to > slideCount) {
                throw new UsageException("Slides hors bornes: '" + p + "' (le fichier contient " + slideCount + " slide(s), numerotees a partir de 1)");
            }
            for (int i = from; i <= to; i++) {
                result.add(i);
            }
        }
        if (result.isEmpty()) {
            throw new UsageException("Aucune slide demandee");
        }
        return new ArrayList<>(result);
    }

    private static void usage(PrintStream s) {
        s.println("Usage:");
        s.println("  pptx2picture <fichier.pptx> --count");
        s.println("  pptx2picture <fichier.pptx> --slides <liste|all> --out <fichier|dossier> [options]");
        s.println();
        s.println("Arguments:");
        s.println("  --slides <liste|all>   Slides a produire, base 1 : 3, 1,4-6 ou all");
        s.println("  --out <chemin>         Une seule slide + extension : fichier de sortie.");
        s.println("                         Sinon : dossier (cree si besoin), fichiers <nom>_slide_NNN.<ext>");
        s.println("  --count                Affiche le nombre de slides et quitte");
        s.println();
        s.println("Options:");
        s.println("  --format png|jpeg|svg  Defaut : deduit de l'extension de --out, sinon png");
        s.println("  --scale <x>            Echelle (defaut 2.0)");
        s.println("  --background <RRGGBB>  Couleur de fond (defaut FFFFFF)");
        s.println("  --jpeg-quality <0..1>  Qualite JPEG (defaut 0.92)");
        s.println("  --no-fix-text-overflow Desactive le correctif de debordement de texte");
        s.println("  --broaden-autofit-exemption  Option experimentale (voir RenderOptions)");
        s.println("  --debug                      Journal de diagnostic sur stderr (ou -Dpptx2picture.debug=true / PPTX2PICTURE_DEBUG=1)");
        s.println("  -h, --help             Affiche cette aide");
        s.println();
        s.println("Sortie : un chemin de fichier produit par ligne sur stdout.");
        s.println("Codes retour : 0 succes, 1 echec d'au moins une slide, 2 erreur d'usage.");
    }
}
