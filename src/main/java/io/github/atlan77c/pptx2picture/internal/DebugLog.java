package io.github.atlan77c.pptx2picture.internal;

/**
 * Journal de diagnostic active A LA DEMANDE (desactive par defaut, aucun cout hors activation).
 *
 * <p>Activation, par ordre de priorite :
 * <ul>
 *   <li>programmatique : {@link #setEnabled(boolean)} (case a cocher de {@code SlideExporterUI},
 *       option {@code --debug} de {@code PptxToImageCli}) ;</li>
 *   <li>propriete systeme {@code -Dpptx2picture.debug=true} ;</li>
 *   <li>variable d'environnement {@code PPTX2PICTURE_DEBUG=1} (pratique avec {@code mvn compile
 *       exec:exec}, dont la JVM lancee herite de l'environnement).</li>
 * </ul>
 * Les lignes sont ecrites sur la sortie d'erreur standard, prefixees {@code [pptx2picture-debug]}.
 */
public final class DebugLog {

    private static volatile Boolean override;

    private DebugLog() {
    }

    /** Force l'etat (prioritaire sur la propriete et la variable d'environnement). */
    public static void setEnabled(boolean enabled) {
        override = enabled;
    }

    public static boolean isEnabled() {
        Boolean o = override;
        if (o != null) {
            return o;
        }
        String prop = System.getProperty("pptx2picture.debug");
        if (prop != null) {
            return isTruthy(prop);
        }
        return isTruthy(System.getenv("PPTX2PICTURE_DEBUG"));
    }

    private static boolean isTruthy(String v) {
        if (v == null) {
            return false;
        }
        String s = v.trim().toLowerCase(java.util.Locale.ROOT);
        return s.equals("1") || s.equals("true") || s.equals("yes") || s.equals("on");
    }

    public static void log(String format, Object... args) {
        if (isEnabled()) {
            System.err.println("[pptx2picture-debug] " + String.format(java.util.Locale.ROOT, format, args));
        }
    }
}
