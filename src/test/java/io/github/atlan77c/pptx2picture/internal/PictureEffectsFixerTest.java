package io.github.atlan77c.pptx2picture.internal;

import org.apache.poi.sl.draw.Drawable;
import org.apache.poi.sl.usermodel.PictureData;
import org.apache.poi.xslf.usermodel.XMLSlideShow;
import org.apache.poi.xslf.usermodel.XSLFPictureData;
import org.apache.poi.xslf.usermodel.XSLFPictureShape;
import org.apache.poi.xslf.usermodel.XSLFSlide;
import org.apache.xmlbeans.XmlCursor;
import org.apache.xmlbeans.XmlException;
import org.apache.xmlbeans.XmlObject;
import org.junit.jupiter.api.AfterEach;
import org.junit.jupiter.api.BeforeEach;
import org.junit.jupiter.api.Test;
import org.openxmlformats.schemas.presentationml.x2006.main.CTPicture;

import javax.imageio.ImageIO;
import java.awt.Color;
import java.awt.Graphics2D;
import java.awt.RenderingHints;
import java.awt.geom.Rectangle2D;
import java.awt.image.BufferedImage;
import java.io.ByteArrayOutputStream;
import java.io.IOException;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertTrue;

class PictureEffectsFixerTest {

    private static final String NS = "xmlns:a='http://schemas.openxmlformats.org/drawingml/2006/main'";

    private XMLSlideShow ppt;
    private XSLFSlide slide;
    private XSLFPictureShape pic;

    @BeforeEach
    void setUp() throws IOException {
        ppt = new XMLSlideShow();
        slide = ppt.createSlide();
        BufferedImage red = new BufferedImage(40, 20, BufferedImage.TYPE_INT_RGB);
        Graphics2D g = red.createGraphics();
        g.setColor(new Color(255, 0, 0));
        g.fillRect(0, 0, 40, 20);
        g.dispose();
        ByteArrayOutputStream out = new ByteArrayOutputStream();
        ImageIO.write(red, "png", out);
        XSLFPictureData data = ppt.addPicture(out.toByteArray(), PictureData.PictureType.PNG);
        pic = slide.createPicture(data);
        pic.setAnchor(new Rectangle2D.Double(200, 150, 200, 100));
    }

    @AfterEach
    void tearDown() throws IOException {
        ppt.close();
    }

    /** Ajoute un fragment XML a {@code p:spPr} ou {@code a:blip} de l'image. */
    private void inject(String where, String xml) throws XmlException {
        CTPicture ct = (CTPicture) pic.getXmlObject();
        XmlObject target = "blip".equals(where) ? ct.getBlipFill().getBlip() : ct.getSpPr();
        XmlObject frag = XmlObject.Factory.parse(xml);
        XmlCursor src = frag.newCursor();
        src.toFirstChild();
        XmlCursor dst = target.newCursor();
        dst.toEndToken();
        src.copyXml(dst);
        src.dispose();
        dst.dispose();
    }

    private BufferedImage render(boolean withFixer) {
        BufferedImage img = new BufferedImage(720, 540, BufferedImage.TYPE_INT_ARGB);
        Graphics2D g = img.createGraphics();
        g.setColor(Color.WHITE);
        g.fillRect(0, 0, 720, 540);
        g.setRenderingHint(RenderingHints.KEY_ANTIALIASING, RenderingHints.VALUE_ANTIALIAS_ON);
        if (withFixer) {
            g.setRenderingHint(Drawable.DRAW_FACTORY, PictureEffectsFixer.createDrawFactory());
        }
        slide.draw(g);
        g.dispose();
        return img;
    }

    private static boolean isWhite(BufferedImage img, int x, int y) {
        return (img.getRGB(x, y) & 0xFFFFFF) == 0xFFFFFF;
    }

    @Test
    void picture_withoutEffects_isDrawnAsBefore() {
        BufferedImage a = render(false), b = render(true);
        for (int y = 140; y < 260; y += 7) {
            for (int x = 190; x < 410; x += 7) {
                assertEquals(a.getRGB(x, y), b.getRGB(x, y));
            }
        }
    }

    @Test
    void rotation3d_aroundTheVerticalAxis_narrowsTheImage() throws XmlException {
        // lat=0, lon=60 deg (60 * 60000), camera orthographique : largeur ~ 50 %
        inject("spPr", "<a:scene3d " + NS + "><a:camera prst='orthographicFront'>"
                + "<a:rot lat='0' lon='3600000' rev='0'/></a:camera><a:lightRig rig='threePt' dir='t'/></a:scene3d>");
        BufferedImage flat = render(false), rotated = render(true);
        int flatCols = 0, rotCols = 0;
        for (int x = 150; x < 450; x++) {
            if (!isWhite(flat, x, 200)) {
                flatCols++;
            }
            if (!isWhite(rotated, x, 200)) {
                rotCols++;
            }
        }
        assertEquals(200, flatCols, 2);
        assertEquals(100, rotCols, 6);
        assertTrue(isWhite(rotated, 210, 200), "le bord gauche d'origine est desormais vide");
    }

    @Test
    void outerShadow_isDrawnBelowAndRightOfTheImage() throws XmlException {
        inject("spPr", "<a:effectLst " + NS + "><a:outerShdw blurRad='0' dist='254000' dir='2700000' algn='tl' rotWithShape='0'>"
                + "<a:srgbClr val='000000'/></a:outerShdw></a:effectLst>"); // 20 pt vers le bas-droite (45 deg)
        BufferedImage img = render(true);
        // l'image occupe [200,400] x [150,250] ; l'ombre decalee de ~14 pt en x et en y
        assertTrue(!isWhite(img, 405, 255), "ombre sous le coin bas-droit");
        assertTrue(isWhite(img, 195, 255), "rien a gauche de l'ombre");
        assertEquals(0xFFFF0000, img.getRGB(300, 200), "l'image reste au premier plan");
    }

    @Test
    void softEdge_fadesTheBorderOfTheImage() throws XmlException {
        inject("spPr", "<a:effectLst " + NS + "><a:softEdge rad='254000'/></a:effectLst>"); // 20 pt
        BufferedImage img = render(true);
        assertEquals(0xFFFF0000, img.getRGB(300, 200), "centre intact");
        int edge = img.getRGB(202, 200);
        assertTrue(((edge >> 8) & 0xFF) > 150, "le bord est fondu vers le blanc de la page : " + Integer.toHexString(edge));
    }

    @Test
    void duotone_recolorsTheImage() throws XmlException {
        inject("blip", "<a:duotone " + NS + "><a:srgbClr val='0000FF'/><a:srgbClr val='00FF00'/></a:duotone>");
        BufferedImage img = render(true);
        int p = img.getRGB(300, 200);
        // rouge pur : luminance 0,299 -> entre le bleu et le vert, plutot bleu
        assertTrue((p & 0xFF) > 150 && ((p >> 8) & 0xFF) < 120 && ((p >> 16) & 0xFF) == 0,
                "duotone applique : " + Integer.toHexString(p));
    }

    @Test
    void hiddenEffectsOfAnExtensionAreIgnored() throws XmlException {
        inject("spPr", "<a:extLst " + NS + "><a:ext uri='{AF507438-7753-43E0-B8FC-AC1667EBCBE1}'><a:effectLst>"
                + "<a:outerShdw dist='254000' dir='2700000'><a:srgbClr val='000000'/></a:outerShdw></a:effectLst></a:ext></a:extLst>");
        assertTrue(isWhite(render(true), 405, 255), "effet cache de l'extension : pas d'ombre");
    }
}
