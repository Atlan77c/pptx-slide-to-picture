package io.github.atlan77c.pptx2picture;

import org.apache.poi.openxml4j.util.ZipSecureFile;
import org.apache.poi.xslf.usermodel.XMLSlideShow;
import org.junit.jupiter.api.Test;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.File;
import java.nio.file.Files;
import java.util.zip.ZipEntry;
import java.util.zip.ZipInputStream;
import java.util.zip.ZipOutputStream;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertTrue;

/** Un pptx legitime embarquant une image tres compressible (ex. .emf) ne doit pas etre pris pour une zip bomb. */
class ZipInflateRatioTest {

    @Test
    void highlyCompressibleMediaDoesNotTriggerZipBombGuard() throws Exception {
        byte[] base;
        try (XMLSlideShow ppt = new XMLSlideShow(); ByteArrayOutputStream out = new ByteArrayOutputStream()) {
            ppt.createSlide();
            ppt.write(out);
            base = out.toByteArray();
        }
        ByteArrayOutputStream withMedia = new ByteArrayOutputStream();
        try (ZipInputStream in = new ZipInputStream(new ByteArrayInputStream(base));
             ZipOutputStream zout = new ZipOutputStream(withMedia)) {
            ZipEntry e;
            while ((e = in.getNextEntry()) != null) {
                zout.putNextEntry(new ZipEntry(e.getName()));
                if ("[Content_Types].xml".equals(e.getName())) {
                    String ct = new String(in.readAllBytes(), java.nio.charset.StandardCharsets.UTF_8);
                    ct = ct.replace("</Types>", "<Default Extension=\"emf\" ContentType=\"image/x-emf\"/></Types>");
                    zout.write(ct.getBytes(java.nio.charset.StandardCharsets.UTF_8));
                } else {
                    in.transferTo(zout);
                }
                zout.closeEntry();
            }
            zout.putNextEntry(new ZipEntry("ppt/media/vector_like.emf"));
            zout.write(new byte[100_000]); // 100 Ko de zeros : ~100 octets compresses, ratio ~0,001
            zout.closeEntry();
        }
        File f = File.createTempFile("zipratio", ".pptx");
        try {
            Files.write(f.toPath(), withMedia.toByteArray());
            assertEquals(1, PptxSlideRenderer.getSlideCount(f));
            assertTrue(ZipSecureFile.getMinInflateRatio() <= 0.001 + 1e-9);
        } finally {
            f.delete();
        }
    }
}
