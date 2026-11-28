package io.github.atlan77c.pptx2picture.internal;

import static org.junit.jupiter.api.Assertions.assertEquals;

import java.lang.reflect.Field;
import org.junit.jupiter.api.Test;

/** Garde-fou : le repli police du correcteur de chevauchement ne descend jamais sous 80 %. */
class NeighborFontFloorTest {

    @Test
    void fontFloorIsEightyPercent() throws Exception {
        Field f = NeighborShapeOverlapFixer.class.getDeclaredField("FONT_MIN_SCALE");
        f.setAccessible(true);
        assertEquals(0.80, f.getDouble(null), 1e-9);
    }
}
