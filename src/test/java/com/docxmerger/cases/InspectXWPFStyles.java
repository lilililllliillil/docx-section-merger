package com.docxmerger.cases;

import org.apache.poi.xwpf.usermodel.XWPFStyles;
import org.junit.jupiter.api.Test;

import java.lang.reflect.Method;

public class InspectXWPFStyles {

    @Test
    void printMethods() {
        System.out.println("=== XWPFStyles methods ===");
        for (Method m : XWPFStyles.class.getMethods()) {
            if (m.getName().startsWith("get") || m.getName().startsWith("set") || m.getName().startsWith("used")) {
                System.out.println(m.getName() + " -> " + m.getReturnType().getSimpleName());
            }
        }
    }
}
