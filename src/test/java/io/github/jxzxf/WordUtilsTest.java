package io.github.jxzxf;

import com.deepoove.poi.data.PictureType;
import com.deepoove.poi.data.Pictures;
import com.deepoove.poi.data.Tables;
import org.junit.BeforeClass;
import org.junit.Test;

import java.io.ByteArrayInputStream;
import java.io.File;
import java.io.IOException;
import java.util.Arrays;
import java.util.Collections;
import java.util.HashMap;
import java.util.List;
import java.util.Map;

import static org.junit.Assert.assertEquals;
import static org.junit.Assert.assertFalse;
import static org.junit.Assert.assertTrue;

public class WordUtilsTest {

    /** 1x1 像素 PNG 图片的最小字节内容，用于图片渲染测试 */
    private static final byte[] PNG_1PX = {
            (byte) 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D,
            0x49, 0x48, 0x44, 0x52, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01,
            0x08, 0x06, 0x00, 0x00, 0x00, 0x1F, 0x15, (byte) 0xC4, (byte) 0x89, 0x00,
            0x00, 0x00, 0x0D, 0x49, 0x44, 0x41, 0x54, 0x78, (byte) 0x9C, 0x62, 0x00,
            0x01, 0x00, 0x00, 0x05, 0x00, 0x01, 0x0D, 0x0A, 0x2D, (byte) 0xB4, 0x00,
            0x00, 0x00, 0x00, 0x49, 0x45, 0x4E, 0x44, (byte) 0xAE, 0x42, 0x60, (byte) 0x82
    };

    static File dir;

    @BeforeClass
    public static void setUp() {
        dir = new File("target/test-output");
        dir.mkdirs();
    }

    @Test
    public void testRenderTemplate() throws IOException {
        File template = new File(dir, "template.docx");
        File output = new File(dir, "rendered.docx");
        WordUtils.createDocument(Arrays.asList(
                "合同编号：{{code}}",
                "甲方：{{party}}，金额：{{amount}} 元",
                "{{#table}}",
                "{{@logo}}"
        ), template.getPath());

        Map<String, Object> data = new HashMap<>();
        data.put("code", "HT-2026-001");
        data.put("party", "张三");
        data.put("amount", "12,345.67");
        data.put("table", Tables.of(new String[][]{
                {"项目", "金额"},
                {"软件开发", "10,000.00"},
                {"技术支持", "2,345.67"}
        }).create());
        data.put("logo", Pictures.ofStream(new ByteArrayInputStream(PNG_1PX), PictureType.PNG)
                .size(32, 32).create());

        WordUtils.renderTemplate(template.getPath(), data, output.getPath());

        String text = WordUtils.readAllText(output.getPath());
        assertTrue(text.contains("HT-2026-001"));
        assertTrue(text.contains("张三"));
        assertTrue(text.contains("软件开发"));
        assertFalse(text.contains("{{code}}"));

        List<List<List<String>>> tables = WordUtils.readTables(output.getPath());
        assertEquals(1, tables.size());
        assertEquals(3, tables.get(0).size());
        assertEquals("软件开发", tables.get(0).get(1).get(0));
    }

    @Test
    public void testReplaceText() throws IOException {
        File source = new File(dir, "replace-src.docx");
        File output = new File(dir, "replace-out.docx");
        WordUtils.createDocument(Arrays.asList("Hello World", "订单号：A-100"), source.getPath());

        Map<String, String> replacements = new HashMap<>();
        replacements.put("World", "poi-tl");
        replacements.put("A-100", "B-200");
        WordUtils.replaceText(source.getPath(), replacements, output.getPath());

        String text = WordUtils.readAllText(output.getPath());
        assertTrue(text.contains("Hello poi-tl"));
        assertTrue(text.contains("订单号：B-200"));
        assertFalse(text.contains("World"));
    }

    @Test
    public void testMergeDocuments() throws IOException {
        File part1 = new File(dir, "part1.docx");
        File part2 = new File(dir, "part2.docx");
        File merged = new File(dir, "merged.docx");
        WordUtils.createDocument(Collections.singletonList("第一部分内容"), part1.getPath());
        WordUtils.createDocument(Collections.singletonList("第二部分内容"), part2.getPath());

        WordUtils.mergeDocuments(Arrays.asList(part1.getPath(), part2.getPath()), merged.getPath());

        String text = WordUtils.readAllText(merged.getPath());
        assertTrue(text.contains("第一部分内容"));
        assertTrue(text.contains("第二部分内容"));
    }

    @Test
    public void testReadParagraphs() throws IOException {
        File docx = new File(dir, "read.docx");
        List<String> paragraphs = Arrays.asList("第一段", "第二段", "第三段");
        WordUtils.createDocument(paragraphs, docx.getPath());
        assertEquals(paragraphs, WordUtils.readParagraphs(docx.getPath()));
    }
}
