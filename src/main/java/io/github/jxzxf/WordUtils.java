package io.github.jxzxf;

import com.deepoove.poi.XWPFTemplate;
import com.deepoove.poi.config.Configure;
import com.deepoove.poi.util.PoitlIOUtils;
import com.deepoove.poi.xwpf.NiceXWPFDocument;
import org.apache.poi.xwpf.usermodel.IBodyElement;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.apache.poi.xwpf.usermodel.XWPFRun;
import org.apache.poi.xwpf.usermodel.XWPFTable;
import org.apache.poi.xwpf.usermodel.XWPFTableCell;
import org.apache.poi.xwpf.usermodel.XWPFTableRow;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTR;

import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.util.ArrayList;
import java.util.List;
import java.util.Map;

/**
 * Word 操作通用工具类，基于 poi-tl（模板引擎）与 Apache POI（底层读写）。
 *
 * <p>模板标签语法由前缀决定数据类型：文本 {@code {{name}}}、图片 {@code {{@logo}}}、
 * 表格 {@code {{#table}}}、列表 {@code {{*list}}}、嵌套文档 {@code {{+sub}}}，
 * 详见官方文档：<a href="http://deepoove.com/poi-tl/">http://deepoove.com/poi-tl/</a>
 *
 * @author jxzxf
 */
public final class WordUtils {

    private WordUtils() {
    }

    // ==================== 模板渲染 ====================

    /**
     * 渲染 Word 模板并输出到文件。
     *
     * @param templatePath 模板文件路径（.docx，内含 {{标签}}）
     * @param data         渲染数据，key 为标签名，value 支持 poi-tl 的各种数据类型
     * @param outputPath   输出文件路径
     */
    public static void renderTemplate(String templatePath, Map<String, Object> data, String outputPath)
            throws IOException {
        try (OutputStream out = new FileOutputStream(outputPath)) {
            XWPFTemplate.compile(templatePath).render(data).writeAndClose(out);
        }
    }

    /**
     * 流形式的模板渲染，适合 Web 场景（模板与输出均不落盘）。
     */
    public static void renderTemplate(InputStream templateIn, Map<String, Object> data, OutputStream out)
            throws IOException {
        XWPFTemplate.compile(templateIn).render(data).writeAndClose(out);
    }

    /**
     * 使用自定义配置渲染模板，如自定义标签前后缀、绑定渲染插件等。
     */
    public static void renderTemplate(String templatePath, Configure config, Map<String, Object> data, String outputPath)
            throws IOException {
        try (OutputStream out = new FileOutputStream(outputPath)) {
            XWPFTemplate.compile(templatePath, config).render(data).writeAndClose(out);
        }
    }

    // ==================== 读取 ====================

    /**
     * 读取文档所有段落文本（不含表格内文本）。
     */
    public static List<String> readParagraphs(String docxPath) throws IOException {
        try (InputStream in = new FileInputStream(docxPath); XWPFDocument doc = new XWPFDocument(in)) {
            List<String> paragraphs = new ArrayList<>();
            for (XWPFParagraph paragraph : doc.getParagraphs()) {
                paragraphs.add(paragraph.getText());
            }
            return paragraphs;
        }
    }

    /**
     * 读取文档所有表格文本，结构为 [表格][行][单元格]。
     */
    public static List<List<List<String>>> readTables(String docxPath) throws IOException {
        try (InputStream in = new FileInputStream(docxPath); XWPFDocument doc = new XWPFDocument(in)) {
            List<List<List<String>>> tables = new ArrayList<>();
            // 遍历 bodyElements 而非 doc.getTables()，以兼容 poi-tl 渲染出的表格
            for (IBodyElement element : doc.getBodyElements()) {
                if (element instanceof XWPFTable) {
                    tables.add(readTable((XWPFTable) element));
                }
            }
            return tables;
        }
    }

    /**
     * 按文档顺序读取全部文本：段落各占一行，表格单元格以制表符分隔。
     */
    public static String readAllText(String docxPath) throws IOException {
        try (InputStream in = new FileInputStream(docxPath); XWPFDocument doc = new XWPFDocument(in)) {
            StringBuilder text = new StringBuilder();
            for (IBodyElement element : doc.getBodyElements()) {
                if (element instanceof XWPFParagraph) {
                    text.append(((XWPFParagraph) element).getText()).append(System.lineSeparator());
                } else if (element instanceof XWPFTable) {
                    for (List<String> row : readTable((XWPFTable) element)) {
                        text.append(String.join("\t", row)).append(System.lineSeparator());
                    }
                }
            }
            return text.toString();
        }
    }

    private static List<List<String>> readTable(XWPFTable table) {
        List<List<String>> rows = new ArrayList<>();
        for (XWPFTableRow tableRow : table.getRows()) {
            List<String> cells = new ArrayList<>();
            for (XWPFTableCell cell : tableRow.getTableCells()) {
                cells.add(cell.getText());
            }
            rows.add(cells);
        }
        return rows;
    }

    // ==================== 写入 ====================

    /**
     * 创建仅包含段落的简单文档。
     */
    public static void createDocument(List<String> paragraphs, String outputPath) throws IOException {
        try (XWPFDocument doc = new XWPFDocument(); OutputStream out = new FileOutputStream(outputPath)) {
            for (String paragraph : paragraphs) {
                doc.createParagraph().createRun().setText(paragraph);
            }
            doc.write(out);
        }
    }

    // ==================== 修改 ====================

    /**
     * 替换现有文档中的纯文本（正文与表格），适用于不含 {{标签}} 的普通替换。
     *
     * <p>注意：Word 可能把一句话拆分到多个文本片段(Run)中，此时会合并为第一个 Run 的样式；
     * 对样式要求高的场景建议改用 {@link #renderTemplate} 模板渲染。
     */
    public static void replaceText(String sourcePath, Map<String, String> replacements, String outputPath)
            throws IOException {
        try (InputStream in = new FileInputStream(sourcePath);
             XWPFDocument doc = new XWPFDocument(in);
             OutputStream out = new FileOutputStream(outputPath)) {
            for (XWPFParagraph paragraph : doc.getParagraphs()) {
                replaceInParagraph(paragraph, replacements);
            }
            for (XWPFTable table : doc.getTables()) {
                for (XWPFTableRow tableRow : table.getRows()) {
                    for (XWPFTableCell cell : tableRow.getTableCells()) {
                        for (XWPFParagraph paragraph : cell.getParagraphs()) {
                            replaceInParagraph(paragraph, replacements);
                        }
                    }
                }
            }
            doc.write(out);
        }
    }

    private static void replaceInParagraph(XWPFParagraph paragraph, Map<String, String> replacements) {
        String original = paragraph.getText();
        if (original == null || original.isEmpty()) {
            return;
        }
        String replaced = original;
        for (Map.Entry<String, String> entry : replacements.entrySet()) {
            replaced = replaced.replace(entry.getKey(), entry.getValue() == null ? "" : entry.getValue());
        }
        if (replaced.equals(original)) {
            return;
        }
        List<XWPFRun> runs = paragraph.getRuns();
        if (runs == null || runs.isEmpty()) {
            return;
        }
        // 文本可能被拆分在多个 Run 中：移除多余 Run，把替换结果写入第一个 Run（保留其样式）
        for (int i = runs.size() - 1; i > 0; i--) {
            paragraph.removeRun(i);
        }
        XWPFRun first = paragraph.getRuns().get(0);
        CTR ctr = first.getCTR();
        while (ctr.sizeOfTArray() > 1) {
            ctr.removeT(ctr.sizeOfTArray() - 1);
        }
        first.setText(replaced, 0);
    }

    // ==================== 合并 ====================

    /**
     * 合并多个 docx 文档（内容按传入顺序拼接），输出到指定文件。
     *
     * <p>注意：poi-tl 的 merge 内部会关闭并重建主文档实例，因此必须使用其返回值继续合并。
     */
    public static void mergeDocuments(List<String> docxPaths, String outputPath) throws IOException {
        if (docxPaths == null || docxPaths.size() < 2) {
            throw new IllegalArgumentException("至少需要两个待合并的 docx 路径");
        }
        NiceXWPFDocument merged = null;
        try (OutputStream out = new FileOutputStream(outputPath)) {
            try (InputStream in = new FileInputStream(docxPaths.get(0))) {
                merged = new NiceXWPFDocument(in);
            }
            for (int i = 1; i < docxPaths.size(); i++) {
                NiceXWPFDocument sub = null;
                try (InputStream subIn = new FileInputStream(docxPaths.get(i))) {
                    sub = new NiceXWPFDocument(subIn);
                    NiceXWPFDocument prev = merged;
                    NiceXWPFDocument result = null;
                    try {
                        result = prev.merge(sub);
                    } catch (Exception e) {
                        throw new IOException("合并文档失败: " + docxPaths.get(i), e);
                    } finally {
                        // merge 成功时返回新实例，旧的已被其内部关闭；失败时也需清理
                        if (result != prev) {
                            PoitlIOUtils.closeQuietly(prev);
                        }
                    }
                    merged = result;
                } finally {
                    PoitlIOUtils.closeQuietly(sub);
                }
            }
            merged.write(out);
        } finally {
            PoitlIOUtils.closeQuietly(merged);
        }
    }
}
