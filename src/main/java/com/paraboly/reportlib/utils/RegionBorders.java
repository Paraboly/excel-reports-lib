package com.paraboly.reportlib.utils;

import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.ss.util.CellUtil;
import org.apache.poi.ss.util.RegionUtil;

import java.util.HashMap;
import java.util.Map;
import java.util.WeakHashMap;

/**
 * Drop-in replacement for {@link RegionUtil#setBorderBottom} and its siblings
 * that gives the same workbook, cell for cell and style for style.
 *
 * <p>For every cell, {@code RegionUtil} asks {@link CellUtil} for "the cell's
 * style plus this border". CellUtil reads the format properties of every
 * style in the workbook until one matches, and creates a style when none
 * does. With thousands of bordered merged cells this scan dominated report
 * generation (ÖMK list report: 18 of 20 thread dump samples).
 *
 * <p>This class remembers which style each such question was answered with,
 * keyed by the wanted format properties. A remembered answer is used only
 * while that style still has exactly the wanted properties; otherwise, and
 * for every first question, CellUtil answers as before. CellUtil picks the
 * first matching style and styles are only ever appended, so the remembered
 * style is the one CellUtil would pick again: the output is unchanged.
 */
public final class RegionBorders {

    private static final Map<Workbook, Map<Map<String, Object>, Integer>> CACHES = new WeakHashMap<>();

    private RegionBorders() {
    }

    public static void setBorderLeft(BorderStyle border, CellRangeAddress region, Sheet sheet) {
        // Same cells in the same order as RegionUtil.setBorderLeft (POI 5.0.0).
        for (int row = region.getFirstRow(); row <= region.getLastRow(); row++) {
            apply(sheet, row, region.getFirstColumn(), CellUtil.BORDER_LEFT, border);
        }
    }

    public static void setBorderRight(BorderStyle border, CellRangeAddress region, Sheet sheet) {
        for (int row = region.getFirstRow(); row <= region.getLastRow(); row++) {
            apply(sheet, row, region.getLastColumn(), CellUtil.BORDER_RIGHT, border);
        }
    }

    public static void setBorderTop(BorderStyle border, CellRangeAddress region, Sheet sheet) {
        for (int column = region.getFirstColumn(); column <= region.getLastColumn(); column++) {
            apply(sheet, region.getFirstRow(), column, CellUtil.BORDER_TOP, border);
        }
    }

    public static void setBorderBottom(BorderStyle border, CellRangeAddress region, Sheet sheet) {
        for (int column = region.getFirstColumn(); column <= region.getLastColumn(); column++) {
            apply(sheet, region.getLastRow(), column, CellUtil.BORDER_BOTTOM, border);
        }
    }

    private static void apply(Sheet sheet, int rowIndex, int columnIndex, String property, BorderStyle border) {
        Cell cell = CellUtil.getCell(CellUtil.getRow(rowIndex, sheet), columnIndex);
        Workbook workbook = sheet.getWorkbook();
        Map<Map<String, Object>, Integer> cache = cacheOf(workbook);
        Map<String, Object> wanted = formatProperties(cell.getCellStyle());
        wanted.put(property, border);
        Integer known = cache.get(wanted);
        if (known != null && known < workbook.getNumCellStyles()) {
            CellStyle style = workbook.getCellStyleAt(known);
            if (formatProperties(style).equals(wanted)) {
                cell.setCellStyle(style);
                return;
            }
        }
        CellUtil.setCellStyleProperty(cell, property, border);
        cache.put(wanted, cell.getCellStyle().getIndex() & 0xFFFF);
    }

    private static synchronized Map<Map<String, Object>, Integer> cacheOf(Workbook workbook) {
        return CACHES.computeIfAbsent(workbook, key -> new HashMap<>());
    }

    /** The properties CellUtil compares styles by (POI 5.0.0 {@code getFormatProperties}). */
    private static Map<String, Object> formatProperties(CellStyle style) {
        Map<String, Object> properties = new HashMap<>();
        properties.put(CellUtil.ALIGNMENT, style.getAlignment());
        properties.put(CellUtil.VERTICAL_ALIGNMENT, style.getVerticalAlignment());
        properties.put(CellUtil.BORDER_BOTTOM, style.getBorderBottom());
        properties.put(CellUtil.BORDER_LEFT, style.getBorderLeft());
        properties.put(CellUtil.BORDER_RIGHT, style.getBorderRight());
        properties.put(CellUtil.BORDER_TOP, style.getBorderTop());
        properties.put(CellUtil.BOTTOM_BORDER_COLOR, style.getBottomBorderColor());
        properties.put(CellUtil.DATA_FORMAT, style.getDataFormat());
        properties.put(CellUtil.FILL_PATTERN, style.getFillPattern());
        properties.put(CellUtil.FILL_FOREGROUND_COLOR, style.getFillForegroundColor());
        properties.put(CellUtil.FILL_BACKGROUND_COLOR, style.getFillBackgroundColor());
        properties.put(CellUtil.FONT, style.getFontIndexAsInt());
        properties.put(CellUtil.HIDDEN, style.getHidden());
        properties.put(CellUtil.INDENTION, style.getIndention());
        properties.put(CellUtil.LEFT_BORDER_COLOR, style.getLeftBorderColor());
        properties.put(CellUtil.LOCKED, style.getLocked());
        properties.put(CellUtil.RIGHT_BORDER_COLOR, style.getRightBorderColor());
        properties.put(CellUtil.ROTATION, style.getRotation());
        properties.put(CellUtil.TOP_BORDER_COLOR, style.getTopBorderColor());
        properties.put(CellUtil.WRAP_TEXT, style.getWrapText());
        return properties;
    }
}
