package com.paraboly.reportlib.utils;

import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.ss.util.RegionUtil;
import org.apache.poi.xssf.usermodel.XSSFCellStyle;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.Test;

import java.util.ArrayList;
import java.util.List;

import static org.junit.Assert.assertEquals;

/**
 * RegionBorders must give the same workbook as RegionUtil: the same styles in
 * the same order and the same style on every cell.
 */
public class RegionBordersTest {

    private interface Borders {
        void bottom(BorderStyle border, CellRangeAddress region, XSSFSheet sheet);
        void top(BorderStyle border, CellRangeAddress region, XSSFSheet sheet);
        void left(BorderStyle border, CellRangeAddress region, XSSFSheet sheet);
        void right(BorderStyle border, CellRangeAddress region, XSSFSheet sheet);
    }

    private static final Borders POI = new Borders() {
        public void bottom(BorderStyle b, CellRangeAddress r, XSSFSheet s) { RegionUtil.setBorderBottom(b, r, s); }
        public void top(BorderStyle b, CellRangeAddress r, XSSFSheet s) { RegionUtil.setBorderTop(b, r, s); }
        public void left(BorderStyle b, CellRangeAddress r, XSSFSheet s) { RegionUtil.setBorderLeft(b, r, s); }
        public void right(BorderStyle b, CellRangeAddress r, XSSFSheet s) { RegionUtil.setBorderRight(b, r, s); }
    };

    private static final Borders CACHED = new Borders() {
        public void bottom(BorderStyle b, CellRangeAddress r, XSSFSheet s) { RegionBorders.setBorderBottom(b, r, s); }
        public void top(BorderStyle b, CellRangeAddress r, XSSFSheet s) { RegionBorders.setBorderTop(b, r, s); }
        public void left(BorderStyle b, CellRangeAddress r, XSSFSheet s) { RegionBorders.setBorderLeft(b, r, s); }
        public void right(BorderStyle b, CellRangeAddress r, XSSFSheet s) { RegionBorders.setBorderRight(b, r, s); }
    };

    /** A report-like sheet: header and data styles, merged rows, thin and medium frames. */
    private static XSSFWorkbook build(Borders borders) {
        XSSFWorkbook workbook = new XSSFWorkbook();
        XSSFCellStyle header = workbook.createCellStyle();
        header.setAlignment(HorizontalAlignment.CENTER);
        header.setFillForegroundColor(IndexedColors.GREY_25_PERCENT.getIndex());
        header.setFillPattern(FillPatternType.SOLID_FOREGROUND);
        XSSFCellStyle data = workbook.createCellStyle();
        data.setWrapText(true);
        for (int sheetNo = 0; sheetNo < 2; sheetNo++) {
            XSSFSheet sheet = workbook.createSheet("S" + sheetNo);
            for (int column = 0; column < 12; column += 3) {
                Row headerRow = sheet.getRow(0) == null ? sheet.createRow(0) : sheet.getRow(0);
                Cell headerCell = headerRow.createCell(column);
                headerCell.setCellStyle(header);
                CellRangeAddress headerRegion = new CellRangeAddress(0, 1, column, column + 2);
                sheet.addMergedRegionUnsafe(headerRegion);
                frame(borders, BorderStyle.THIN, headerRegion, sheet);
                for (int row = 2; row < 60; row++) {
                    Row dataRow = sheet.getRow(row) == null ? sheet.createRow(row) : sheet.getRow(row);
                    Cell cell = dataRow.createCell(column);
                    if (row % 7 != 0) cell.setCellStyle(data);
                    CellRangeAddress region = new CellRangeAddress(row, row, column, column + 2);
                    sheet.addMergedRegionUnsafe(region);
                    frame(borders, BorderStyle.THIN, region, sheet);
                }
                if (column == 6) {
                    // A style changed after cells were framed with it.
                    data.setIndention((short) 1);
                }
            }
            CellRangeAddress total = new CellRangeAddress(60, 60, 0, 1);
            sheet.addMergedRegionUnsafe(total);
            frame(borders, BorderStyle.MEDIUM, total, sheet);
        }
        return workbook;
    }

    private static void frame(Borders borders, BorderStyle border, CellRangeAddress region, XSSFSheet sheet) {
        // The order GenericReports uses.
        borders.bottom(border, region, sheet);
        borders.top(border, region, sheet);
        borders.left(border, region, sheet);
        borders.right(border, region, sheet);
    }

    private static List<String> snapshot(XSSFWorkbook workbook) {
        List<String> lines = new ArrayList<>();
        for (int i = 0; i < workbook.getNumCellStyles(); i++) {
            lines.add("style " + i + " " + workbook.getCellStyleAt(i).getCoreXf().xmlText());
        }
        for (int s = 0; s < workbook.getNumberOfSheets(); s++) {
            XSSFSheet sheet = workbook.getSheetAt(s);
            for (Row row : sheet) {
                for (Cell cell : row) {
                    lines.add(sheet.getSheetName() + "!" + cell.getAddress() + " " + cell.getCellStyle().getIndex());
                }
            }
        }
        return lines;
    }

    @Test
    public void givesTheSameStylesAndCellsAsRegionUtil() {
        List<String> expected = snapshot(build(POI));
        List<String> actual = snapshot(build(CACHED));
        assertEquals(expected.size(), actual.size());
        for (int i = 0; i < expected.size(); i++) {
            assertEquals(expected.get(i), actual.get(i));
        }
    }
}
