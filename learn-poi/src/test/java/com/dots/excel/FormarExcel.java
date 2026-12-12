package com.dots.excel;

import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;

import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFCellStyle;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class FormarExcel {

	@SuppressWarnings("resource")
	public static void main(String[] args) throws IOException {
		String filepath = System.getProperty("user.dir").replace("\\", "/");
		filepath += "/data/employees-formatted-data.xlsx";
		File file = new File(filepath);

		XSSFWorkbook workbook = new XSSFWorkbook();
		XSSFSheet sheet = workbook.createSheet("FormatData");

		String[][] data = { { "Name" }, { "Arun" }, { "Varun" }, { "Tharun" } };
		XSSFCellStyle styles = workbook.createCellStyle();
		styles.setFillForegroundColor(IndexedColors.YELLOW.getIndex());
		styles.setFillPattern(FillPatternType.SOLID_FOREGROUND);
		styles.setBorderLeft(BorderStyle.THICK);
		styles.setLeftBorderColor(IndexedColors.DARK_RED.getIndex());
		styles.setBorderLeft(BorderStyle.THICK);
		styles.setRightBorderColor(IndexedColors.DARK_RED.getIndex());
		styles.setBorderRight(BorderStyle.THICK);
		styles.setBorderTop(BorderStyle.THICK);
		styles.setTopBorderColor(IndexedColors.DARK_RED.getIndex());
		styles.setBorderBottom(BorderStyle.THICK);
		styles.setBottomBorderColor(IndexedColors.DARK_RED.getIndex());

		XSSFCellStyle style = workbook.createCellStyle();
		style.setBorderLeft(BorderStyle.THICK);
		style.setLeftBorderColor(IndexedColors.DARK_RED.getIndex());
		style.setBorderLeft(BorderStyle.THICK);
		style.setRightBorderColor(IndexedColors.DARK_RED.getIndex());
		style.setBorderRight(BorderStyle.THICK);
		style.setBorderTop(BorderStyle.THICK);
		style.setTopBorderColor(IndexedColors.DARK_RED.getIndex());
		style.setBorderBottom(BorderStyle.THICK);
		style.setBottomBorderColor(IndexedColors.DARK_RED.getIndex());

		int rows = data.length;
		int columns = data[0].length;
		for (int r = 0; r < rows; r++) {
			XSSFRow row = sheet.createRow(r);
			for (int c = 0; c < columns; c++) {
				XSSFCell cell = row.createCell(c);
				String cellValue = data[r][c];
				cell.setCellValue(cellValue);
				if (r == 0) {
					cell.setCellStyle(styles);
				} else {
					cell.setCellStyle(style);
				}
			}

		}

		FileOutputStream stream = new FileOutputStream(file);
		workbook.write(stream);

		workbook.close();
		System.out.println("Task completed.");

	}

}
