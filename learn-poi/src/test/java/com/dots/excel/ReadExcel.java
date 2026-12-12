package com.dots.excel;

import java.io.File;
import java.io.FileInputStream;
import java.io.IOException;

import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class ReadExcel {

	@SuppressWarnings("resource")
	public static void main(String[] args) throws IOException {
		String filepath = System.getProperty("user.dir").replace("\\", "/");
		// System.out.println(filepath);
		// filepath += "\\data\\employees.xlsx";
		filepath += "/data/employees.xlsx";
		File file = new File(filepath);
		FileInputStream stream = new FileInputStream(file);
		XSSFWorkbook workbook = new XSSFWorkbook(stream);
		XSSFSheet sheet = workbook.getSheet("sample");
		int rows = sheet.getLastRowNum();
		System.out.println("Rows: " + rows);
		
		short cols = sheet.getRow(1).getLastCellNum();
		System.out.println("Columns: " + cols);
		for (int r = 0; r <= rows; r++) {
			XSSFRow row = sheet.getRow(r);
			for (int c = 0; c < cols; c++) {
				XSSFCell cell = row.getCell(c);
				CellType cellType = cell.getCellType();
				switch (cellType) {
				case STRING:
					System.out.print(cell.getStringCellValue() + " ");
					break;
				case NUMERIC:
					System.out.print(cell.getNumericCellValue() + " ");
					break;
				case BOOLEAN:
					System.out.print(cell.getBooleanCellValue() + " ");
					break;
				default:
					break;

				}
				// Easy here.
				// System.out.print(" ");

			}
			System.out.println();
		}
		workbook.close();

	}

}
