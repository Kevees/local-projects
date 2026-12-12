package com.dots.excel;

import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;

import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class WriteExcel {

	@SuppressWarnings("resource")
	public static void main(String[] args) throws IOException {
		String filepath = System.getProperty("user.dir").replace("\\", "/");
		filepath += "/data/employees-data.xlsx";
		File file = new File(filepath);

		XSSFWorkbook workbook = new XSSFWorkbook();
		XSSFSheet sheet = workbook.createSheet("SampleData");
		Object[][] data = { { "Name", "Location", "Experience" }, 
							{ "Arun", "Hyderabad", 16 },
							{ "Varun", "Bangalore", 8 }, 
							{ "Tharun", "Delhi", 4 } };
		
		int rows = data.length;
		int columns = data[0].length;
		for (int r = 0; r < rows; r++) {
			XSSFRow row = sheet.createRow(r);
			for (int c = 0; c < columns; c++) {
				XSSFCell cell = row.createCell(c);
				Object cellData = data[r][c];
				if (cellData instanceof String) {
					cell.setCellValue((String) cellData);
				} else if (cellData instanceof Integer) {
					cell.setCellValue((Integer) cellData);
				} else if (cellData instanceof Boolean) {
					cell.setCellValue((Boolean) cellData);
				}

			}

		}

		FileOutputStream stream = new FileOutputStream(file);
		// Only one way using Streams to write to file.
		workbook.write(stream);

		workbook.close();
		System.out.println("Task completed.");

	}

}
