package com.poiexcelRead;

import java.io.FileInputStream;
import java.io.IOException;

import org.apache.logging.log4j.LogManager;
import org.apache.logging.log4j.Logger;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class sampleExcel {
public static final Logger logger = LogManager.getLogger(sampleExcel.class);
	public static void main(String[] args) throws IOException {
		String excelPath = System.getProperty("user.dir") + "\\sampleExcelfolder\\sampleData.xlsx";
		FileInputStream file = new FileInputStream(excelPath);
		Workbook workbook = new XSSFWorkbook(file);
		Sheet sheet = workbook.getSheet("sheet1");
		
		
		for (Row row : sheet) {
			for (Cell cell : row) {
				switch (cell.getCellType()) {
				case STRING:
					System.out.print(cell.getStringCellValue() + "\t");
					break;
				case NUMERIC:
					System.out.print(cell.getNumericCellValue() + "\t");
					break;
				case BOOLEAN:
					System.out.print(cell.getBooleanCellValue() + "\t");
					break;
				default:
					System.out.print("Unknown Type\t");
					break;
				}
			}
			System.out.println();
		}
		
		logger.info("Value from 2nd row and 1st column: " + sheet.getRow(2).getCell(0));
		workbook.close();
	}

}
