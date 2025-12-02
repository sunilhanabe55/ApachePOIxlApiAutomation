package com.apache.poi.automation;

import java.io.FileInputStream;
import java.io.FileNotFoundException;
import java.io.FileOutputStream;

import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class WritingDataApachePoi {

	public static void main(String[] args) throws Exception {
		// TODO Auto-generated method stub
		FileInputStream fileOutputStream = new FileInputStream(
				"C:\\Users\\supritha sunil\\eclipse-workspace\\ApachePOIxlApiAutomation\\Xsl\\text3.xls");

		XSSFWorkbook workbook = new XSSFWorkbook(fileOutputStream);

		XSSFSheet sheet = workbook.getSheetAt(0);
//		   String cell= sheet.getRow(0).getCell(1).getStringCellValue();
//		   System.out.println(cell);
//		   

		int rowcount = sheet.getPhysicalNumberOfRows();

		for (int i = 0; i < rowcount; i++) {
			XSSFRow xssfRow = sheet.getRow(i);

			int cellcount = xssfRow.getPhysicalNumberOfCells();

			for (int j = 0; j < cellcount; j++) {
				XSSFCell xssfCell = xssfRow.getCell(j);
				String cellvalue = getCellvalue(xssfCell);
				System.out.println("||" + cellvalue);
			}

			System.out.println();
		}

		workbook.close();
		fileOutputStream.close();

	}

	private static String getCellvalue(XSSFCell xssfCell) {
		switch (xssfCell.getCellType()) {
		case NUMERIC:
			return String.valueOf(xssfCell.getNumericCellValue());
		case BOOLEAN:
			return String.valueOf(xssfCell.getNumericCellValue());
		case STRING:
			return xssfCell.getStringCellValue();
		default:
			return xssfCell.getStringCellValue();
		}

	}

}
