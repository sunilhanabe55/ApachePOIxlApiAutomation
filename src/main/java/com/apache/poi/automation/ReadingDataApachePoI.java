package com.apache.poi.automation;

import java.io.FileOutputStream;

import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class ReadingDataApachePoI {
	public static void main(String[] args) throws Exception {

		XSSFWorkbook workbook = new XSSFWorkbook();
		XSSFSheet sheet = workbook.createSheet();
		sheet.createRow(0);
		sheet.getRow(0).createCell(0).setCellValue("Sunil");
		sheet.getRow(0).createCell(1).setCellValue("Kumar");

		sheet.createRow(1);
		sheet.getRow(1).createCell(0).setCellValue("raj");
		sheet.getRow(1).createCell(1).setCellValue("kumar");

		FileOutputStream fileOutputStream = new FileOutputStream(
				"C:\\Users\\supritha sunil\\eclipse-workspace\\ApachePOIxlApiAutomation\\Xsl\\text3.xls");

		workbook.write(fileOutputStream);
		fileOutputStream.close();
		workbook.close();
	}
}
