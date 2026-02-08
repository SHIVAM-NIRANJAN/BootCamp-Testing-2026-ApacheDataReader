package com.coforge.apacheDataReader;

import java.io.File;
import java.io.FileInputStream;

import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class ApacheDataReader {
	public static void amain(String[] args) throws Exception {
		
		File src = new File("./Apprache_Data_Reader/ApacheDataReader/Book1.xlsx");
		FileInputStream fis = new FileInputStream(src);
		XSSFWorkbook wb = new XSSFWorkbook(fis);
		XSSFSheet sheet1 = wb.getSheetAt(0);
		
		int rowcount = sheet1.getLastRowNum();
		System.out.println("Total Rows in ExcelSheet.." + rowcount);
		
		for(int i=0;i<=rowcount;i++) {
			String data0 = sheet1.getRow(i).getCell(0).getStringCellValue();
			System.out.println("Data From Row === " + i +" is" + data0);
			}
		wb.close();
		
		
	}

}
