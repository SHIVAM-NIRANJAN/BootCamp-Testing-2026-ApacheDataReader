//using apache POI ead 
//data from excel sheet 
//print multiple set of data 

package com.coforge.apacheDataReader;

import java.io.File;
import java.io.FileInputStream;

import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class Apachedatareader_Demo {
	public static void main(String[] args) throws Exception {

		File src = new File("./ApacheDataReader/Book1.xlsx");
		FileInputStream fis = new FileInputStream(src);
		XSSFWorkbook wb = new XSSFWorkbook(fis);
		XSSFSheet sheet1 = wb.getSheetAt(0);
		
		int rowCount = sheet1.getLastRowNum();
		int colCount = sheet1.getLeftCol();
		
		System.out.println("Total Rows in ExcelSheet.... "+rowCount);
		
		for(int i=0; i <= rowCount; i++) {
			String data = sheet1.getRow(i).getCell(i).getStringCellValue();
			System.out.println("Data from Row "+ i +" is " + data);
			for(int j=0; j <= colCount; j++) {
				String data1 = sheet1.getRow(i).getCell(i).getStringCellValue();
				System.out.println("Data from Col "+ i +" is " + data1);
			}
		
		}


		
		wb.close();
	}


}
