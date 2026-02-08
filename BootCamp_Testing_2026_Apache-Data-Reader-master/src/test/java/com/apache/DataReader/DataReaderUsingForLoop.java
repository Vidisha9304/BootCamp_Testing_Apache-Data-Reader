//read data from excel sheet using Apache POI print multiple set of data
package com.apache.DataReader;

import java.io.File;
import java.io.FileInputStream;

import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class DataReaderUsingForLoop {

	public static void main(String[] args) throws Exception {
		
		File src = new File("./ApacheDataReader/DDTUsingApache.xlsx");
		FileInputStream fis = new FileInputStream(src);
		XSSFWorkbook wb = new XSSFWorkbook(fis);
		XSSFSheet sheet1 =  wb.getSheetAt(0);
		
		int rowcount = sheet1.getLastRowNum();
		System.out.println("Total Rows in ExcelSheet..." + rowcount);
		
		int colCount = sheet1.getRow(0).getLastCellNum();
		System.out.println("Total Rows in ExcelSheet..." + colCount);
		
	
		
		for(int i = 0; i <= rowcount; i++) {
			for(int j = 0; j < colCount; j++) {
				String value = sheet1.getRow(i).getCell(j).getStringCellValue();
                System.out.println(value + "   ");
			}
		}
		
		wb.close();
		}
}
