package day16;

import java.io.IOException;

import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class ReadExcel {

	public static void main(String[] args) throws IOException {
		//Open the workbook
		XSSFWorkbook book = new XSSFWorkbook("C:\\Users\\tbt52086\\eclipse-workspace\\ExcelFileOperation\\src\\main\\java\\day16\\StudentDetails.xlsx");
		
		//Get to the Sheet
		XSSFSheet sheet = book.getSheet("details");
		
		//Get the number of rows
		int rowCount = sheet.getLastRowNum();
		
		//Get the number of column
		int columnCount = sheet.getRow(0).getLastCellNum();
		
		//Create a 2D array
		String[][] data = new String[rowCount][columnCount];
		for (int i=1; i<=rowCount; i++) {
			XSSFRow row = sheet.getRow(i);
			
			//Get into the column
			int j;
			for (j=0; j<columnCount; j++) {
			XSSFCell cell = row.getCell(j);
			
			//Read/Get the value
			//System.out.println(cell.getStringCellValue());
			//To store in array
			data[i-1][j] = cell.getStringCellValue();
			}
		//System.out.println();
		}
		for(String[] row : data) {
			for(String x : row) {
				System.out.println(x +"");
			}
		}
		book.close();
	}
}
