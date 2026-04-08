package extractDataUsingApachePOIDependency;

import java.io.FileInputStream;
import java.io.IOException;

import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class dataDriven {

	public static void main(String[] args) throws IOException {
		// Now create a util method that access the excell file with dezired sheet
		String rootDir = System.getProperty("user.dir");
		String excellSheetDir = rootDir + "/ExcellData/DemoData.xlsx";
		String sheetName = "Sheet1"; 
		accessExcellSheet( excellSheetDir,  sheetName);
	}
	
	public static void accessExcellSheet(String excellFilePath, String sheetName) throws IOException {
		FileInputStream fisObj = new FileInputStream(excellFilePath);
		XSSFWorkbook workBook = new XSSFWorkbook(fisObj);   // this accepts FileInputStream object as an argument
		int totalSheets = workBook.getNumberOfSheets();
		for(int i = 1; i<= totalSheets; i++) {
			if(workBook.getSheetAt(i).getSheetName().equalsIgnoreCase(sheetName)) {
				XSSFSheet sheet =workBook.getSheetAt(i);
			}
		}
	}

}
