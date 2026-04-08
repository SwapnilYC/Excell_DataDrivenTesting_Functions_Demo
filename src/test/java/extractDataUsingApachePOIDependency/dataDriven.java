package extractDataUsingApachePOIDependency;

import java.io.FileInputStream;
import java.io.IOException;
import java.util.Iterator;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class dataDriven {

	public static void main(String[] args) throws IOException {
		// Now create a util method that access the excell file with dezired sheet
		String rootDir = System.getProperty("user.dir");
		String excellSheetDir = rootDir + "/ExcellData/DemoData.xlsx";
		String sheetName = "Sheet1";
		accessExcellSheet(excellSheetDir, sheetName);
	}

	public static XSSFSheet accessExcellSheet(String excellFilePath, String sheetName) throws IOException {
		FileInputStream fisObj = new FileInputStream(excellFilePath);
		XSSFWorkbook workBook = new XSSFWorkbook(fisObj); // this accepts FileInputStream object as an argument
		int totalSheets = workBook.getNumberOfSheets();
		for (int i = 1; i <= totalSheets; i++) {
			if (workBook.getSheetAt(i).getSheetName().equalsIgnoreCase(sheetName)) {
				XSSFSheet sheet = workBook.getSheetAt(i);
				return sheet;
			}
		}
		System.out.println("The '" + sheetName + "' is not found.");
		return null;
	}

	public static void getRowsAndCellsFromSheet(XSSFSheet sheet, String excellFilePath, String sheetName,
			String testCaseHeaderName) throws IOException {
		XSSFSheet deziredSheet = accessExcellSheet(excellFilePath, sheetName);
// First go to first row(generally its header) & find the cell which contains 'TestCase'
		Iterator<Row> rows = deziredSheet.iterator(); // sheet is collection of rows & this iterator helps to traverse rows one by one
		Row headerRow = rows.next(); // will move to first row
		Iterator<Cell> cells = headerRow.cellIterator(); // Rows are collection of cells
		while (cells.hasNext()) { // traverse the cells in headerRow to find "TestCase" text
			Cell cellValue = cells.next();
			if (cellValue.getStringCellValue().equalsIgnoreCase(testCaseHeaderName)) {
				// reached the dezired column

				break;
			}
		}

	}

}
