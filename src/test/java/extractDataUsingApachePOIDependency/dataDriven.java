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
		String testCaseHeaderName = "TestCase"; // Sheet1_DataField_2
		getRowsAndCellsFromSheet(excellSheetDir, sheetName, testCaseHeaderName);
	}

	public static XSSFSheet accessExcellSheet(String excellFilePath, String sheetName) throws IOException {
		FileInputStream fisObj = new FileInputStream(excellFilePath);
		XSSFWorkbook workBook = new XSSFWorkbook(fisObj); // this accepts FileInputStream object as an argument
		int totalSheets = workBook.getNumberOfSheets();
		for (int i = 0; i < totalSheets; i++) { // In Apache POI (Java) Rows start from → 0
			if (workBook.getSheetAt(i).getSheetName().equalsIgnoreCase(sheetName)) {
				XSSFSheet sheet = workBook.getSheetAt(i);
				return sheet;
			}
		}
		System.out.println("The '" + sheetName + "' is not found.");
		return null;
	}

	public static void getRowsAndCellsFromSheet(String excellFilePath, String sheetName, String testCaseHeaderName)
			throws IOException {
		XSSFSheet deziredSheet = accessExcellSheet(excellFilePath, sheetName);
		if (deziredSheet == null)
			return;
// First go to first row(generally its header) & find the cell which contains 'TestCase'. Save that column
		Iterator<Row> rows = deziredSheet.iterator();
		Row headerRow = rows.next();
		Iterator<Cell> cells = headerRow.cellIterator();
		int k = 0;
		int colNumber = 0; // in Apache POI Columns start from → 0
		while (cells.hasNext()) {
			Cell cellValue = cells.next();
			if (cellValue.getStringCellValue().equalsIgnoreCase(testCaseHeaderName)) {
				// reached the dezired column
				colNumber = k;
				System.out.println("'"+testCaseHeaderName+"' present in column: " + colNumber);
				break;
			}
			k++;
		}
// Once column is identified then scan entire column to identify purchase testcase row
	}

}

/*
 * In Apache POI (Java) Rows start from → 0 Columns start from → 0
 */
