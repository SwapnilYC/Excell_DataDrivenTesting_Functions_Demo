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
		String testCaseName = "purchase";
		XSSFSheet sheet = accessExcellSheet(excellSheetDir, sheetName);
		if(sheet != null) {
			int colNum = getRowsAndCellsFromSheet(sheet, testCaseHeaderName, testCaseName);
			getDataForDeziredTestCase(colNum, sheet, testCaseName);
		}
	}

// Get Sheet from ExcellSheet --------------------------------------------------------------------------------------------------------------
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

// First go to first row(generally its header) & find the cell which contains 'TestCase'. Save that column----------------------------------
	public static int getRowsAndCellsFromSheet(XSSFSheet deziredSheet, String testCaseHeaderName, String testCaseName)
			throws IOException {
		if (deziredSheet == null)
			return -1;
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
				System.out.println("'" + testCaseHeaderName + "' present in column: " + colNumber);
				break;
			}
			k++;
		}
		return colNumber;
	}

// Now traverse that column & find the cell having dezired test case name & extract the data
	public static void getDataForDeziredTestCase(int colNumber, XSSFSheet deziredSheet, String testCaseName) {
		Iterator<Row> rows = deziredSheet.rowIterator();
		while(rows.hasNext()) {
			Row r = rows.next();
			Cell c = r.getCell(colNumber);
			if(c.getStringCellValue().equalsIgnoreCase(testCaseName)) {
				Iterator<Cell> cell = r.cellIterator();
				while(cell.hasNext()) {
					Cell cellValue = cell.next();
					System.out.println(cellValue.getStringCellValue().trim());
				}
			}
		}
	}
	
}

/*
 * In Apache POI (Java) Rows start from → 0 Columns start from → 0
 */
