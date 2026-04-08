package extractDataUsingApachePOIDependency;

import java.io.IOException;
import java.util.ArrayList;

public class testSample {
	
	public static void main(String[] args) throws IOException {
		String rootDir = System.getProperty("user.dir");
		String excellSheetDir = rootDir + "/ExcellData/DemoData.xlsx";
		String testCaseHeaderName = "TestCase";
		String testCaseName = "Purchase";
		String sheetName = "Sheet1";
		dataDriven testDataObj = new dataDriven();
		ArrayList<String> arr = testDataObj.getDataOfTestcase(testCaseHeaderName, testCaseName, sheetName, excellSheetDir);
		for(String testData : arr) {
			System.out.println(testData);
		}
	}

}
