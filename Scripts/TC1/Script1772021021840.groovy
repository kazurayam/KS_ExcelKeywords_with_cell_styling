import java.nio.file.Path
import java.nio.file.Paths
import java.nio.file.Files
import java.nio.file.StandardCopyOption

import org.apache.poi.ss.usermodel.Cell
import org.apache.poi.ss.usermodel.Sheet
import org.apache.poi.ss.usermodel.Workbook

import com.kms.katalon.core.configuration.RunConfiguration
import com.kms.katalon.keyword.excel.ExcelKeywords

String inputFilePath = '.\\data.xlsx'
String outputFilePath = '.\\output.xlsx'

// copy the input file into the output file
Path projectDir = Paths.get(RunConfiguration.getProjectDir())
Path inp = projectDir.resolve(inputFilePath)
Path out = projectDir.resolve(outputFilePath)
Files.copy(inp, out, StandardCopyOption.REPLACE_EXISTING)

// describe the data
Map<String, String> COLUMNS = [
	'A': 'Date time',
	'B': 'Currency',
	'C': 'Per',
	'D': 'Ask',
	'E': 'Bid'
	]
List<Integer> ROWS = [5,6]

// create a Workbook from the copied Excel file
Workbook wb = ExcelKeywords.getWorkbook(outputFilePath)

// get a sheet of name 'Sheet1' out of the Workbook
Sheet sheet = ExcelKeywords.getExcelSheet(wb, 'Sheet1')

// print the data cells
ROWS.forEach({rIndex ->
	COLUMNS.keySet().forEach({cIndex ->
		def address = cIndex + rIndex
		println "address=" + address
		Cell cell = ExcelKeywords.getCellByAddress(sheet, address)
		println cell	
	})
})

// save the Workbook into the output Excel.file
ExcelKeywords.saveWorkbook(outputFilePath, wb)
