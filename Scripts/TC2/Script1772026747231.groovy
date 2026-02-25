import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFFont;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

/**
 * https://qaautomation.expert/2021/05/19/how-to-set-style-in-excel-in-java-using-apache-poi/ 
 */
try {
	// create blank workbook
	XSSFWorkbook workbook = new XSSFWorkbook();
 
	// Create a blank sheet
	XSSFSheet sheet = workbook.createSheet("Write_TestData");
 
	ArrayList<Object[]> data = new ArrayList<Object[]>();
	data.add([ "Name", "Id", "Salary" ]);
	data.add([ "Jim Lawrence", "001A", 10000 ]);
	data.add([ "Jack", "1001B", 40000 ]);
	data.add([ "Tim", "2001C", 20000 ]);
	data.add([ "Gina", "1004S", 30000 ]);
 
	// Iterate over data and write to sheet
	int rownum = 0;
	for (Object[] employeeDetails : data) {
 
		// Create Row
		XSSFRow row = sheet.createRow(rownum++);
 
		int cellnum = 0;
		for (Object obj : employeeDetails) {
 
			// Create cell
			XSSFCell cell = row.createCell(cellnum++);
 
			// Set value to cell
			if (obj instanceof String)
				cell.setCellValue((String) obj);
			else if (obj instanceof Double)
				cell.setCellValue((Double) obj);
			else if (obj instanceof Integer)
				cell.setCellValue((Integer) obj);
 
			// Set Column width to the maximum for Column 0
			sheet.autoSizeColumn(0);
 
			if (rownum == 1) {
 
				CellStyle style = null;
 
				// Creating a font
				XSSFFont font = workbook.createFont();
 
				font.setFontHeightInPoints((short) 10);
				font.setFontName("Verdana");
				font.setColor(IndexedColors.BLACK.getIndex());
				font.setBold(true);
				font.setItalic(false);
 
				// Creating cell Style
				style = workbook.createCellStyle();
 
				// Setting Foreground Colour
				style.setFillForegroundColor(IndexedColors.BLUE_GREY.getIndex());
				style.setFillPattern(FillPatternType.SOLID_FOREGROUND);
 
				// Setting Alignment of font
				style.setAlignment(HorizontalAlignment.CENTER);
 
				// Setting font to style
				style.setFont(font);
 
				// Setting cell style
				cell.setCellStyle(style);
 
			}
		}
	}
 
	// Write the workbook in file system
	FileOutputStream out = new FileOutputStream(new File("Styled_EmployeeDetails.xlsx"));
	workbook.write(out);
 
	System.out.println("Style of Excel is updated successfully");
 
	out.close();
 
	// Close workbook
	workbook.close();
} catch (Exception e) {
	e.printStackTrace();
}
