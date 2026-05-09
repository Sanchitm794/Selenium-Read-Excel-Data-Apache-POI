package Base;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import java.io.FileInputStream;
import java.io.IOException;

/**
 * @author sanchit mahajan
 *This code is to read excel data using for loop & apache poi api
 */


public class ReadExcelData {
    public static void main(String[] args) throws IOException {
        String excelFilePath = ".\\TestData\\TestData123.xlsx"; //Test Data File Path
        FileInputStream fis = new FileInputStream(excelFilePath);
        XSSFWorkbook workbook = new XSSFWorkbook(fis);
        XSSFSheet sheet = workbook.getSheet("Sheet1");

        //Using for loop read sheet data
        int rows = sheet.getLastRowNum();
        System.out.println(rows);
        int cols = sheet.getRow(1).getLastCellNum();
//        System.out.println("rows= "+ rows +"  cols= "+ cols);
        for (int r =0; r<=rows; r++)
        {
            XSSFRow row = sheet.getRow(r);
//            System.out.println(r);
            for(int c=0;c<cols;c++){
                XSSFCell cell = row.getCell(c);
//                System.out.println(c);
                switch (cell.getCellType())
                {
                    case STRING: System.out.print(cell.getStringCellValue()); break;
                    case NUMERIC: System.out.print(cell.getNumericCellValue()); break;
                    case BOOLEAN: System.out.print(cell.getBooleanCellValue()); break;
                }
                System.out.print(" | ");
            }
            System.out.println(" ");
        }

    }
}
