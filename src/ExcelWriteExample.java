import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.FileOutputStream;
import java.io.IOException;

public class ExcelWriteExample {
    public static void main(String[] args) {
        Workbook workbook = new XSSFWorkbook();
        Sheet sheet = workbook.createSheet("Sheet1");

        // Header Row
        Row header = sheet.createRow(0);
        header.createCell(0).setCellValue("Name");
        header.createCell(1).setCellValue("Age");
        header.createCell(2).setCellValue("Email");

        // Data Rows
        Object[][] data = {
                {"John Doe", 30, "john@test.com"},
                {"Jane Doe", 28, "jane@test.com"},
                {"Bob Smith", 35, "jacky@example.com"},
                {"Swapnil", 37, "swapnil@example.com"}
        };

        int rowNum = 1;
        for (Object[] rowData : data) {
            Row row = sheet.createRow(rowNum++);
            int colNum = 0;
            for (Object field : rowData) {
                row.createCell(colNum++).setCellValue(field.toString());
            }
        }

        try (FileOutputStream fos = new FileOutputStream("EmployeeData.xlsx")) {
            workbook.write(fos);
            System.out.println("Excel file written successfully!");
        } catch (IOException e) {
            e.printStackTrace();
        }
    }
}
