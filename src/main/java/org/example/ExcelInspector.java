package org.example;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.FileInputStream;
import java.io.IOException;

/**
 * 检查Excel文件结构
 */
public class ExcelInspector {
    
    public static void main(String[] args) {
        try {
            inspectExcel("1025回款明细.xlsx");
        } catch (Exception e) {
            System.err.println("检查失败: " + e.getMessage());
            e.printStackTrace();
        }
    }
    
    public static void inspectExcel(String filePath) throws IOException {
        FileInputStream fis = new FileInputStream(filePath);
        Workbook workbook = new XSSFWorkbook(fis);
        
        System.out.println("=== Excel文件结构分析 ===");
        System.out.println("文件: " + filePath);
        System.out.println();
        
        // 显示所有工作表
        System.out.println("工作表列表:");
        for (int i = 0; i < workbook.getNumberOfSheets(); i++) {
            Sheet sheet = workbook.getSheetAt(i);
            System.out.println("  " + (i + 1) + ". " + sheet.getSheetName());
        }
        System.out.println();
        
        // 检查每个工作表的结构
        for (int i = 0; i < workbook.getNumberOfSheets(); i++) {
            Sheet sheet = workbook.getSheetAt(i);
            System.out.println("=== 工作表: " + sheet.getSheetName() + " ===");
            
            if (sheet.getLastRowNum() > 0) {
                Row headerRow = sheet.getRow(0);
                if (headerRow != null) {
                    System.out.println("列标题:");
                    for (int j = 0; j < headerRow.getLastCellNum(); j++) {
                        Cell cell = headerRow.getCell(j);
                        String cellValue = getCellValueAsString(cell);
                        System.out.println("  " + (j + 1) + ". " + cellValue);
                    }
                }
                
                System.out.println("数据行数: " + sheet.getLastRowNum());
                
                // 显示前几行数据
                System.out.println("前3行数据:");
                for (int rowIndex = 0; rowIndex <= Math.min(2, sheet.getLastRowNum()); rowIndex++) {
                    Row row = sheet.getRow(rowIndex);
                    if (row != null) {
                        System.out.print("  行" + (rowIndex + 1) + ": ");
                        for (int colIndex = 0; colIndex < Math.min(5, row.getLastCellNum()); colIndex++) {
                            Cell cell = row.getCell(colIndex);
                            String cellValue = getCellValueAsString(cell);
                            System.out.print(cellValue + " | ");
                        }
                        System.out.println();
                    }
                }
            } else {
                System.out.println("工作表为空");
            }
            System.out.println();
        }
        
        workbook.close();
        fis.close();
    }
    
    private static String getCellValueAsString(Cell cell) {
        if (cell == null) return "";
        
        switch (cell.getCellType()) {
            case STRING:
                return cell.getStringCellValue();
            case NUMERIC:
                if (DateUtil.isCellDateFormatted(cell)) {
                    return cell.getDateCellValue().toString();
                } else {
                    return String.valueOf(cell.getNumericCellValue());
                }
            case BOOLEAN:
                return String.valueOf(cell.getBooleanCellValue());
            case FORMULA:
                return cell.getCellFormula();
            default:
                return "";
        }
    }
}

