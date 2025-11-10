package org.example;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.FileInputStream;
import java.io.IOException;

/**
 * 验证Excel处理结果的正确性
 */
public class ResultVerifier {
    
    public static void main(String[] args) {
        try {
            verifyResults("test_data_processed_processed.xlsx");
        } catch (Exception e) {
            System.err.println("验证失败: " + e.getMessage());
            e.printStackTrace();
        }
    }
    
    public static void verifyResults(String filePath) throws IOException {
        FileInputStream fis = new FileInputStream(filePath);
        Workbook workbook = new XSSFWorkbook(fis);
        
        Sheet dnSheet = workbook.getSheet("DN (Delivery Note)Data");
        if (dnSheet == null) {
            System.err.println("未找到DN (Delivery Note)Data工作表");
            return;
        }
        
        System.out.println("=== 验证处理结果 ===");
        System.out.println("文件: " + filePath);
        System.out.println();
        
        // 找到列索引
        Row headerRow = dnSheet.getRow(0);
        int currencyCol = findColumnIndex(headerRow, "Currency");
        int amountCol = findColumnIndex(headerRow, "Amount To Be Paid");
        int exchangeRateCol = findColumnIndex(headerRow, "汇率");
        int cnyCol = findColumnIndex(headerRow, "CNY万字版本");
        
        System.out.println("列索引:");
        System.out.println("  Currency: " + currencyCol);
        System.out.println("  Amount To Be Paid: " + amountCol);
        System.out.println("  汇率: " + exchangeRateCol);
        System.out.println("  CNY万字版本: " + cnyCol);
        System.out.println();
        
        // 验证每一行数据
        boolean allCorrect = true;
        for (int i = 1; i <= dnSheet.getLastRowNum(); i++) {
            Row row = dnSheet.getRow(i);
            if (row == null) continue;
            
            String orderId = getCellValueAsString(row.getCell(0));
            String currency = getCellValueAsString(row.getCell(currencyCol));
            Double amount = getCellValueAsDouble(row.getCell(amountCol));
            Double exchangeRate = getCellValueAsDouble(row.getCell(exchangeRateCol));
            Double cnyWanVersion = getCellValueAsDouble(row.getCell(cnyCol));
            
            System.out.println("订单: " + orderId);
            System.out.println("  币种: " + currency);
            System.out.println("  金额: " + amount);
            System.out.println("  汇率: " + exchangeRate);
            System.out.println("  CNY万字版本: " + cnyWanVersion);
            
            // 验证计算是否正确
            if (exchangeRate != null && amount != null && cnyWanVersion != null) {
                double expectedCny = amount * exchangeRate;
                double expectedWanVersion = expectedCny / 10000.0;
                double actualWanVersion = cnyWanVersion;
                
                System.out.println("  预期CNY: " + expectedCny);
                System.out.println("  预期万字版本: " + expectedWanVersion);
                System.out.println("  实际万字版本: " + actualWanVersion);
                
                // 允许小的浮点误差
                if (Math.abs(expectedWanVersion - actualWanVersion) < 0.0001) {
                    System.out.println("  ✓ 计算正确");
                } else {
                    System.out.println("  ✗ 计算错误！");
                    allCorrect = false;
                }
            } else {
                System.out.println("  ✗ 数据不完整");
                allCorrect = false;
            }
            System.out.println();
        }
        
        if (allCorrect) {
            System.out.println("🎉 所有计算结果都正确！");
        } else {
            System.out.println("❌ 发现计算错误，请检查代码！");
        }
        
        workbook.close();
        fis.close();
    }
    
    private static int findColumnIndex(Row headerRow, String columnName) {
        for (int i = 0; i < headerRow.getLastCellNum(); i++) {
            Cell cell = headerRow.getCell(i);
            if (cell != null) {
                String cellValue = getCellValueAsString(cell);
                if (columnName.equals(cellValue)) {
                    return i;
                }
            }
        }
        return -1;
    }
    
    private static String getCellValueAsString(Cell cell) {
        if (cell == null) return null;
        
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
    
    private static Double getCellValueAsDouble(Cell cell) {
        if (cell == null) return null;
        
        switch (cell.getCellType()) {
            case NUMERIC:
                return cell.getNumericCellValue();
            case STRING:
                try {
                    return Double.parseDouble(cell.getStringCellValue().replace(",", ""));
                } catch (NumberFormatException e) {
                    return null;
                }
            case FORMULA:
                try {
                    return cell.getNumericCellValue();
                } catch (Exception e) {
                    return null;
                }
            default:
                return null;
        }
    }
}

