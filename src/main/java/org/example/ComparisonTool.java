package org.example;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.FileInputStream;
import java.io.IOException;
import java.util.ArrayList;
import java.util.List;

/**
 * 对比工具计算的结果和原始Excel中的CNY万字版本值
 */
public class ComparisonTool {
    
    public static void main(String[] args) {
        try {
            compareResults("1011 回款明细.xlsx", "1011 回款明细_processed_processed.xlsx");
        } catch (Exception e) {
            System.err.println("对比失败: " + e.getMessage());
            e.printStackTrace();
        }
    }
    
    public static void compareResults(String originalFile, String processedFile) throws IOException {
        // 读取原始文件
        FileInputStream fis1 = new FileInputStream(originalFile);
        Workbook originalWorkbook = new XSSFWorkbook(fis1);
        
        // 读取处理后的文件
        FileInputStream fis2 = new FileInputStream(processedFile);
        Workbook processedWorkbook = new XSSFWorkbook(fis2);
        
        Sheet originalSheet = originalWorkbook.getSheet("DN (Delivery Note)Data");
        Sheet processedSheet = processedWorkbook.getSheet("DN (Delivery Note)Data");
        
        if (originalSheet == null || processedSheet == null) {
            System.err.println("未找到DN (Delivery Note)Data工作表");
            return;
        }
        
        System.out.println("=== 对比分析结果 ===");
        System.out.println("原始文件: " + originalFile);
        System.out.println("处理后文件: " + processedFile);
        System.out.println();
        
        // 找到原始文件中的CNY万字版本列
        Row originalHeader = originalSheet.getRow(0);
        int originalCnyCol = findColumnIndex(originalHeader, "CNY万字版本");
        
        if (originalCnyCol == -1) {
            System.err.println("原始文件中未找到CNY万字版本列");
            return;
        }
        
        // 找到处理后文件中的列
        Row processedHeader = processedSheet.getRow(0);
        int currencyCol = findColumnIndex(processedHeader, "Currency");
        int amountCol = findColumnIndex(processedHeader, "Amount To Be Paid");
        int exchangeRateCol = findColumnIndex(processedHeader, "汇率");
        int processedCnyCol = findColumnIndex(processedHeader, "CNY万字版本");
        
        System.out.println("列索引:");
        System.out.println("  原始CNY万字版本: " + originalCnyCol);
        System.out.println("  Currency: " + currencyCol);
        System.out.println("  Amount To Be Paid: " + amountCol);
        System.out.println("  汇率: " + exchangeRateCol);
        System.out.println("  处理后CNY万字版本: " + processedCnyCol);
        System.out.println();
        
        // 对比数据
        List<ComparisonResult> results = new ArrayList<>();
        int totalRows = Math.min(originalSheet.getLastRowNum(), processedSheet.getLastRowNum());
        int matchCount = 0;
        int mismatchCount = 0;
        int missingCount = 0;
        
        for (int i = 1; i <= totalRows; i++) {
            Row originalRow = originalSheet.getRow(i);
            Row processedRow = processedSheet.getRow(i);
            
            if (originalRow == null || processedRow == null) continue;
            
            String orderId = getCellValueAsString(originalRow.getCell(0));
            String currency = getCellValueAsString(processedRow.getCell(currencyCol));
            Double amount = getCellValueAsDouble(processedRow.getCell(amountCol));
            Double exchangeRate = getCellValueAsDouble(processedRow.getCell(exchangeRateCol));
            Double originalCny = getCellValueAsDouble(originalRow.getCell(originalCnyCol));
            Double processedCny = getCellValueAsDouble(processedRow.getCell(processedCnyCol));
            
            ComparisonResult result = new ComparisonResult();
            result.orderId = orderId;
            result.currency = currency;
            result.amount = amount;
            result.exchangeRate = exchangeRate;
            result.originalCny = originalCny;
            result.processedCny = processedCny;
            
            if (originalCny != null && processedCny != null) {
                // 允许小的浮点误差
                if (Math.abs(originalCny - processedCny) < 0.0001) {
                    result.status = "匹配";
                    matchCount++;
                } else {
                    result.status = "不匹配";
                    result.difference = originalCny - processedCny;
                    mismatchCount++;
                }
            } else {
                result.status = "数据缺失";
                missingCount++;
            }
            
            results.add(result);
        }
        
        // 显示统计结果
        System.out.println("=== 统计结果 ===");
        System.out.println("总行数: " + totalRows);
        System.out.println("匹配: " + matchCount);
        System.out.println("不匹配: " + mismatchCount);
        System.out.println("数据缺失: " + missingCount);
        System.out.println("匹配率: " + String.format("%.2f%%", (double)matchCount / totalRows * 100));
        System.out.println();
        
        // 显示不匹配的详细信息（前20个）
        System.out.println("=== 不匹配的详细信息（前20个）===");
        int showCount = 0;
        for (ComparisonResult result : results) {
            if ("不匹配".equals(result.status) && showCount < 20) {
                System.out.println("订单: " + result.orderId);
                System.out.println("  币种: " + result.currency);
                System.out.println("  金额: " + result.amount);
                System.out.println("  汇率: " + result.exchangeRate);
                System.out.println("  原始CNY: " + result.originalCny);
                System.out.println("  计算CNY: " + result.processedCny);
                System.out.println("  差异: " + result.difference);
                System.out.println();
                showCount++;
            }
        }
        
        if (mismatchCount > 20) {
            System.out.println("... 还有 " + (mismatchCount - 20) + " 个不匹配项");
        }
        
        // 显示匹配的示例（前10个）
        System.out.println("=== 匹配的示例（前10个）===");
        showCount = 0;
        for (ComparisonResult result : results) {
            if ("匹配".equals(result.status) && showCount < 10) {
                System.out.println("订单: " + result.orderId + 
                    " | 币种: " + result.currency + 
                    " | 金额: " + result.amount + 
                    " | CNY: " + result.originalCny);
                showCount++;
            }
        }
        
        originalWorkbook.close();
        processedWorkbook.close();
        fis1.close();
        fis2.close();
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
    
    static class ComparisonResult {
        String orderId;
        String currency;
        Double amount;
        Double exchangeRate;
        Double originalCny;
        Double processedCny;
        String status;
        Double difference;
    }
}

