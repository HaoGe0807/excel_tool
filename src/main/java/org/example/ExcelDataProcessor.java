package org.example;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;

import java.io.*;
import java.util.HashMap;
import java.util.Map;
import java.util.TreeMap;

/**
 * Excel数据分析工具
 * 功能：
 * 1. 从Sheet1读取汇率数据
 * 2. 在DN (Delivery Note)Data表中新增汇率列和CNY万字版本列
 * 3. 根据Currency字段匹配汇率并计算CNY万字版本
 * 4. 按地区+客户汇总CNY万字版本值，生成汇总报告
 */
public class ExcelDataProcessor {
    
    public static void main(String[] args) {
        if (args.length != 1) {
            System.out.println("使用方法: java -jar ExcelDataProcessor.jar <Excel文件路径>");
            System.out.println("示例: java -jar ExcelDataProcessor.jar data.xlsx");
            return;
        }
        
        String inputFilePath = args[0];
        String outputFilePath = inputFilePath.replace(".xlsx", "_processed.xlsx").replace(".xls", "_processed.xls");
        
        try {
            ExcelDataProcessor processor = new ExcelDataProcessor();
            processor.processExcelFile(inputFilePath, outputFilePath);
            System.out.println("处理完成！输出文件: " + outputFilePath);
        } catch (Exception e) {
            System.err.println("处理失败: " + e.getMessage());
            e.printStackTrace();
        }
    }
    
    /**
     * 处理Excel文件
     */
    public void processExcelFile(String inputFilePath, String outputFilePath) throws Exception {
        Workbook workbook = null;
        FileInputStream fis = null;
        FileOutputStream fos = null;
        
        try {
            // 读取Excel文件
            fis = new FileInputStream(inputFilePath);
            workbook = createWorkbook(fis, inputFilePath);
            
            // 读取汇率数据
            Map<String, Double> exchangeRates = readExchangeRates(workbook);
            System.out.println("读取到汇率数据: " + exchangeRates.size() + " 条");
            
            // 读取公司名称映射表
            Map<String, String> companyAbbreviations = readCompanyAbbreviations(workbook);
            System.out.println("读取到公司名称映射: " + companyAbbreviations.size() + " 条");
            
            // 读取地区翻译表
            Map<String, String> regionTranslations = readRegionTranslations(workbook);
            System.out.println("读取到地区翻译: " + regionTranslations.size() + " 条");
            
            // 处理DN数据表
            processDNData(workbook, exchangeRates);
            
            // 生成汇总报告
            generateSummaryReport(workbook, companyAbbreviations, regionTranslations);
            
            // 保存处理后的文件
            fos = new FileOutputStream(outputFilePath);
            workbook.write(fos);
            
        } finally {
            if (fis != null) fis.close();
            if (fos != null) fos.close();
            if (workbook != null) workbook.close();
        }
    }
    
    /**
     * 创建Workbook对象
     */
    private Workbook createWorkbook(FileInputStream fis, String filePath) throws IOException {
        if (filePath.toLowerCase().endsWith(".xlsx")) {
            return new XSSFWorkbook(fis);
        } else {
            return new HSSFWorkbook(fis);
        }
    }
    
    /**
     * 从币种关系汇率表读取汇率数据
     */
    private Map<String, Double> readExchangeRates(Workbook workbook) throws Exception {
        Map<String, Double> exchangeRates = new HashMap<>();
        
        // 尝试多种可能的表名
        Sheet exchangeSheet = workbook.getSheet("币种关系汇率表");
        if (exchangeSheet == null) {
            exchangeSheet = workbook.getSheet("币种汇率关系表");
        }
        if (exchangeSheet == null) {
            exchangeSheet = workbook.getSheet("Sheet1");
        }
        
        // 如果还是找不到，打印所有工作表名称并抛出错误
        if (exchangeSheet == null) {
            StringBuilder sb = new StringBuilder("未找到汇率工作表。可用工作表列表：\n");
            for (int i = 0; i < workbook.getNumberOfSheets(); i++) {
                sb.append("  - ").append(workbook.getSheetName(i)).append("\n");
            }
            throw new Exception(sb.toString());
        }
        
        // 假设第一行是标题，从第二行开始读取数据
        for (int i = 1; i <= exchangeSheet.getLastRowNum(); i++) {
            Row row = exchangeSheet.getRow(i);
            if (row == null) continue;
            
            Cell currencyCell = row.getCell(0); // 币种列
            Cell rateCell = row.getCell(1);     // 汇率列
            
            if (currencyCell != null && rateCell != null) {
                String currency = getCellValueAsString(currencyCell);
                Double rate = getCellValueAsDouble(rateCell);
                
                if (currency != null && !currency.trim().isEmpty() && rate != null) {
                    exchangeRates.put(currency.trim().toUpperCase(), rate);
                    System.out.println("汇率: " + currency + " = " + rate);
                }
            }
        }
        
        return exchangeRates;
    }
    
    /**
     * 读取公司名称映射表
     */
    private Map<String, String> readCompanyAbbreviations(Workbook workbook) throws Exception {
        Map<String, String> abbreviations = new HashMap<>();
        
        Sheet mappingSheet = workbook.getSheet("公司名称映射表");
        if (mappingSheet == null) {
            System.out.println("警告: 未找到公司名称映射表，将使用客户全称");
            return abbreviations;
        }
        
        // 找到列索引
        Row headerRow = mappingSheet.getRow(0);
        if (headerRow == null) {
            System.out.println("警告: 公司名称映射表没有标题行");
            return abbreviations;
        }
        
        int regionColIndex = findColumnIndex(headerRow, "Region");
        int customerColIndex = findColumnIndex(headerRow, "Customer");
        int abbrevColIndex = findColumnIndex(headerRow, "Abbreviation");
        
        if (regionColIndex == -1 || customerColIndex == -1 || abbrevColIndex == -1) {
            System.out.println("警告: 公司名称映射表列不完整");
            return abbreviations;
        }
        
        // 读取映射数据
        for (int i = 1; i <= mappingSheet.getLastRowNum(); i++) {
            Row row = mappingSheet.getRow(i);
            if (row == null) continue;
            
            String region = getCellValueAsString(row.getCell(regionColIndex));
            String customer = getCellValueAsString(row.getCell(customerColIndex));
            String abbreviation = getCellValueAsString(row.getCell(abbrevColIndex));
            
            if (region != null && customer != null) {
                String key = region + "|" + customer;
                abbreviations.put(key, abbreviation != null ? abbreviation : customer);
            }
        }
        
        return abbreviations;
    }
    
    /**
     * 读取地区翻译表
     */
    private Map<String, String> readRegionTranslations(Workbook workbook) throws Exception {
        Map<String, String> translations = new HashMap<>();
        
        Sheet translationSheet = workbook.getSheet("地区翻译");
        if (translationSheet == null) {
            System.out.println("警告: 未找到地区翻译表，将使用地区英文名称");
            return translations;
        }
        
        // 找到列索引
        Row headerRow = translationSheet.getRow(0);
        if (headerRow == null) {
            System.out.println("警告: 地区翻译表没有标题行");
            return translations;
        }
        
        int regionColIndex = findColumnIndex(headerRow, "Region");
        int chineseColIndex = findColumnIndex(headerRow, "Chinese");
        
        if (regionColIndex == -1 || chineseColIndex == -1) {
            System.out.println("警告: 地区翻译表列不完整");
            return translations;
        }
        
        // 读取映射数据
        for (int i = 1; i <= translationSheet.getLastRowNum(); i++) {
            Row row = translationSheet.getRow(i);
            if (row == null) continue;
            
            String region = getCellValueAsString(row.getCell(regionColIndex));
            String chinese = getCellValueAsString(row.getCell(chineseColIndex));
            
            if (region != null && chinese != null) {
                translations.put(region, chinese);
            }
        }
        
        return translations;
    }
    
    /**
     * 处理DN数据表
     */
    private void processDNData(Workbook workbook, Map<String, Double> exchangeRates) throws Exception {
        Sheet dnSheet = workbook.getSheet("DN (Delivery Note)Data");
        if (dnSheet == null) {
            throw new Exception("未找到DN (Delivery Note)Data工作表");
        }
        
        // 找到Currency和Amount To Be Paid列的索引
        Row headerRow = dnSheet.getRow(0);
        if (headerRow == null) {
            throw new Exception("DN数据表没有标题行");
        }
        
        int currencyColIndex = findColumnIndex(headerRow, "Currency");
        int amountColIndex = findColumnIndex(headerRow, "Amount To Be Paid");
        
        if (currencyColIndex == -1) {
            throw new Exception("未找到Currency列");
        }
        if (amountColIndex == -1) {
            throw new Exception("未找到Amount To Be Paid列");
        }
        
        System.out.println("Currency列索引: " + currencyColIndex);
        System.out.println("Amount To Be Paid列索引: " + amountColIndex);
        
        // 在标题行添加新列
        int lastColIndex = headerRow.getLastCellNum();
        Cell exchangeRateHeader = headerRow.createCell(lastColIndex);
        exchangeRateHeader.setCellValue("汇率");
        
        Cell cnyHeader = headerRow.createCell(lastColIndex + 1);
        cnyHeader.setCellValue("CNY万字版本");
        
        // 处理数据行
        int processedRows = 0;
        for (int i = 1; i <= dnSheet.getLastRowNum(); i++) {
            Row row = dnSheet.getRow(i);
            if (row == null) continue;
            
            Cell currencyCell = row.getCell(currencyColIndex);
            Cell amountCell = row.getCell(amountColIndex);
            
            if (currencyCell != null && amountCell != null) {
                String currency = getCellValueAsString(currencyCell);
                Double amount = getCellValueAsDouble(amountCell);
                
                if (currency != null && amount != null) {
                    // 查找汇率
                    Double exchangeRate = exchangeRates.get(currency.trim().toUpperCase());
                    
                    // 创建汇率列
                    Cell exchangeRateCell = row.createCell(lastColIndex);
                    if (exchangeRate != null) {
                        exchangeRateCell.setCellValue(exchangeRate);
                    } else {
                        exchangeRateCell.setCellValue("未找到汇率");
                        System.out.println("警告: 未找到币种 " + currency + " 的汇率");
                    }
                    
                    // 创建CNY万字版本列
                    Cell cnyCell = row.createCell(lastColIndex + 1);
                    if (exchangeRate != null) {
                        double cnyAmount = amount * exchangeRate;
                        double cnyWanVersion = cnyAmount / 10000.0;
                        cnyCell.setCellValue(cnyWanVersion);
                    } else {
                        cnyCell.setCellValue("无法计算");
                    }
                    
                    processedRows++;
                }
            }
        }
        
        System.out.println("处理了 " + processedRows + " 行数据");
    }
    
    /**
     * 查找列索引
     */
    private int findColumnIndex(Row headerRow, String columnName) {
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
    
    /**
     * 获取单元格的字符串值
     */
    private String getCellValueAsString(Cell cell) {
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
    
    /**
     * 获取单元格的数值
     */
    private Double getCellValueAsDouble(Cell cell) {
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
    
    /**
     * 生成汇总报告
     */
    private void generateSummaryReport(Workbook workbook, Map<String, String> companyAbbreviations, Map<String, String> regionTranslations) throws Exception {
        Sheet dnSheet = workbook.getSheet("DN (Delivery Note)Data");
        if (dnSheet == null) {
            throw new Exception("未找到DN (Delivery Note)Data工作表");
        }
        
        // 找到相关列的索引
        Row headerRow = dnSheet.getRow(0);
        int regionColIndex = findColumnIndex(headerRow, "Region");
        int customerColIndex = findColumnIndex(headerRow, "Customer");
        int cnyColIndex = findColumnIndex(headerRow, "CNY万字版本");
        
        if (regionColIndex == -1) {
            throw new Exception("未找到Region列");
        }
        if (customerColIndex == -1) {
            throw new Exception("未找到Customer列");
        }
        if (cnyColIndex == -1) {
            throw new Exception("未找到CNY万字版本列");
        }
        
        System.out.println("开始生成汇总报告...");
        System.out.println("Region列索引: " + regionColIndex);
        System.out.println("Customer列索引: " + customerColIndex);
        System.out.println("CNY万字版本列索引: " + cnyColIndex);
        
        // 按地区+客户汇总数据
        Map<String, Double> summaryData = new TreeMap<>();
        Map<String, Double> regionTotals = new TreeMap<>();
        double grandTotal = 0.0;
        
        for (int i = 1; i <= dnSheet.getLastRowNum(); i++) {
            Row row = dnSheet.getRow(i);
            if (row == null) continue;
            
            String region = getCellValueAsString(row.getCell(regionColIndex));
            String customer = getCellValueAsString(row.getCell(customerColIndex));
            Double cnyValue = getCellValueAsDouble(row.getCell(cnyColIndex));
            
            if (region != null && customer != null && cnyValue != null) {
                String key = region + "|" + customer;
                summaryData.put(key, summaryData.getOrDefault(key, 0.0) + cnyValue);
                
                // 计算地区汇总
                regionTotals.put(region, regionTotals.getOrDefault(region, 0.0) + cnyValue);
                grandTotal += cnyValue;
            }
        }
        
        // 创建汇总工作表
        Sheet summarySheet = workbook.createSheet("汇总报告");
        
        // 创建标题行
        Row summaryHeaderRow = summarySheet.createRow(0);
        summaryHeaderRow.createCell(0).setCellValue("Region");
        summaryHeaderRow.createCell(1).setCellValue("Customer");
        summaryHeaderRow.createCell(2).setCellValue("CNY万字版本值总和");
        
        // 写入汇总数据，按地区分组显示
        int rowIndex = 1;
        String currentRegion = "";
        boolean isFirstRow = true;
        
        for (Map.Entry<String, Double> entry : summaryData.entrySet()) {
            String[] parts = entry.getKey().split("\\|");
            String region = parts[0];
            String customer = parts[1];
            Double totalValue = entry.getValue();
            
            // 如果是新地区，且不是第一行，先添加上一地区的小计行
            if (!isFirstRow && !region.equals(currentRegion)) {
                // 添加上一地区的小计行
                Row subtotalRow = summarySheet.createRow(rowIndex++);
                CellStyle boldStyle = workbook.createCellStyle();
                Font boldFont = workbook.createFont();
                boldFont.setBold(true);
                boldStyle.setFont(boldFont);
                
                subtotalRow.createCell(0).setCellValue(currentRegion + " 小计");
                subtotalRow.getCell(0).setCellStyle(boldStyle);
                subtotalRow.createCell(1).setCellValue("");
                subtotalRow.createCell(2).setCellValue(regionTotals.get(currentRegion));
                subtotalRow.getCell(2).setCellStyle(boldStyle);
                
                // 添加空行
                summarySheet.createRow(rowIndex++);
            }
            
            Row summaryRow = summarySheet.createRow(rowIndex++);
            summaryRow.createCell(0).setCellValue(region);
            summaryRow.createCell(1).setCellValue(customer);
            summaryRow.createCell(2).setCellValue(totalValue);
            
            currentRegion = region;
            isFirstRow = false;
        }
        
        // 添加最后一个地区的小计行
        if (!summaryData.isEmpty()) {
            Row subtotalRow = summarySheet.createRow(rowIndex++);
            CellStyle boldStyle = workbook.createCellStyle();
            Font boldFont = workbook.createFont();
            boldFont.setBold(true);
            boldStyle.setFont(boldFont);
            
            subtotalRow.createCell(0).setCellValue(currentRegion + " 小计");
            subtotalRow.getCell(0).setCellStyle(boldStyle);
            subtotalRow.createCell(1).setCellValue("");
            subtotalRow.createCell(2).setCellValue(regionTotals.get(currentRegion));
            subtotalRow.getCell(2).setCellStyle(boldStyle);
            
            // 添加空行
            summarySheet.createRow(rowIndex++);
        }
        
        // 添加总计行
        Row grandTotalRow = summarySheet.createRow(rowIndex++);
        CellStyle grandTotalStyle = workbook.createCellStyle();
        Font grandTotalFont = workbook.createFont();
        grandTotalFont.setBold(true);
        grandTotalStyle.setFont(grandTotalFont);
        grandTotalStyle.setFillForegroundColor(IndexedColors.GREY_25_PERCENT.getIndex());
        grandTotalStyle.setFillPattern(FillPatternType.SOLID_FOREGROUND);
        
        grandTotalRow.createCell(0).setCellValue("总计");
        grandTotalRow.getCell(0).setCellStyle(grandTotalStyle);
        grandTotalRow.createCell(1).setCellValue("");
        grandTotalRow.createCell(2).setCellValue(grandTotal);
        grandTotalRow.getCell(2).setCellStyle(grandTotalStyle);
        
        // 自动调整列宽
        for (int i = 0; i < 3; i++) {
            summarySheet.autoSizeColumn(i);
        }
        
        System.out.println("汇总报告生成完成！");
        System.out.println("汇总条目数: " + summaryData.size());
        
        // 显示汇总结果
        System.out.println("\n=== 汇总结果预览 ===");
        int count = 0;
        for (Map.Entry<String, Double> entry : summaryData.entrySet()) {
            if (count < 10) { // 只显示前10条
                String[] parts = entry.getKey().split("\\|");
                System.out.println(parts[0] + " | " + parts[1] + " | " + entry.getValue());
                count++;
            }
        }
        if (summaryData.size() > 10) {
            System.out.println("... 还有 " + (summaryData.size() - 10) + " 条记录");
        }
        
        // 生成地区+简称汇总报告
        generateAbbreviationSummaryReport(workbook, companyAbbreviations, summaryData, regionTranslations);
    }
    
    /**
     * 生成地区+简称汇总报告
     */
    private void generateAbbreviationSummaryReport(Workbook workbook, Map<String, String> companyAbbreviations, 
                                                   Map<String, Double> originalSummaryData, Map<String, String> regionTranslations) throws Exception {
        
        // 按地区+简称汇总数据
        Map<String, Double> abbrevSummaryData = new TreeMap<>();
        Map<String, Double> abbrevRegionTotals = new TreeMap<>();
        double abbrevGrandTotal = 0.0;
        
        for (Map.Entry<String, Double> entry : originalSummaryData.entrySet()) {
            String[] parts = entry.getKey().split("\\|");
            String region = parts[0];
            String customer = parts[1];
            Double value = entry.getValue();
            
            // 查找简称，如果没有则使用客户全称
            String key = region + "|" + customer;
            String abbreviation = companyAbbreviations.getOrDefault(key, customer);
            
            // 如果简称为空，则使用客户全称
            if (abbreviation == null || abbreviation.trim().isEmpty()) {
                abbreviation = customer;
            }
            
            String abbrevKey = region + "|" + abbreviation;
            abbrevSummaryData.put(abbrevKey, abbrevSummaryData.getOrDefault(abbrevKey, 0.0) + value);
            
            // 计算地区汇总
            abbrevRegionTotals.put(region, abbrevRegionTotals.getOrDefault(region, 0.0) + value);
            abbrevGrandTotal += value;
        }
        
        // 创建简称汇总工作表
        Sheet abbrevSheet = workbook.createSheet("地区简称汇总报告");
        
        // 创建标题行
        Row abbrevHeaderRow = abbrevSheet.createRow(0);
        abbrevHeaderRow.createCell(0).setCellValue("Region");
        abbrevHeaderRow.createCell(1).setCellValue("Abbreviation");
        abbrevHeaderRow.createCell(2).setCellValue("CNY万字版本值总和");
        
        // 写入汇总数据，按地区分组显示
        int rowIndex = 1;
        String currentRegion = "";
        boolean isFirstRow = true;
        
        for (Map.Entry<String, Double> entry : abbrevSummaryData.entrySet()) {
            String[] parts = entry.getKey().split("\\|");
            String region = parts[0];
            String abbreviation = parts[1];
            Double totalValue = entry.getValue();
            
            // 如果是新地区，且不是第一行，先添加上一地区的小计行
            if (!isFirstRow && !region.equals(currentRegion)) {
                Row subtotalRow = abbrevSheet.createRow(rowIndex++);
                CellStyle boldStyle = workbook.createCellStyle();
                Font boldFont = workbook.createFont();
                boldFont.setBold(true);
                boldStyle.setFont(boldFont);
                
                // 使用地区翻译显示小计行
                String currentRegionDisplay = regionTranslations.getOrDefault(currentRegion, currentRegion);
                subtotalRow.createCell(0).setCellValue(currentRegionDisplay + " 小计");
                subtotalRow.getCell(0).setCellStyle(boldStyle);
                subtotalRow.createCell(1).setCellValue("");
                long regionTotal = Math.round(abbrevRegionTotals.get(currentRegion));
                subtotalRow.createCell(2).setCellValue(regionTotal);
                subtotalRow.getCell(2).setCellStyle(boldStyle);
                
                abbrevSheet.createRow(rowIndex++);
            }
            
            Row summaryRow = abbrevSheet.createRow(rowIndex++);
            // 使用地区翻译，如果没有翻译则使用原英文名称
            String regionDisplay = regionTranslations.getOrDefault(region, region);
            summaryRow.createCell(0).setCellValue(regionDisplay);
            summaryRow.createCell(1).setCellValue(abbreviation);
            summaryRow.createCell(2).setCellValue(Math.round(totalValue));
            
            currentRegion = region;
            isFirstRow = false;
        }
        
        // 添加最后一个地区的小计行
        if (!abbrevSummaryData.isEmpty()) {
            Row subtotalRow = abbrevSheet.createRow(rowIndex++);
            CellStyle boldStyle = workbook.createCellStyle();
            Font boldFont = workbook.createFont();
            boldFont.setBold(true);
            boldStyle.setFont(boldFont);
            
            // 使用地区翻译显示小计行
            String currentRegionDisplay = regionTranslations.getOrDefault(currentRegion, currentRegion);
            subtotalRow.createCell(0).setCellValue(currentRegionDisplay + " 小计");
            subtotalRow.getCell(0).setCellStyle(boldStyle);
            subtotalRow.createCell(1).setCellValue("");
            long regionTotal = Math.round(abbrevRegionTotals.get(currentRegion));
            subtotalRow.createCell(2).setCellValue(regionTotal);
            subtotalRow.getCell(2).setCellStyle(boldStyle);
            
            abbrevSheet.createRow(rowIndex++);
        }
        
        // 添加总计行
        Row grandTotalRow = abbrevSheet.createRow(rowIndex++);
        CellStyle grandTotalStyle = workbook.createCellStyle();
        Font grandTotalFont = workbook.createFont();
        grandTotalFont.setBold(true);
        grandTotalStyle.setFont(grandTotalFont);
        grandTotalStyle.setFillForegroundColor(IndexedColors.GREY_25_PERCENT.getIndex());
        grandTotalStyle.setFillPattern(FillPatternType.SOLID_FOREGROUND);
        
        grandTotalRow.createCell(0).setCellValue("总计");
        grandTotalRow.getCell(0).setCellStyle(grandTotalStyle);
        grandTotalRow.createCell(1).setCellValue("");
        long grandTotalRounded = Math.round(abbrevGrandTotal);
        grandTotalRow.createCell(2).setCellValue(grandTotalRounded);
        grandTotalRow.getCell(2).setCellStyle(grandTotalStyle);
        
        // 自动调整列宽
        for (int i = 0; i < 3; i++) {
            abbrevSheet.autoSizeColumn(i);
        }
        
        System.out.println("\n地区简称汇总报告生成完成！");
        System.out.println("汇总条目数: " + abbrevSummaryData.size());
        
        // 显示汇总结果预览
        System.out.println("\n=== 简称汇总结果预览 ===");
        int count = 0;
        for (Map.Entry<String, Double> entry : abbrevSummaryData.entrySet()) {
            if (count < 10) {
                String[] parts = entry.getKey().split("\\|");
                System.out.println(parts[0] + " | " + parts[1] + " | " + entry.getValue());
                count++;
            }
        }
        if (abbrevSummaryData.size() > 10) {
            System.out.println("... 还有 " + (abbrevSummaryData.size() - 10) + " 条记录");
        }
    }
}
