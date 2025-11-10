package org.example;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.FileOutputStream;
import java.io.IOException;

/**
 * 创建测试用的Excel文件
 */
public class TestExcelCreator {
    
    public static void main(String[] args) {
        try {
            createTestExcel();
            System.out.println("测试Excel文件创建成功: test_data.xlsx");
        } catch (Exception e) {
            System.err.println("创建测试文件失败: " + e.getMessage());
            e.printStackTrace();
        }
    }
    
    public static void createTestExcel() throws IOException {
        Workbook workbook = new XSSFWorkbook();
        
        // 创建Sheet1 - 汇率表
        Sheet sheet1 = workbook.createSheet("Sheet1");
        
        // 添加标题行
        Row headerRow1 = sheet1.createRow(0);
        headerRow1.createCell(0).setCellValue("币种");
        headerRow1.createCell(1).setCellValue("汇率");
        
        // 添加汇率数据
        String[][] exchangeData = {
            {"USD", "7.2"},
            {"EUR", "7.8"},
            {"GBP", "8.9"},
            {"JPY", "0.05"},
            {"CNY", "1.0"}
        };
        
        for (int i = 0; i < exchangeData.length; i++) {
            Row row = sheet1.createRow(i + 1);
            row.createCell(0).setCellValue(exchangeData[i][0]);
            row.createCell(1).setCellValue(Double.parseDouble(exchangeData[i][1]));
        }
        
        // 创建DN (Delivery Note)Data表
        Sheet dnSheet = workbook.createSheet("DN (Delivery Note)Data");
        
        // 添加标题行
        Row headerRow2 = dnSheet.createRow(0);
        headerRow2.createCell(0).setCellValue("订单号");
        headerRow2.createCell(1).setCellValue("Currency");
        headerRow2.createCell(2).setCellValue("Amount To Be Paid");
        headerRow2.createCell(3).setCellValue("客户名称");
        
        // 添加测试数据
        Object[][] testData = {
            {"ORD001", "USD", 1000.0, "客户A"},
            {"ORD002", "EUR", 2000.0, "客户B"},
            {"ORD003", "GBP", 1500.0, "客户C"},
            {"ORD004", "JPY", 100000.0, "客户D"},
            {"ORD005", "CNY", 5000.0, "客户E"},
            {"ORD006", "USD", 3000.0, "客户F"},
            {"ORD007", "EUR", 2500.0, "客户G"}
        };
        
        for (int i = 0; i < testData.length; i++) {
            Row row = dnSheet.createRow(i + 1);
            row.createCell(0).setCellValue((String) testData[i][0]);
            row.createCell(1).setCellValue((String) testData[i][1]);
            row.createCell(2).setCellValue((Double) testData[i][2]);
            row.createCell(3).setCellValue((String) testData[i][3]);
        }
        
        // 保存文件
        FileOutputStream fileOut = new FileOutputStream("test_data.xlsx");
        workbook.write(fileOut);
        fileOut.close();
        workbook.close();
        
        System.out.println("测试数据说明:");
        System.out.println("汇率数据:");
        for (String[] data : exchangeData) {
            System.out.println("  " + data[0] + " = " + data[1]);
        }
        System.out.println("\n业务数据:");
        for (Object[] data : testData) {
            System.out.println("  " + data[0] + " - " + data[1] + " " + data[2]);
        }
        
        System.out.println("\n预期结果:");
        System.out.println("ORD001: 1000 USD * 7.2 = 7200 CNY, 万字版本 = 0.72");
        System.out.println("ORD002: 2000 EUR * 7.8 = 15600 CNY, 万字版本 = 1.56");
        System.out.println("ORD003: 1500 GBP * 8.9 = 13350 CNY, 万字版本 = 1.335");
        System.out.println("ORD004: 100000 JPY * 0.05 = 5000 CNY, 万字版本 = 0.5");
        System.out.println("ORD005: 5000 CNY * 1.0 = 5000 CNY, 万字版本 = 0.5");
    }
}

