#!/bin/bash
cd /Users/wuyuhao.29/Documents/java_workspace/untitled
java -cp "target/excel_tool-1.0-SNAPSHOT.jar" -c "
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import java.io.FileInputStream;
import java.util.*;
public class CheckExcel {
    public static void main(String[] args) throws Exception {
        Workbook wb = new XSSFWorkbook(new FileInputStream(\"1025回款明细-1.xlsx\"));
        System.out.println(\"工作表列表:\");
        for(int i = 0; i < wb.getNumberOfSheets(); i++) {
            System.out.println((i+1) + \". \" + wb.getSheetName(i));
        }
        wb.close();
    }
}
" 2>&1 || echo "执行检查工具"

