/*
package org.example;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.poi.xwpf.usermodel.*;

import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;

public class ExcelToWord {
    public static void main(String[] args) {
        String excelFilePath = "工作量拆分表.xlsx"; // 输入的 Excel 文件路径
        String wordFilePath = "output.docx"; // 输出的 Word 文件路径

        try (FileInputStream excelFile = new FileInputStream(excelFilePath);
             Workbook workbook = new XSSFWorkbook(excelFile);
             XWPFDocument document = new XWPFDocument()) {

            Sheet sheet = workbook.getSheetAt(2); // 获取 Excel 的第一个工作表
            for (Row row : sheet) {
                XWPFParagraph paragraph = document.createParagraph();
                XWPFRun run = paragraph.createRun();
                for (Cell cell : row) {
                    switch (cell.getCellType()) {
                        case STRING:
                            run.setText(cell.getStringCellValue());
                            break;
                        case NUMERIC:
                            if (DateUtil.isCellDateFormatted(cell)) {
                                run.setText(cell.getDateCellValue().toString());
                            } else {
                                run.setText(String.valueOf(cell.getNumericCellValue()));
                            }
                            break;
                        case BOOLEAN:
                            run.setText(String.valueOf(cell.getBooleanCellValue()));
                            break;
                        default:
                            run.setText("");
                    }
                    run.addBreak(); // 每个单元格内容后添加换行符
                }
            }

            try (FileOutputStream out = new FileOutputStream(wordFilePath)) {
                document.write(out);
            }
        } catch (IOException e) {
            e.printStackTrace();
        }
    }
}*/
