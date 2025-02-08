/*
package org.example;

import org.apache.poi.openxml4j.exceptions.InvalidFormatException;
import org.apache.poi.util.IOUtils;
import org.apache.poi.util.Units;
import org.apache.poi.xwpf.usermodel.*;

import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;


public class ImageAndTextToWord {
    public static void main(String[] args) {
        String imagePath = "sequenceDiagram.png"; // 图片的路径
        String wordFilePath = "output.docx"; // 输出的 Word 文件路径

        try (XWPFDocument document = new XWPFDocument();
             FileOutputStream out = new FileOutputStream(wordFilePath)) {

            // 创建段落
            XWPFParagraph paragraph = document.createParagraph();
            // 创建图片运行块
            XWPFRun run = paragraph.createRun();
            run.setText("这是一段文本，后面跟着一张图片：");

            try (FileInputStream inputStream = new FileInputStream(imagePath)) {
                // 将图片添加到运行块
//                run.addPicture(inputStream, XWPFDocument.PICTURE_TYPE_JPEG, imagePath, Units.toEMU(200), Units.toEMU(200));
                run.addPicture(inputStream, XWPFDocument.PICTURE_TYPE_PNG, imagePath, Units.toEMU(200), Units.toEMU(200));
            } catch (InvalidFormatException e) {
                throw new RuntimeException(e);
            }

            // 再添加一段文本
            XWPFRun run2 = paragraph.createRun();
            run2.setText("\n这是图片后面的一段文本。");

            // 输出 Word 文件
            document.write(out);
        } catch (IOException e) {
            e.printStackTrace();
        }
    }
}*/
