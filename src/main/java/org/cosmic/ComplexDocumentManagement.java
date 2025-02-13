/*
package org.cosmic;
//import org.apache.poi.xwpf.usermodel.*;
//import java.util.List;
//import java.io.FileOutputStream;
//import java.io.IOException;
//import org.apache.poi.xwpf.usermodel.XWPFDocument;

import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.apache.poi.xwpf.usermodel.XWPFRun;
import org.apache.poi.xwpf.usermodel.XWPFStyles;
import org.apache.xmlbeans.XmlException;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTStyles;

import java.io.FileInputStream;
import java.io.FileNotFoundException;
//import java.io.FileOutputStream;
import java.io.FileOutputStream;
import java.io.IOException;

public class ComplexDocumentManagement {
    public static void main(String[] args) {

        XWPFDocument doc = new XWPFDocument();
        // word整体样式
        FileInputStream fis = null;
        try {
            fis = new FileInputStream("cosinput/format.docx");
        } catch (FileNotFoundException e) {
            throw new RuntimeException(e);
        }
        // 读取模板文档
        XWPFDocument template = null;
        try {
            template = new XWPFDocument(fis);
        } catch (IOException e) {
            throw new RuntimeException(e);
        }
        // 获得模板文档的整体样式
        CTStyles wordStyles = null;
        try {
            wordStyles = template.getStyle();
        } catch (XmlException e) {
            throw new RuntimeException(e);
        } catch (IOException e) {
            throw new RuntimeException(e);
        }
        // 获取新建文档对象的样式
        XWPFStyles newStyles = doc.createStyles();
        // 关键行// 修改设置文档样式为静态块中读取到的样式
        newStyles.setStyles(wordStyles);



        // 创建文档和段落
//        XWPFDocument document = new XWPFDocument();
//        document.create
//        XWPFParagraph paragraph = document.createParagraph();
        XWPFParagraph paragraph0 = doc.createParagraph();
        // 添加段落文本
        XWPFRun run0 = paragraph0.createRun();
        paragraph0.setStyle("1");
        run0.setText("正文");
        run0.addBreak(); // 每个单元格内容后添加换行符
        XWPFParagraph paragraph1 = doc.createParagraph();
        // 添加段落文本
        XWPFRun run1 = paragraph1.createRun();
        paragraph1.setStyle("2");
        run1.setText("标题1");
        run1.addBreak(); // 每个单元格内容后添加换行符
        XWPFParagraph paragraph2= doc.createParagraph();
        // 添加段落文本
        XWPFRun run2 = paragraph2.createRun();
        paragraph2.setStyle("3");
        run2.setText("标题2");
        run2.addBreak(); // 每个单元格内容后添加换行符
        XWPFParagraph paragraph3 = doc.createParagraph();
        // 添加段落文本
        XWPFRun run3 = paragraph3.createRun();
        paragraph3.setStyle("4");
        run3.setText("标题3");
        run3.addBreak(); // 每个单元格内容后添加换行符
        XWPFParagraph paragraph4 = doc.createParagraph();
        // 添加段落文本
        XWPFRun run4 = paragraph4.createRun();
        paragraph4.setStyle("5");
        run4.setText("标题4");
        run4.addBreak(); // 每个单元格内容后添加换行符

        XWPFParagraph paragraph5 = doc.createParagraph();
        // 添加段落文本
        XWPFRun run5 = paragraph5.createRun();
        paragraph5.setStyle("6");
        run5.setText("标题5");
        run5.addBreak(); // 每个单元格内容后添加换行符

        XWPFParagraph paragraph6 = doc.createParagraph();
        // 添加段落文本
        XWPFRun run6 = paragraph6.createRun();
        paragraph6.setStyle("7");
        run6.setText("标题6");
        run6.addBreak(); // 每个单元格内容后添加换行符

        XWPFParagraph paragraph7 = doc.createParagraph();
        // 添加段落文本
        XWPFRun run7 = paragraph7.createRun();
        paragraph7.setStyle("8");
        run7.setText("默认段落字体");
        run7.addBreak(); // 每个单元格内容后添加换行符

        XWPFParagraph paragraph8 = doc.createParagraph();
        // 添加段落文本
        XWPFRun run8 = paragraph8.createRun();
        paragraph8.setStyle("9");
        run8.setText("样式一");
        run8.addBreak(); // 每个单元格内容后添加换行符



        // 设置段落级别为1（标题）
//        paragraph.createRun().setText("1. ");
//        XWPFHeading heading = document.createHeading(1, 0);
//        heading.createRun().setText("这是文档的一个主要部分");
//        // 添加书签
//        document.createBookmark("StartOfSection");
//        document.createBookmark("EndOfSection");
        // 保存文档
        FileOutputStream out = null;
        try {
            out = new FileOutputStream("cosoutput/test.docx");
        } catch (FileNotFoundException e) {
            throw new RuntimeException(e);
        }
        try {
//            document.write(out);
            doc.write(out);
        } catch (IOException e) {
            throw new RuntimeException(e);
        }
        try {
            out.close();
        } catch (IOException e) {
            throw new RuntimeException(e);
        }

 */
/*       // 新建的word文档对象
        XWPFDocument doc = new XWPFDocument();
        // word整体样式
        FileInputStream fis = null;
        try {
            fis = new FileInputStream("cosinput/format.docx");
        } catch (FileNotFoundException e) {
            throw new RuntimeException(e);
        }
        // 读取模板文档
        XWPFDocument template = null;
        try {
            template = new XWPFDocument(fis);
        } catch (IOException e) {
            throw new RuntimeException(e);
        }
        // 获得模板文档的整体样式
        CTStyles wordStyles = null;
        try {
            wordStyles = template.getStyle();
        } catch (XmlException e) {
            throw new RuntimeException(e);
        } catch (IOException e) {
            throw new RuntimeException(e);
        }
        // 获取新建文档对象的样式
        XWPFStyles newStyles = doc.createStyles();
        // 关键行// 修改设置文档样式为静态块中读取到的样式
        newStyles.setStyles(wordStyles);


        // 标题1，1级大纲
        XWPFParagraph para1 = doc.createParagraph();
        // 关键行// 1级大纲
        para1.setStyle("1");
        XWPFRun run1 = para1.createRun();
        // 标题内容
        run1.setText("标题1");

        // 标题2，2级大纲
        XWPFParagraph para2 = doc.createParagraph();
        // 关键行// 2级大纲
        para2.setStyle("2");
        XWPFRun run2 = para2.createRun();
        // 标题内容
        run2.setText("标题2");

        // 正文
        XWPFParagraph paraX = doc.createParagraph();
        XWPFRun runX = paraX.createRun();
        for(int i=0;i<100;i++) {
            // 正文内容
            runX.setText("正文\r\n");
        }

        // word写入到文件
        FileOutputStream fos;
        try {
            fos = new FileOutputStream("test.docx");
            doc.write(fos);
            fos.close();
        } catch (Exception e) {
            // TODO 自动生成的 catch 块
            e.printStackTrace();
        }
*//*


    }
}
*/
