package org.cosmic;

import net.sourceforge.plantuml.FileFormat;
import net.sourceforge.plantuml.FileFormatOption;
import net.sourceforge.plantuml.SourceStringReader;

import java.io.*;

import org.apache.poi.openxml4j.exceptions.InvalidFormatException;
import org.apache.poi.util.Units;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.apache.poi.xwpf.usermodel.XWPFRun;

public class CosmicGenerate {
    public static void main(String[] args) {
        // 文档名称拼接
        String wordName = "2024-2025";
        // 定义输入和输出文件路径
        String excelFilePath = "cosinput/COSMIC工作量拆分表"+wordName+".xlsx"; // 输入的 Excel 文件路径
        String wordFilePath = "cosoutput/COSMIC功能需求内容"+wordName+".docx"; // 输出的 Word 文件路径


        //客户需求样式
//        ParaStyle needStyle = new ParaStyle("000000", false, 12,"宋体");
        //一级模块样式
        ParaStyle oneStyle = new ParaStyle("000000", false, 18,"宋体");
        //二级模块样式
        ParaStyle twoStyle = new ParaStyle("000000", false, 16,"宋体");
        //三级模块样式
        ParaStyle threeStyle = new ParaStyle("000000", false, 14,"宋体");
        //功能用户样式
//        ParaStyle useStyle = new ParaStyle("000000", false, 12,"宋体");
        //触发事件样式
//        ParaStyle touchEveStyle = new ParaStyle("000000", false, 12,"宋体");
        //功能过程样式
        ParaStyle funProStyle = new ParaStyle("000000", false, 12,"宋体");
        //子过程描述样式
//        ParaStyle subFunDescStyle = new ParaStyle("000000", false, 12,"宋体");
        //数据移动类型样式
//        ParaStyle dataMoveTypeStyle = new ParaStyle("000000", false, 12,"宋体");
        //数据组样式
//        ParaStyle dataArrayStyle = new ParaStyle("000000", false, 12,"宋体");
        //数据属性样式
//        ParaStyle dataAttrStyle = new ParaStyle("000000", false, 12,"宋体");
        //关键时序图/业务逻辑图标题样式
        ParaStyle headerSeqStyle = new ParaStyle("000000", false, 12,"宋体");
        //关键时序图样式
        ParaStyle insertSeqStyle = new ParaStyle("000000", false, 12,"宋体");
        //本时序图流程步骤如下样式
        ParaStyle flowSeqStyle = new ParaStyle("000000", false, 12,"仿宋");
        //关键时序图 / 业务逻辑图段落内容样式
        ParaStyle paragraphSeqStyle = new ParaStyle("000000", false, 12,"宋体");
        //功能描述标题样式
        ParaStyle headerFunDescStyle = new ParaStyle("000000", false, 12,"宋体");
        //功能描述内容样式
        ParaStyle paragraphFunDescStyle = new ParaStyle("000000", false, 12,"微软雅黑");


        // 声明一个 ParaStyle 类型的数组变量
        ParaStyle[] paraStylesArray ;
        // 为数组分配内存，这里数组长度为 7
        paraStylesArray = new ParaStyle[7];

        // 创建 ParaStyle 对象并赋值给数组元素
        paraStylesArray[0] = funProStyle;
        paraStylesArray[1] = headerSeqStyle;
        paraStylesArray[2] = insertSeqStyle;
        paraStylesArray[3] = flowSeqStyle;
        paraStylesArray[4] = paragraphSeqStyle;
        paraStylesArray[5] = headerFunDescStyle;
        paraStylesArray[6] = paragraphFunDescStyle;


        try (FileInputStream excelFile = new FileInputStream(excelFilePath);
             Workbook workbook = new XSSFWorkbook(excelFile);
             XWPFDocument document = new XWPFDocument()) {

            Sheet sheet = workbook.getSheetAt(2); // 获取 Excel 的第三个工作表
//            XWPFParagraph paragraph = document.createParagraph();
//            XWPFRun run = paragraph.createRun();

            // 从第 5 行开始遍历（行索引从 0 开始，所以第 5 行的索引是 4）
            for (int rowIndex = 4; rowIndex <= sheet.getLastRowNum(); rowIndex++) {
                Row row = sheet.getRow(rowIndex);
                if (row == null) {
                    System.out.println("Row " + rowIndex + " is null.");
                    continue;
                }
                //客户需求信息（第一列）
//                Cell cell_cust_need = row.getCell(0);
                //一级模块信息（第二列）
                Cell cell_one = row.getCell(1);
                //二级模块信息（第三列）
                Cell cell_two = row.getCell(2);
                //三级模块信息（第四列）
                Cell cell_three = row.getCell(3);
                //功能用户信息（第五列）
//                Cell cell_use = row.getCell(4);
                //触发事件信息（第六列）
//                Cell cell_touch_eve = row.getCell(5);
                //功能过程信息（第七列）
                Cell cell_fun_pro = row.getCell(6);
                //子过程描述信息（第八列）
//                Cell cell_sub_fun_desc = row.getCell(7);
                //数据移动类型信息（第九列）
//                Cell cell_data_move_type = row.getCell(8);
                //数据组信息（第十列）
//                Cell cell_data_array = row.getCell(9);
                //数据属性信息（第十一列）
//                Cell cell_data_attr = row.getCell(10);

                //客户需求信息写入文档
//                if (cell_cust_need == null || cell_cust_need.getCellType() == CellType.BLANK) {
//                    System.out.println("Row " + rowIndex + ", Column " + 0 + " is empty.");
//                } else {
//                    switch (cell_cust_need.getCellType()) {
//                        case STRING:
//                            System.out.println("Row " + rowIndex + ", Column " + 0 + ": " + cell_cust_need.getStringCellValue());
//                            break;
//                        case NUMERIC:
//                            if (DateUtil.isCellDateFormatted(cell_cust_need)) {
//                                System.out.println("Row " + rowIndex + ", Column " + 0 + ": " + cell_cust_need.getDateCellValue());
//                            } else {
//                                System.out.println("Row " + rowIndex + ", Column " + 0 + ": " + cell_cust_need.getNumericCellValue());
//                            }
//                            break;
//                        case BOOLEAN:
//                            System.out.println("Row " + rowIndex + ", Column " + 0 + ": " + cell_cust_need.getBooleanCellValue());
//                            break;
//                        default:
//                            System.out.println("Row " + rowIndex + ", Column " + 0 + ": Cell with other type.");
//                    }
//                }

                if (cell_one != null && cell_one.getCellType() != CellType.BLANK) {
                    // 单元格不为空且不是空白类型，进行后续处理
                    //System.out.println("Row " + row.getRowNum() + ", Column " + cell.getColumnIndex() + " is not blank.");
                    // 一级模块写入Word文档
                    headerOne(document,cell_one,rowIndex,1,oneStyle);
                    // 二级模块写入Word文档
                    headerTwo(document,cell_two,rowIndex,2,twoStyle);
                    //三级模块写入Word文档
                    headerThree(document,cell_three,rowIndex,3,threeStyle);
                    // 功能过程写入Word文档
                    headerFunPro(sheet, document,cell_fun_pro,rowIndex,4,paraStylesArray);
                } else if (cell_two != null && cell_two.getCellType() != CellType.BLANK) {
                    // 二级模块写入Word文档
                    headerTwo(document,cell_two,rowIndex,2,twoStyle);
                    //三级模块写入Word文档
                    headerThree(document,cell_three,rowIndex,3,threeStyle);
                    // 功能过程写入Word文档
                    headerFunPro(sheet, document,cell_fun_pro,rowIndex,4,paraStylesArray);
                } else if (cell_three != null && cell_three.getCellType() != CellType.BLANK) {
                    //三级模块写入Word文档
                    headerThree(document,cell_three,rowIndex,3,threeStyle);
                    // 功能过程写入Word文档
                    headerFunPro(sheet, document,cell_fun_pro,rowIndex,4,paraStylesArray);
                } else if (cell_fun_pro != null && cell_fun_pro.getCellType() != CellType.BLANK) {
                    // 功能过程写入Word文档
                    headerFunPro(sheet, document,cell_fun_pro,rowIndex,4,paraStylesArray);
                }else {
                    System.out.println("Row " + row.getRowNum() + ", Column " + (cell_fun_pro != null ? cell_fun_pro.getColumnIndex() : "unknown") + " is blank.");
                }
            }
            try (FileOutputStream out = new FileOutputStream(wordFilePath)) {
                document.write(out);
            }
        } catch (IOException e) {
            e.printStackTrace();
        }
    }

    //一级模块信息写入Word文档
    public static void headerOne(XWPFDocument document,Cell cell, int row,int column, ParaStyle parastyle){
        XWPFParagraph paragraph = document.createParagraph();
        XWPFRun run = paragraph.createRun();
        int size = parastyle.getSize();
        boolean bold = parastyle.isBold();
        String color = parastyle.getColor();
        String fontFamily = parastyle.getFontFamily();
        switch (cell.getCellType()) {
            case STRING:
                System.out.println("Row " + row + ", Column " + column + ": " + cell.getStringCellValue());
                run.setText(cell.getStringCellValue());
                run.setFontSize(size);
                run.setBold(bold);
                run.setColor(color);
                run.setFontFamily(fontFamily);
                break;
            case NUMERIC:
                if (DateUtil.isCellDateFormatted(cell)) {
                    System.out.println("Row " + row + ", Column " + column + ": " + cell.getDateCellValue());
                    run.setText(cell.getDateCellValue().toString());
                    run.setFontSize(size);
                    run.setBold(bold);
                    run.setColor(color);
                    run.setFontFamily(fontFamily);
                } else {
                    System.out.println("Row " + row + ", Column " + column + ": " + cell.getNumericCellValue());
                    run.setText(String.valueOf(cell.getNumericCellValue()));
                    run.setFontSize(size);
                    run.setBold(bold);
                    run.setColor(color);
                    run.setFontFamily(fontFamily);
                }
                break;
            case BOOLEAN:
                System.out.println("Row " + row + ", Column " + column + ": " + cell.getBooleanCellValue());
                run.setText(String.valueOf(cell.getBooleanCellValue()));
                run.setFontSize(size);
                run.setBold(bold);
                run.setColor(color);
                run.setFontFamily(fontFamily);
                break;
            default:
                System.out.println("Row " + row + ", Column " + column + ": Cell with other type.");
        }
        run.addBreak(); // 每个单元格内容后添加换行符
    }

    //二级模块信息写入Word文档
    public static void headerTwo(XWPFDocument document,Cell cell, int row,int column, ParaStyle parastyle){
        XWPFParagraph paragraph = document.createParagraph();
        XWPFRun run = paragraph.createRun();
        int size = parastyle.getSize();
        boolean bold = parastyle.isBold();
        String color = parastyle.getColor();
        String fontFamily = parastyle.getFontFamily();
        switch (cell.getCellType()) {
            case STRING:
                System.out.println("Row " + row + ", Column " + column + ": " + cell.getStringCellValue());
                run.setText(cell.getStringCellValue());
                run.setFontSize(size);
                run.setBold(bold);
                run.setColor(color);
                run.setFontFamily(fontFamily);
                break;
            case NUMERIC:
                if (DateUtil.isCellDateFormatted(cell)) {
                    System.out.println("Row " + row + ", Column " + column + ": " + cell.getDateCellValue());
                    run.setText(cell.getDateCellValue().toString());
                    run.setFontSize(size);
                    run.setBold(bold);
                    run.setColor(color);
                    run.setFontFamily(fontFamily);
                } else {
                    System.out.println("Row " + row + ", Column " + column + ": " + cell.getNumericCellValue());
                    run.setText(String.valueOf(cell.getNumericCellValue()));
                    run.setFontSize(size);
                    run.setBold(bold);
                    run.setColor(color);
                    run.setFontFamily(fontFamily);
                }
                break;
            case BOOLEAN:
                System.out.println("Row " + row + ", Column " + column + ": " + cell.getBooleanCellValue());
                run.setText(String.valueOf(cell.getBooleanCellValue()));
                run.setFontSize(size);
                run.setBold(bold);
                run.setColor(color);
                run.setFontFamily(fontFamily);
                break;
            default:
                System.out.println("Row " + row + ", Column " + column + ": Cell with other type.");
        }
        run.addBreak(); // 每个单元格内容后添加换行符
    }

    //三级模块信息写入Word文档
    public static void headerThree(XWPFDocument document,Cell cell, int row,int column, ParaStyle parastyle){
        XWPFParagraph paragraph = document.createParagraph();
        XWPFRun run = paragraph.createRun();
        int size = parastyle.getSize();
        boolean bold = parastyle.isBold();
        String color = parastyle.getColor();
        String fontFamily = parastyle.getFontFamily();
        switch (cell.getCellType()) {
            case STRING:
                System.out.println("Row " + row + ", Column " + column + ": " + cell.getStringCellValue());
                run.setText(cell.getStringCellValue());
                run.setFontSize(size);
                run.setBold(bold);
                run.setColor(color);
                run.setFontFamily(fontFamily);
                break;
            case NUMERIC:
                if (DateUtil.isCellDateFormatted(cell)) {
                    System.out.println("Row " + row + ", Column " + column + ": " + cell.getDateCellValue());
                    run.setText(cell.getDateCellValue().toString());
                    run.setFontSize(size);
                    run.setBold(bold);
                    run.setColor(color);
                    run.setFontFamily(fontFamily);
                } else {
                    System.out.println("Row " + row + ", Column " + column + ": " + cell.getNumericCellValue());
                    run.setText(String.valueOf(cell.getNumericCellValue()));
                    run.setFontSize(size);
                    run.setBold(bold);
                    run.setColor(color);
                    run.setFontFamily(fontFamily);
                }
                break;
            case BOOLEAN:
                System.out.println("Row " + row + ", Column " + column + ": " + cell.getBooleanCellValue());
                run.setText(String.valueOf(cell.getBooleanCellValue()));
                run.setFontSize(size);
                run.setBold(bold);
                run.setColor(color);
                run.setFontFamily(fontFamily);
                break;
            default:
                System.out.println("Row " + row + ", Column " + column + ": Cell with other type.");
        }
        run.addBreak(); // 每个单元格内容后添加换行符
    }

    //功能过程写入Word文档
    public static void headerFunPro(Sheet sheet,XWPFDocument document,Cell cell, int row,int column, ParaStyle[] paraStylesArray ){
        XWPFParagraph paragraph = document.createParagraph();
        XWPFRun run = paragraph.createRun();
        int size = paraStylesArray[0].getSize();
        boolean bold = paraStylesArray[0].isBold();
        String color = paraStylesArray[0].getColor();
        String fontFamily = paraStylesArray[0].getFontFamily();
        switch (cell.getCellType()) {
            case STRING:
                System.out.println("Row " + row + ", Column " + column + ": " + cell.getStringCellValue());
                run.setText(cell.getStringCellValue() + "(新增)");
                run.setFontSize(size);
                run.setBold(bold);
                run.setColor(color);
                run.setFontFamily(fontFamily);
                break;
            case NUMERIC:
                if (DateUtil.isCellDateFormatted(cell)) {
                    System.out.println("Row " + row + ", Column " + column + ": " + cell.getDateCellValue());
                    run.setText(cell.getDateCellValue().toString() + "(新增)");
                    run.setFontSize(size);
                    run.setBold(bold);
                    run.setColor(color);
                    run.setFontFamily(fontFamily);
                } else {
                    System.out.println("Row " + row + ", Column " + column + ": " + cell.getNumericCellValue());
                    run.setText(String.valueOf(cell.getNumericCellValue()) + "(新增)");
                    run.setFontSize(size);
                    run.setBold(bold);
                    run.setColor(color);
                    run.setFontFamily(fontFamily);
                }
                break;
            case BOOLEAN:
                System.out.println("Row " + row + ", Column " + column + ": " + cell.getBooleanCellValue());
                run.setText(String.valueOf(cell.getBooleanCellValue()) + "(新增)");
                run.setFontSize(size);
                run.setBold(bold);
                run.setColor(color);
                run.setFontFamily(fontFamily);
                break;
            default:
                System.out.println("Row " + row + ", Column " + column + ": Cell with other type.");
        }
        run.addBreak(); // 每个单元格内容后添加换行符
        //关键时序图/业务逻辑图标题写入Word文档
        headerSeq(document,paraStylesArray[1]);
//        run.addBreak(); // 每个单元格内容后添加换行符
        //关键时序图插入Word文档
//        insertSeq(sheet, document,cell,paraStylesArray[2]);
        insertSeq(sheet, document,cell);
//        run.addBreak(); // 每个单元格内容后添加换行符
        //本时序图流程步骤如下写入Word文档
        flowSeq(document,paraStylesArray[3]);
//        run.addBreak(); // 每个单元格内容后添加换行符
        //关键时序图 / 业务逻辑图段落内容写入Word文档
        paragraphSeq(sheet, document,cell,paraStylesArray[4]);
//        run.addBreak(); // 每个单元格内容后添加换行符
        //功能描述标题写入Word文档
        headerFunDesc(document,paraStylesArray[5]);
//        run.addBreak(); // 每个单元格内容后添加换行符
        //功能描述内容写入Word文档
        paragraphFunDesc(sheet, document,cell,paraStylesArray[6]);
//        run.addBreak(); // 每个单元格内容后添加换行符
    }

    //关键时序图/业务逻辑图标题写入Word文档
    public static void headerSeq(XWPFDocument document, ParaStyle parastyle){
        XWPFParagraph paragraph = document.createParagraph();
        XWPFRun run = paragraph.createRun();
        int size = parastyle.getSize();
        boolean bold = parastyle.isBold();
        String color = parastyle.getColor();
        String fontFamily = parastyle.getFontFamily();
        run.setText("关键时序图/业务逻辑图");
        run.setFontSize(size);
        run.setBold(bold);
        run.setColor(color);
        run.setFontFamily(fontFamily);
        run.addBreak(); // 每个单元格内容后添加换行符
    }

    //关键时序图插入Word文档
    public static void insertSeq(Sheet sheet,XWPFDocument document,Cell cell){
        XWPFParagraph paragraph = document.createParagraph();
        XWPFRun run = paragraph.createRun();
//        int size = parastyle.getSize();
//        boolean bold = parastyle.isBold();
//        String color = parastyle.getColor();
//        String fontFamily = parastyle.getFontFamily();
//        String para_seq_texts ="";
        String  name;
        String originalString = cell.getStringCellValue();
        boolean hasSlash = originalString.contains("/");
        if (hasSlash) {
            System.out.println("原始字符串: " + originalString);
            name = originalString.replaceAll("/", "");
            System.out.println("删除 / 后的字符串: " + name);
        } else {
            name = originalString;
            System.out.println("字符串中不包含 /");
        }

        //时序图流程步骤获取
        int cellRow = cell.getRowIndex(); //功能过程的行号
        int cellCol = cell.getColumnIndex(); //功能过程的列号
        // 获取所有合并单元格的区域信息
        int numMergedRegions = sheet.getNumMergedRegions();
        for (int i = 0; i < numMergedRegions; i++) {
            CellRangeAddress mergedRegion = sheet.getMergedRegion(i);
            //合并单元格最小行号
            int firstRow = mergedRegion.getFirstRow();
            //合并单元格最大行号
            int lastRow = mergedRegion.getLastRow();
            //合并单元格最小列号
            int firstCol = mergedRegion.getFirstColumn();
            //合并单元格最列号
//            int lastCol = mergedRegion.getLastColumn();
//          int nextCol = firstCol + 1;

            if (cellRow == firstRow && cellCol == firstCol){
                // 在循环中使用 StringBuilder 进行拼接
                StringBuilder loopSb = new StringBuilder();
                for (int j = firstRow; j <= lastRow; j++){
                    //子过程描述信息（第八列）
                    Cell cell_sub_fun_desc = sheet.getRow(j).getCell(7);
                    //数据属性信息（第十一列）
//                    Cell cell_data_attr = sheet.getRow(j).getCell(10);
                    //时序图流程步骤拼接
//                    String para_seq_text = (j - firstRow + 1)+ "、" + cell_sub_fun_desc.getStringCellValue();

                    if(j == firstRow){
                        String seq_diag = "用户 -> A: "+cell_sub_fun_desc.getStringCellValue()+"\n";
                        loopSb.append(seq_diag);
                    }else if(j == lastRow){
                        String seq_diag = "A --> 用户: "+cell_sub_fun_desc.getStringCellValue()+"\n";
                        loopSb.append(seq_diag);
                    }else{
                        String seq_diag = "A -> B: "+cell_sub_fun_desc.getStringCellValue()+"\n" + "B --> A: 返回结果\n";
                        loopSb.append(seq_diag);
                    }
                }
                String seq_diags = loopSb.toString();
                String source = "@startuml\n" +
                        "' 设置全局样式\n" +
                        "skinparam sequence {\n" +
                        "    MessageAlign center\n" +
                        "    MessageFontSize 14\n" +
                        "    ParticipantFontSize 16\n" +
                        "    ParticipantFontColor #000000\n" +
                        "}\n" +
                        "participant 用户\n" +
                        "participant \"前台处理页面\" as A\n" +
                        "participant \"业务处理模块\" as B\n" +
                        seq_diags +
                        "@enduml";
                sequenceDiagramGenerator(source,name);

            }
        }
        String imagePath = "png/"+name+".png"; // 图片的路径
        try (FileInputStream inputStream = new FileInputStream(imagePath)) {
            // 将图片添加到运行块
            run.addPicture(inputStream, XWPFDocument.PICTURE_TYPE_PNG, imagePath, Units.toEMU(400), Units.toEMU(200));
        } catch (FileNotFoundException e) {
            throw new RuntimeException(e);
        } catch (IOException e) {
            throw new RuntimeException(e);
        } catch (InvalidFormatException e) {
            throw new RuntimeException(e);
        }
        run.addBreak(); // 每个单元格内容后添加换行符
    }

    //本时序图流程步骤如下写入Word文档
    public static void flowSeq(XWPFDocument document, ParaStyle parastyle){
        XWPFParagraph paragraph = document.createParagraph();
        XWPFRun run = paragraph.createRun();
        int size = parastyle.getSize();
        boolean bold = parastyle.isBold();
        String color = parastyle.getColor();
        String fontFamily = parastyle.getFontFamily();
        run.setText("本时序图流程步骤如下：");
        run.setFontSize(size);
        run.setBold(bold);
        run.setColor(color);
        run.setFontFamily(fontFamily);
        run.addBreak(); // 每个单元格内容后添加换行符
    }

    //关键时序图/业务逻辑图段落内容写入Word文档
    public static void paragraphSeq(Sheet sheet,XWPFDocument document,Cell cell, ParaStyle parastyle){
        XWPFParagraph paragraph = document.createParagraph();
        XWPFRun run = paragraph.createRun();
        int size = parastyle.getSize();
        boolean bold = parastyle.isBold();
        String color = parastyle.getColor();
        String fontFamily = parastyle.getFontFamily();
        //时序图流程步骤拼接
        int cellRow = cell.getRowIndex(); //功能过程的行号
        int cellCol = cell.getColumnIndex(); //功能过程的列号
        // 获取所有合并单元格的区域信息
        int numMergedRegions = sheet.getNumMergedRegions();
        for (int i = 0; i < numMergedRegions; i++) {
            CellRangeAddress mergedRegion = sheet.getMergedRegion(i);
            //合并单元格最小行号
            int firstRow = mergedRegion.getFirstRow();
            //合并单元格最大行号
            int lastRow = mergedRegion.getLastRow();
            //合并单元格最小列号
            int firstCol = mergedRegion.getFirstColumn();
            //合并单元格最列号
//            int lastCol = mergedRegion.getLastColumn();
//            int nextCol = firstCol + 1;

            if (cellRow == firstRow && cellCol == firstCol){

                // 在循环中使用 StringBuilder 进行拼接
//                StringBuilder loopSb = new StringBuilder();

                for (int j = firstRow; j <= lastRow; j++){
                    //子过程描述信息（第八列）
                    Cell cell_sub_fun_desc = sheet.getRow(j).getCell(7);
                    //数据属性信息（第十一列）
                    Cell cell_data_attr = sheet.getRow(j).getCell(10);

                    //时序图流程步骤拼接
                    String para_seq_text = (j - firstRow + 1)+ "、" + cell_sub_fun_desc.getStringCellValue() + "(数据字段:" + cell_data_attr.getStringCellValue() + ")。";
                    run.setText(para_seq_text);
                    run.setFontSize(size);
                    run.setBold(bold);
                    run.setColor(color);
                    run.setFontFamily(fontFamily);
                    run.addBreak(); // 每个单元格内容后添加换行符
                }
            }
        }
    }

    //功能描述标题写入Word文档
    public static void headerFunDesc(XWPFDocument document, ParaStyle parastyle){
        XWPFParagraph paragraph = document.createParagraph();
        XWPFRun run = paragraph.createRun();
        int size = parastyle.getSize();
        boolean bold = parastyle.isBold();
        String color = parastyle.getColor();
        String fontFamily = parastyle.getFontFamily();
        run.setText("功能描述");
        run.setFontSize(size);
        run.setBold(bold);
        run.setColor(color);
        run.setFontFamily(fontFamily);
        run.addBreak(); // 每个单元格内容后添加换行符
    }

    //功能描述内容写入Word文档
    public static void paragraphFunDesc(Sheet sheet,XWPFDocument document,Cell cell, ParaStyle parastyle){
        XWPFParagraph paragraph = document.createParagraph();
        XWPFRun run = paragraph.createRun();
        int size = parastyle.getSize();
        boolean bold = parastyle.isBold();
        String color = parastyle.getColor();
        String fontFamily = parastyle.getFontFamily();
        String para_desc_texts ="";
        //功能描述内容拼接
        int cellRow = cell.getRowIndex(); //功能过程的行号
        int cellCol = cell.getColumnIndex(); //功能过程的列号
        // 获取所有合并单元格的区域信息
        int numMergedRegions = sheet.getNumMergedRegions();
        for (int i = 0; i < numMergedRegions; i++) {
            CellRangeAddress mergedRegion = sheet.getMergedRegion(i);
            //合并单元格最小行号
            int firstRow = mergedRegion.getFirstRow();
            //合并单元格最大行号
            int lastRow = mergedRegion.getLastRow();
            //合并单元格最小列号
            int firstCol = mergedRegion.getFirstColumn();
            //合并单元格最列号
//            int lastCol = mergedRegion.getLastColumn();
//            int nextCol = firstCol + 1;

            if (cellRow == firstRow && cellCol == firstCol){

                // 在循环中使用 StringBuilder 进行拼接
                StringBuilder loopSb = new StringBuilder();

                for (int j = firstRow; j <= lastRow; j++){
                    //子过程描述信息（第八列）
//                    Cell cell_sub_fun_desc = sheet.getRow(j).getCell(7);
                    //数据属性信息（第十一列）
//                    Cell cell_data_attr = sheet.getRow(j).getCell(10);
                    //数据组信息（第十列）
                    Cell cell_data_array = sheet.getRow(j).getCell(9);
                    String para_desc_text;
                    if(j !=lastRow){
                        //数据组信息拼接
                        para_desc_text = cell_data_array.getStringCellValue()+",";
                    }else {
                        para_desc_text = cell_data_array.getStringCellValue();
                    }
//                    System.out.println(para_desc_text);
                    loopSb.append(para_desc_text);
                }
                para_desc_texts = loopSb.toString();
//                System.out.println("----------------------------------------");
//                System.out.println(para_desc_texts);
            }
        }
        run.setText("      当坐席访问家庭业务支撑系统时，系统实现了新增"+cell.getStringCellValue()+"的功能。本次改动涉及到"+para_desc_texts+"等数据组的逻辑处理，实现家庭业务支撑系统受理服务能力研发 -"+cell.getStringCellValue()+"的功能建设。");
        run.setFontSize(size);
        run.setBold(bold);
        run.setColor(color);
        run.setFontFamily(fontFamily);
        run.addBreak(); // 每个单元格内容后添加换行符
    }

    //生成时序图
    public static void sequenceDiagramGenerator(String source ,String name){
        // 创建一个 SourceStringReader 对象
        SourceStringReader reader = new SourceStringReader(source);
        String folderPath = "png"; // 可根据实际情况修改
        // 定义输出文件的路径和名称
        File outputFile = new File(folderPath,name+".png");
//        File outputFile = new File(name+".png");
        try (FileOutputStream fos = new FileOutputStream(outputFile)) {
            // 生成时序图
            reader.outputImage(fos, new FileFormatOption(FileFormat.PNG));
        } catch (IOException e) {
            e.printStackTrace();
        }
    }

}



