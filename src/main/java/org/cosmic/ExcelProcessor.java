package org.cosmic;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.*;
import java.time.ZoneId;
import java.time.format.DateTimeFormatter;
import java.util.*;
import java.time.LocalDate;

public class ExcelProcessor {
    public static void main(String[] args) {
        // 文档名称拼接
        String wordName = "2026-2026V3.0";
        // 定义输入和输出文件路径
        String inputFilePath = "cosinput/COSMIC基础数据表"+wordName+".xlsx"; // 输入的 Excel 文件路径
        String outputFilePath = "cosoutput/COSMIC工作量拆分表"+wordName+"（部分）.xlsx"; // 输出的 Excel 文件路径

        try {
            // 读取Excel文件
            List<List<String>> data = readExcel(inputFilePath);

            // 处理数据
            List<List<String>> processedData = processData(data);

            // 写入Excel文件
            writeExcel(processedData, outputFilePath);

            System.out.println("处理完成，输出文件: " + outputFilePath);
        } catch (IOException e) {
            System.err.println("处理Excel文件时出错: " + e.getMessage());
            e.printStackTrace();
        }
    }

    /**
     * 读取Excel文件内容
     */
    public static List<List<String>> readExcel(String filePath) throws IOException {
        List<List<String>> data = new ArrayList<>();

        try (InputStream inputStream = new FileInputStream(filePath);
             Workbook workbook = new XSSFWorkbook(inputStream)) {

            Sheet sheet = workbook.getSheetAt(0); // 获取第一个工作表

            int lastRowNum = sheet.getLastRowNum();

            // 从第2行(index=1)开始遍历，跳过标题行
            for (int i = 1; i <= lastRowNum; i++) {
                Row row = sheet.getRow(i);
                if (row == null) continue; // 跳过空行

                List<String> rowData = new ArrayList<>();
                int lastCellNum = row.getLastCellNum();

                // 遍历单元格
                for (int j = 0; j < lastCellNum; j++) {
                    Cell cell = row.getCell(j);
                    String cellValue = getCellValueAsString(cell);
                    rowData.add(cellValue);
                }

                data.add(rowData);
            }
        }

        return data;
    }

    /**
     * 将单元格值转换为字符串
     */
    private static String getCellValueAsString(Cell cell) {
        if (cell == null) {
            return "";
        }
        switch (cell.getCellType()) {
            case STRING:
                return cell.getStringCellValue();
            case NUMERIC:
                if (DateUtil.isCellDateFormatted(cell)) {
                    // 使用 Java 8 的日期格式化（也可以用 SimpleDateFormat）
                    LocalDate date = cell.getDateCellValue().toInstant()
                            .atZone(ZoneId.systemDefault())
                            .toLocalDate();
                    return date.format(DateTimeFormatter.ISO_LOCAL_DATE);
                } else {
                    return String.valueOf((int) cell.getNumericCellValue());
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
     * 处理数据
     */
    public static List<List<String>> processData(List<List<String>> data) {
        List<List<String>> processedData = new ArrayList<>();

//        System.out.println("data:"+data);
        
        // 处理数据行
        for (int i = 0; i < data.size(); i++) {
            List<String> row = data.get(i);
//            System.out.println("row:"+row);
//            List<String> newRow = new ArrayList<>();
//            newRow.add(row.get(5));
            //针对拆分类型为“查询”的数据进行拆分
            if (row.get(5).equals("查询")){
                boolean replaced = replaceIfMatch(row, 4, "信息", "");
                System.out.println("替换结果: " + replaced);
                String[][] queryModel = {
                        {"##AAAA##", "##BBBB##", "##CCCC##", "##DDDD##", "发起者：普通话务员、业务专席\n接受者：家庭业务办理系统", "用户进行##EEEE##信息查询", "查询##EEEE##信息", "输入##EEEE##信息查询条件", "E", "##EEEE##信息查询条件", "", "##HHHH##"},
                        {"##AAAA##", "##BBBB##", "##CCCC##", "##DDDD##", "发起者：普通话务员、业务专席\n接受者：家庭业务办理系统", "用户进行##EEEE##信息查询", "查询##EEEE##信息", "系统读取##EEEE##信息", "R", "读取##EEEE##信息", "", "##HHHH##"},
                        {"##AAAA##", "##BBBB##", "##CCCC##", "##DDDD##", "发起者：普通话务员、业务专席\n接受者：家庭业务办理系统", "用户进行##EEEE##信息查询", "查询##EEEE##信息", "输出##EEEE##信息查询结果", "X", "##EEEE##信息结果", "", "##HHHH##"}
                };
//                List<List<String>> rowData = queryRow(row);
                List<List<String>> rowData = queryRow(row,queryModel);
                processedData = mergeByRows(Arrays.asList(processedData, rowData));
            } else if (row.get(5).equals("受理")) {
                //针对拆分类型为“受理”的数据进行拆分
                boolean replaced = replaceIfMatch(row, 4, "受理", "");
                System.out.println("替换结果: " + replaced);
                String[][] acceptModel = {
                        {"##AAAA##", "##BBBB##", "##CCCC##", "##DDDD##", "发起者：普通话务员、业务专席\n接受者：家庭业务办理系统", "用户进行##EEEE##受理", "##EEEE##受理", "输入##EEEE##受理条件", "E", "##EEEE##受理条件", "", "##HHHH##"},
                        {"##AAAA##", "##BBBB##", "##CCCC##", "##DDDD##", "发起者：普通话务员、业务专席\n接受者：家庭业务办理系统", "用户进行##EEEE##受理", "##EEEE##受理", "系统进行##EEEE##受理", "R", "##EEEE##受理信息", "", "##HHHH##"},
                        {"##AAAA##", "##BBBB##", "##CCCC##", "##DDDD##", "发起者：普通话务员、业务专席\n接受者：家庭业务办理系统", "用户进行##EEEE##受理", "##EEEE##受理", "存储##EEEE##受理相关信息", "W", "##EEEE##受理相关信息", "", "##HHHH##"},
                        {"##AAAA##", "##BBBB##", "##CCCC##", "##DDDD##", "发起者：普通话务员、业务专席\n接受者：家庭业务办理系统", "用户进行##EEEE##受理", "##EEEE##受理", "输出##EEEE##受理结果", "X", "##EEEE##受理结果信息", "", "##HHHH##"}
                };
//                List<List<String>> rowData = acceptRow(row);
                List<List<String>> rowData = acceptRow(row,acceptModel);
                processedData = mergeByRows(Arrays.asList(processedData, rowData));
            } else if (row.get(5).equals("配置")) {
                //针对拆分类型为“配置”的数据进行拆分
                boolean replaced = replaceIfMatch(row, 4, "配置", "");
                System.out.println("替换结果: " + replaced);
                String[][] configModel = {
                        {"##AAAA##", "##BBBB##", "##CCCC##", "##DDDD##", "发起者：普通话务员、业务专席\n接受者：家庭业务办理系统", "用户增加##EEEE##配置", "增加##EEEE##配置功能", "输入增加##EEEE##配置请求信息", "E", "增加##EEEE##配置查询条件", "", "##HHHH##"},
                        {"##AAAA##", "##BBBB##", "##CCCC##", "##DDDD##", "发起者：普通话务员、业务专席\n接受者：家庭业务办理系统", "用户增加##EEEE##配置", "增加##EEEE##配置功能", "增加##EEEE##配置信息", "W", "##EEEE##配置待增加信息", "", "##HHHH##"},
                        {"##AAAA##", "##BBBB##", "##CCCC##", "##DDDD##", "发起者：普通话务员、业务专席\n接受者：家庭业务办理系统", "用户删除##EEEE##配置", "删除##EEEE##配置功能", "输入删除##EEEE##配置请求信息", "E", "删除##EEEE##配置查询条件", "", "##HHHH##"},
                        {"##AAAA##", "##BBBB##", "##CCCC##", "##DDDD##", "发起者：普通话务员、业务专席\n接受者：家庭业务办理系统", "用户删除##EEEE##配置", "删除##EEEE##配置功能",  "删除##EEEE##配置信息", "W", "##EEEE##配置待删除信息", "", "##HHHH##"},
                        {"##AAAA##", "##BBBB##", "##CCCC##", "##DDDD##", "发起者：普通话务员、业务专席\n接受者：家庭业务办理系统", "用户修改##EEEE##配置", "修改##EEEE##配置功能", "输入修改##EEEE##配置请求信息", "E", "修改##EEEE##配置查询条件", "", "##HHHH##"},
                        {"##AAAA##", "##BBBB##", "##CCCC##", "##DDDD##", "发起者：普通话务员、业务专席\n接受者：家庭业务办理系统", "用户修改##EEEE##配置", "修改##EEEE##配置功能", "修改##EEEE##配置信息", "W", "##EEEE##配置待修改信息", "", "##HHHH##"},
                        {"##AAAA##", "##BBBB##", "##CCCC##", "##DDDD##", "发起者：普通话务员、业务专席\n接受者：家庭业务办理系统", "用户查询##EEEE##配置", "查询##EEEE##配置功能", "输入查询##EEEE##配置请求信息", "E", "查询##EEEE##配置查询条件", "", "##HHHH##"},
                        {"##AAAA##", "##BBBB##", "##CCCC##", "##DDDD##", "发起者：普通话务员、业务专席\n接受者：家庭业务办理系统", "用户查询##EEEE##配置", "查询##EEEE##配置功能", "系统读取##EEEE##配置信息", "R", "读取##EEEE##配置信息", "", "##HHHH##"},
                        {"##AAAA##", "##BBBB##", "##CCCC##", "##DDDD##", "发起者：普通话务员、业务专席\n接受者：家庭业务办理系统", "用户查询##EEEE##配置", "查询##EEEE##配置功能", "输出##EEEE##配置信息查询结果", "X", "##EEEE##配置信息查询结果", "", "##HHHH##"}
                };
//                List<List<String>> rowData = configRow(row);
                List<List<String>> rowData = configRow(row,configModel);
                processedData = mergeByRows(Arrays.asList(processedData, rowData));
            }else {
                processedData.add(row);
                System.out.println("未定义拆分类型"+row.get(5));
            }

//            System.out.println("processedData:"+processedData);
        }

        return processedData;
    }

    /**
     * 写入数据到Excel文件
     */
    public static void writeExcel(List<List<String>> data, String filePath) throws IOException {
        try (Workbook workbook = new XSSFWorkbook();
             FileOutputStream outputStream = new FileOutputStream(filePath)) {

            Sheet sheet = workbook.createSheet("处理结果");

            // 创建不同样式
            CellStyle headerStyle = createHeaderStyle(workbook);
            CellStyle contentStyle = createContentStyle(workbook);
            CellStyle numericStyle = createNumericStyle(workbook);
            CellStyle dateStyle = createDateStyle(workbook);
            CellStyle highlightStyle = createHighlightStyle(workbook);

            // 创建标题行
            Row headerRow = sheet.createRow(0);

            // 设置标题行内容
            String[] headers = {"客户需求", "一级模块", "二级模块", "三级模块", "功能用户", "触发事件", "功能过程", "子过程描述", "数据移动类型", "数据组", "数据属性", "负责人"};
            for (int i = 0; i < headers.length; i++) {
                Cell cell = headerRow.createCell(i);
                cell.setCellValue(headers[i]);
                cell.setCellStyle(headerStyle);
            }

            // 从第二行(index=1)开始写入数据
            for (int i = 0; i < data.size(); i++) {
                List<String> rowData = data.get(i);
                Row row = sheet.createRow(i + 1); // 注意：行索引+1

                for (int j = 0; j < rowData.size(); j++) {
                    Cell cell = row.createCell(j);
                    cell.setCellValue(rowData.get(j));
                    cell.setCellStyle(contentStyle);
                }

                // 自动调整列宽
                for (int j = 0; j < headers.length; j++) {
                    sheet.autoSizeColumn(j);
                }
            }

            workbook.write(outputStream);
        }
    }




    // 按行合并多个二维列表
    public static List<List<String>> mergeByRows(List<List<List<String>>> lists) {
        List<List<String>> result = new ArrayList<>();
        if (lists == null) return result;

        for (List<List<String>> list : lists) {
            if (list != null) {
                result.addAll(list); // 直接添加每个子列表的所有行
            }
        }
        return result;
    }


    // 创建标题样式
    private static CellStyle createHeaderStyle(Workbook workbook) {
        CellStyle style = workbook.createCellStyle();

        // 设置字体
        Font font = workbook.createFont();
        font.setFontName("微软雅黑");
        font.setFontHeightInPoints((short) 14);
        font.setBold(true);
//        font.setColor(IndexedColors.WHITE.getIndex());
        style.setFont(font);

        // 设置背景色
//        style.setFillForegroundColor(IndexedColors.DARK_BLUE.getIndex());
//        style.setFillPattern(FillPatternType.SOLID_FOREGROUND);

        // 设置对齐方式
        style.setAlignment(HorizontalAlignment.CENTER);
        style.setVerticalAlignment(VerticalAlignment.CENTER);

        // 设置边框
        style.setBorderTop(BorderStyle.THIN);
        style.setBorderBottom(BorderStyle.THIN);
        style.setBorderLeft(BorderStyle.THIN);
        style.setBorderRight(BorderStyle.THIN);

        return style;
    }

    // 创建内容样式
    private static CellStyle createContentStyle(Workbook workbook) {
        CellStyle style = workbook.createCellStyle();

        // 设置字体
        Font font = workbook.createFont();
        font.setFontName("微软雅黑");
        font.setFontHeightInPoints((short) 12);
//        font.setBold(true);
//        font.setColor(IndexedColors.WHITE.getIndex());
        style.setFont(font);

        // 设置背景色
//        style.setFillForegroundColor(IndexedColors.DARK_BLUE.getIndex());
//        style.setFillPattern(FillPatternType.SOLID_FOREGROUND);

        // 设置对齐方式
        style.setAlignment(HorizontalAlignment.CENTER);
        style.setVerticalAlignment(VerticalAlignment.CENTER);

        // 设置边框
        style.setBorderTop(BorderStyle.THIN);
        style.setBorderBottom(BorderStyle.THIN);
        style.setBorderLeft(BorderStyle.THIN);
        style.setBorderRight(BorderStyle.THIN);

        return style;
    }

    // 创建数字样式
    private static CellStyle createNumericStyle(Workbook workbook) {
        CellStyle style = workbook.createCellStyle();

        // 设置数字格式
        DataFormat format = workbook.createDataFormat();
        style.setDataFormat(format.getFormat("#,##0.00"));

        // 设置对齐方式
        style.setAlignment(HorizontalAlignment.RIGHT);

        return style;
    }

    // 创建日期样式
    private static CellStyle createDateStyle(Workbook workbook) {
        CellStyle style = workbook.createCellStyle();

        // 设置日期格式
        DataFormat format = workbook.createDataFormat();
        style.setDataFormat(format.getFormat("yyyy-mm-dd"));

        return style;
    }

    // 创建高亮样式
    private static CellStyle createHighlightStyle(Workbook workbook) {
        CellStyle style = workbook.createCellStyle();

        // 设置背景色
        style.setFillForegroundColor(IndexedColors.LIGHT_GREEN.getIndex());
        style.setFillPattern(FillPatternType.SOLID_FOREGROUND);

        // 设置字体
        Font font = workbook.createFont();
        font.setBold(true);
        style.setFont(font);

        return style;
    }


    /**
     * 针对拆分类型为“查询”的数据进行拆分
     */
    private static List<List<String>>  queryRow(List<String> row,String[][] queryModel) {
        List<List<String>> rowData = new ArrayList<>();
        //客户需求
        String custNeed = row.get(0);
        //一级模块
        String oneMod = row.get(1);
        //二级模块
        String twoMod = row.get(2);
        //三级模块
        String threeMod = row.get(3);
        //基础内容
        String baseCom = row.get(4);
        //拆分类型
//        String splitType = row.get(5);
        // 负责人
        String chargeMan = row.get(6);

        replaceInArray(queryModel, "##AAAA##", custNeed);
        replaceInArray(queryModel, "##BBBB##", oneMod);
        replaceInArray(queryModel, "##CCCC##", twoMod);
        replaceInArray(queryModel, "##DDDD##", threeMod);
        replaceInArray(queryModel, "##EEEE##", baseCom);
//        replaceInArray(queryModel, "##FFFF##", splitType);
        replaceInArray(queryModel, "##HHHH##", chargeMan);

//        System.out.println("queryModel:"+queryModel);

        rowData = optimizedConversion(queryModel);
        System.out.println("rowData:"+rowData);
//        List<List<String>> list = new ArrayList<>();
//        for (String[] str : queryModel) {
//            rowData.add(new ArrayList<>(Arrays.asList(str)));
//        }

        return rowData;
    }

    /**
     * 针对拆分类型为“受理”的数据进行拆分
     */
    private static List<List<String>>  acceptRow(List<String> row,String[][] acceptModel) {
        List<List<String>> rowData = new ArrayList<>();
        //客户需求
        String custNeed = row.get(0);
        //一级模块
        String oneMod = row.get(1);
        //二级模块
        String twoMod = row.get(2);
        //三级模块
        String threeMod = row.get(3);
        //基础内容
        String baseCom = row.get(4);
        //拆分类型
//        String splitType = row.get(5);
        // 负责人
        String chargeMan = row.get(6);

        replaceInArray(acceptModel, "##AAAA##", custNeed);
        replaceInArray(acceptModel, "##BBBB##", oneMod);
        replaceInArray(acceptModel, "##CCCC##", twoMod);
        replaceInArray(acceptModel, "##DDDD##", threeMod);
        replaceInArray(acceptModel, "##EEEE##", baseCom);
//        replaceInArray(acceptModel, "##FFFF##", splitType);
        replaceInArray(acceptModel, "##HHHH##", chargeMan);

//        System.out.println("acceptModel:"+queryModel);

        rowData = optimizedConversion(acceptModel);
        System.out.println("rowData:"+rowData);
//        List<List<String>> list = new ArrayList<>();
//        for (String[] str : acceptModel) {
//            rowData.add(new ArrayList<>(Arrays.asList(str)));
//        }

        return rowData;
    }

    /**
     * 针对拆分类型为“配置”的数据进行拆分
     */
    private static List<List<String>>  configRow(List<String> row,String[][] configModel) {
        List<List<String>> rowData = new ArrayList<>();
        //客户需求
        String custNeed = row.get(0);
        //一级模块
        String oneMod = row.get(1);
        //二级模块
        String twoMod = row.get(2);
        //三级模块
        String threeMod = row.get(3);
        //基础内容
        String baseCom = row.get(4);
        //拆分类型
//        String splitType = row.get(5);
        // 负责人
        String chargeMan = row.get(6);

        replaceInArray(configModel, "##AAAA##", custNeed);
        replaceInArray(configModel, "##BBBB##", oneMod);
        replaceInArray(configModel, "##CCCC##", twoMod);
        replaceInArray(configModel, "##DDDD##", threeMod);
        replaceInArray(configModel, "##EEEE##", baseCom);
//        replaceInArray(configModel, "##FFFF##", splitType);
        replaceInArray(configModel, "##HHHH##", chargeMan);

//        System.out.println("configModel:"+queryModel);

        rowData = optimizedConversion(configModel);
        System.out.println("rowData:"+rowData);
//        List<List<String>> list = new ArrayList<>();
//        for (String[] str : acceptModel) {
//            rowData.add(new ArrayList<>(Arrays.asList(str)));
//        }

        return rowData;
    }

    public static void replaceInArray(String[][] array, String oldStr, String newStr) {
        for (int i = 0; i < array.length; i++) {
            for (int j = 0; j < array[i].length; j++) {
                if (array[i][j] != null) {  // 避免NullPointerException
                    array[i][j] = array[i][j].replace(oldStr, newStr);
                }
            }
        }
    }

    public static List<List<String>> optimizedConversion(String[][] array) {
        if (array == null) return new ArrayList<>();

        List<List<String>> result = new ArrayList<>(array.length); // 预分配外层容量
        for (String[] row : array) {
            if (row == null) {
                result.add(new ArrayList<>());
                continue;
            }

            List<String> listRow = new ArrayList<>(row.length); // 预分配内层容量
            Collections.addAll(listRow, row); // 使用addAll批量添加
            result.add(listRow);
        }
        return result;
    }


    /**
     * 判断并替换固定位置字符串的最后两位汉字
     * @param list 原始列表
     * @param index 要处理的字符串索引
     * @param target 目标匹配内容（两位汉字）
     * @param replacement 替换内容
     * @return 是否成功替换
     */
    public static boolean replaceIfMatch(List<String> list, int index, String target, String replacement) {
        // 边界检查
        if (list == null || index < 0 || index >= list.size()) {
            return false;
        }

        String original = list.get(index);
        if (original == null || original.length() < 2) {
            return false;
        }

        // 获取最后两位字符
        String lastTwoChars = original.substring(original.length() - 2);

        // 判断是否全为汉字且等于目标内容
        if (isAllChinese(lastTwoChars) && lastTwoChars.equals(target)) {
            // 替换最后两位
            String replaced = original.substring(0, original.length() - 2) + replacement;
            list.set(index, replaced);
            return true;
        }
        return false;
    }

    /**
     * 判断字符串是否全部由汉字组成
     */
    private static boolean isAllChinese(String str) {
        if (str == null || str.isEmpty()) {
            return false;
        }
        for (char c : str.toCharArray()) {
            if (!isChineseCharacter(c)) {
                return false;
            }
        }
        return true;
    }

    /**
     * 判断字符是否为汉字（Unicode范围）
     */
    private static boolean isChineseCharacter(char c) {
        return c >= 0x4E00 && c <= 0x9FFF;
    }

}
