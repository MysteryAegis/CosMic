package org.example;

import java.io.File;

public class CheckFileExists {
    public static void main(String[] args) {
        String filePath = "png/sequenceDiagram.png";
        File file = new File(filePath);
        if (file.exists()) {
            System.out.println("文件存在");
            // 进行文件操作
        } else {
            System.out.println("文件不存在");
            File parentDir = file.getParentFile();
            if (!parentDir.exists()) {
                if (parentDir.mkdirs()) {
                    System.out.println("目录创建成功");
                } else {
                    System.out.println("目录创建失败");
                }
            }
        }
    }
}
