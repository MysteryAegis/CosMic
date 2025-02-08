package org.example;

import java.io.File;

public class CheckFilePermissions {
    public static void main(String[] args) {
        String filePath = "/png/sequenceDiagram.png";
        File file = new File(filePath);
        if (file.exists()) {
            if (file.canRead()) {
                System.out.println("有读取权限");
            } else {
                System.out.println("没有读取权限");
            }
            if (file.canWrite()) {
                System.out.println("有写入权限");
            } else {
                System.out.println("没有写入权限");
            }
            System.out.println(filePath);
        }
    }
}