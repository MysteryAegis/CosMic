package org.example;

public class PrintWorkingDirectory {
    public static void main(String[] args) {
        String workingDir = System.getProperty("user.dir");
        System.out.println("当前工作目录: " + workingDir);
    }
}
