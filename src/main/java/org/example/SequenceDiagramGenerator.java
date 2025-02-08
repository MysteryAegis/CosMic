/*
package org.example;

import net.sourceforge.plantuml.FileFormat;
import net.sourceforge.plantuml.FileFormatOption;
import net.sourceforge.plantuml.SourceStringReader;
import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;

public class SequenceDiagramGenerator {
    public static void main(String[] args) {
        String source = "@startuml\n" +
                "actor User\n" +
                "participant \"First Class\" as A\n" +
                "participant \"Second Class\" as B\n" +
                "User -> A: DoSomething()\n" +
                "A -> B: RequestSomething()\n" +
                "B --> A: ResponseSomething()\n" +
                "A --> User: ReturnResult()\n" +
                "@enduml";

        // 创建一个 SourceStringReader 对象
        SourceStringReader reader = new SourceStringReader(source);

        // 定义输出文件的路径和名称
        File outputFile = new File("sequenceDiagram.png");

        try (FileOutputStream fos = new FileOutputStream(outputFile)) {
            // 生成时序图
            reader.outputImage(fos, new FileFormatOption(FileFormat.PNG));
        } catch (IOException e) {
            e.printStackTrace();
        }
    }
}*/
