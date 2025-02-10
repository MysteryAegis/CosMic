//package org.cosmic;
//
//import net.sourceforge.plantuml.FileFormat;
//import net.sourceforge.plantuml.FileFormatOption;
//import net.sourceforge.plantuml.SourceStringReader;
//import java.io.File;
//import java.io.FileOutputStream;
//import java.io.IOException;
//
//public class SequenceDiagramGenerator {
//    public static void main(String[] args) {
//        String source = "@startuml\n" +
//                "' 设置全局样式\n" +
//                "skinparam sequence {\n" +
//                "    ArrowColor DeepSkyBlue\n" +
//                "    ArrowHeadColor Purple\n" +
//                "    ArrowDotted true\n" +
//                "    ArrowFontSize 16\n" +
//                "    ArrowFontColor #000000\n" +
//                "    BackgroundColor #EEEEEE\n" +
//                "    LifeLineBorderColor DeepSkyBlue\n" +
//                "    LifeLineBackgroundColor #EEEEEE\n" +
//                "    MessageSeparation 20\n" +
//                "    MessageAlign center\n" +
//                "    MessageFontName 'Courier New'\n" +
//                "    MessageFontSize 14\n" +
//                "    NoteBackgroundColor LightGreen\n" +
//                "    NoteBorderColor DarkGreenNoteBackgroundColor LightGreen\n" +
//                "    NoteBorderColor DarkGreen\n" +
//                "    NoteFontName 'Courier New'\n" +
//                "    NoteFontSize 12\n" +
//                "    NoteFontColor Navy\n" +
//                "    ParticipantBorderColor DeepSkyBlue\n" +
//                "    ParticipantBorderThickness 3\n" +
//                "    ParticipantRoundCorner 10\n" +
//                "    ParticipantBackgroundColor DodgerBlue\n" +
//                "    ParticipantFontName Impact\n" +
//                "    ParticipantFontSize 16\n" +
//                "    ParticipantFontColor #000000\n" +
//                "    ActorBorderColor DeepSkyBlue\n" +
//                "    ActorBackgroundColor DodgerBlue\n" +
//                "    ActorFontName Impact\n" +
//                "    ActorFontSize 17\n" +
//                "    ActorFontColor #EEEEEE\n" +
//                "}\n" +
//                "skinparam titleFontName Verdana\n" +
//                "skinparam titleFontSize 20\n" +
//                "skinparam titleFontColor RoyalBlue\n" +
//                "skinparam TitleBackgroundColor Gold\n" +
//                "participant User\n" +
//                "participant \"First Class\" as A\n" +
//                "participant \"Second Class\" as B\n" +
//                "User -> A: DoSomething()\n" +
//                "A -> B: RequestSomething()\n" +
//                "B --> A: ResponseSomething()\n" +
//                "A --> User: ReturnResult()\n" +
//                "@enduml";
//
//        // 创建一个 SourceStringReader 对象
//        SourceStringReader reader = new SourceStringReader(source);
//
//        // 定义输出文件的路径和名称
//        File outputFile = new File("sequenceDiagram.png");
//
//        try (FileOutputStream fos = new FileOutputStream(outputFile)) {
//            // 生成时序图
//            reader.outputImage(fos, new FileFormatOption(FileFormat.PNG));
//        } catch (IOException e) {
//            e.printStackTrace();
//        }
//    }
//}
