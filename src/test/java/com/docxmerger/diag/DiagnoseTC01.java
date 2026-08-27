package com.docxmerger.diag;
import com.docxmerger.TestFiles;

import com.docxmerger.merger.MergeExecutor;
import com.docxmerger.model.MergePlan;
import com.docxmerger.model.MergeRule;

import java.nio.file.Path;

public class DiagnoseTC01 {
    public static void main(String[] args) {
        try {
            System.out.println("=== TC01 诊断启动 ===");
            
            Path sourceFile = Path.of(TestFiles.DOC4);
            Path targetFile = Path.of(TestFiles.DOC3);
            Path outputFile = Path.of(TestFiles.output("TC01_child_h2_to_h1.docx").toString());
            
            System.out.println("源文件存在: " + java.nio.file.Files.exists(sourceFile));
            System.out.println("目标文件存在: " + java.nio.file.Files.exists(targetFile));
            System.out.println("输出目录存在: " + java.nio.file.Files.exists(outputFile.getParent()));
            
            MergePlan plan = new MergePlan();
            plan.setTargetFile(targetFile);
            plan.setOutputFile(outputFile);
            
            MergeRule rule = new MergeRule(sourceFile, "2.2", "3", MergeRule.InsertMode.CHILD);
            plan.addRule(rule);
            
            System.out.println("合并计划: " + plan);
            
            MergeExecutor.execute(plan);
            
            System.out.println("=== TC01 执行完成 ===");
            System.out.println("输出文件: " + outputFile);
            System.out.println("输出文件大小: " + java.nio.file.Files.size(outputFile) + " bytes");
        } catch (Exception e) {
            System.err.println("=== 执行异常 ===");
            e.printStackTrace();
        }
    }
}
