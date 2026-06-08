package com.example;

import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;
import java.math.BigDecimal;
import java.math.RoundingMode;
import java.net.URL;
import java.time.LocalDate;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.Collections;
import java.util.HashMap;
import java.util.Iterator;
import java.util.List;
import java.util.Map;
import java.util.stream.Collectors;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Row;

import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import cn.hutool.poi.excel.ExcelReader;
import cn.hutool.poi.excel.ExcelUtil;
import cn.hutool.poi.excel.ExcelWriter;

/**
 * 使用 EasyExcel 读写 Excel 文件的示例。
 * 读写均通过实体字段上的 {@link com.alibaba.excel.annotation.ExcelProperty} 注解驱动。
 */
public class ExcelMain {

    public static void main(String[] args) throws Exception {
        // 获取当前目录
        String currentDir = System.getProperty("user.dir");
        System.out.println("当前目录：" + currentDir);

        // 获取当前目录下所有的 Excel 文件名称
        List<String> excelFileNames = getAllExcelFileNames();
        System.out.println("当前目录下所有的 Excel 文件名称：" + excelFileNames);

        // 筛选以 含单价采购未交 开头
        String baseFile = excelFileNames.stream()
                .filter(name -> name.startsWith("含单价采购未交"))
                .findFirst()
                .orElse(null);
        System.out.println("含单价采购未交:" + baseFile);

        for (String file : excelFileNames) {
            if (file.equals(baseFile)) {
                continue;
            }
            String tab = file.split("\\.")[0];
            System.out.println(tab);
            // 1. 获取 ExcelReader（文件路径）
            ExcelReader baseReader = ExcelUtil.getReader(currentDir + "\\" + baseFile, tab);
            ExcelReader fileReader = ExcelUtil.getReader(currentDir + "\\" + file);
            // 写出
            ExcelWriter writer = ExcelUtil.getWriter(currentDir + "\\" + baseFile);
            writer.setSheet(tab);   
            System.out.println("===========================================");

            switch (tab) {
                case "达尔":
                    List<DaerOrder> oldDaerOrders = baseReader.readAll(DaerOrder.class);
                    List<Daer> newDaers = fileReader.readAll(Daer.class);
                    newDaers.forEach(newDaer -> newDaer.setUnfinishedQuantity(newDaer.getUnfinishedQuantity().divide(BigDecimal.valueOf(1000), RoundingMode.HALF_UP)));
  
                    List<LocalDate> deliveryDates = handleDeliveryDate(new ArrayList<>(oldDaerOrders), new ArrayList<>(newDaers));
                    for (int i = 0; i < oldDaerOrders.size(); i++) {
                        oldDaerOrders.get(i).setLatestDeliveryDate(deliveryDates.get(i));
                    }
                    writer.write(oldDaerOrders, true);
                    break;
                case "强茂":
                    List<QiangMaoOrder> oldQiangMaoOrders = baseReader.readAll(QiangMaoOrder.class);
                    List<QiangMao> newQiangMaoDaers = fileReader.readAll(QiangMao.class);
                    deliveryDates = handleDeliveryDate(new ArrayList<>(oldQiangMaoOrders), new ArrayList<>(newQiangMaoDaers));
                    for (int i = 0; i < oldQiangMaoOrders.size(); i++) {
                        oldQiangMaoOrders.get(i).setLatestDeliveryDate(deliveryDates.get(i));
                    }
                    writer.write(oldQiangMaoOrders, true);
                    break;

                default:
                    break;
            }

            System.out.println("===========================================");
            // 4. 关闭流
            baseReader.close();
            fileReader.close();
            writer.close();

        }

    }

    /**
     * 处理交期回复
     *
     * @return Excel 文件名称列表
     */
    public static List<LocalDate> handleDeliveryDate(List<BaseOrder> oldOrders, List<BaseOrder> newOrders) {
        List<LocalDate> deliveryDates = new ArrayList<>();
        for (BaseOrder oldOrder : oldOrders) {
            Iterator<BaseOrder> iterator = newOrders.iterator();
            boolean noFind = true;
            while (iterator.hasNext()) {
                BaseOrder newOrder = iterator.next();
                if (newOrder.getOrderNo().equals(oldOrder.getOrderNo())
                        && newOrder.getMaterialNo().equals(oldOrder.getMaterialNo())
                        && newOrder.getUnfinishedQuantity().compareTo(oldOrder.getUnfinishedQuantity()) == 0) {
                    deliveryDates.add(newOrder.getDeliveryDateReply());
                    iterator.remove();
                    noFind = false;
                    break;
                }
            }
            if (noFind) {
                deliveryDates.add(null);
            }
        }
        return deliveryDates;
    }

    /**
     * 获取当前目录下所有的 Excel 文件名称（.xls 和 .xlsx）。
     *
     * @return Excel 文件名称列表
     */
    public static List<String> getAllExcelFileNames() {
        return getExcelFilesInDirectory(".");
    }

    /**
     * 获取指定目录下所有的 Excel 文件名称（.xls 和 .xlsx）。
     *
     * @param directoryPath 目录路径
     * @return Excel 文件名称列表
     */
    public static List<String> getExcelFilesInDirectory(String directoryPath) {
        File directory = new File(directoryPath);
        if (!directory.exists() || !directory.isDirectory()) {
            return new ArrayList<>();
        }

        String[] excelExtensions = { ".xls", ".xlsx" };

        return Arrays.stream(directory.listFiles())
                .filter(file -> file.isFile())
                .filter(file -> {
                    String fileName = file.getName().toLowerCase();
                    return Arrays.stream(excelExtensions)
                            .anyMatch(ext -> fileName.endsWith(ext));
                })
                .map(File::getName)
                .collect(Collectors.toList());
    }

}
