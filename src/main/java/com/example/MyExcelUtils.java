package com.example;

import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;
import java.util.Collections;
import java.util.List;
import java.util.stream.Collectors;

import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class MyExcelUtils {
    
    /**
     * 使用 POI XSSF 修改 Excel 指定列
     * 
     * @param filePath   文件路径（.xlsx）
     * @param sheetName  工作表名
     * @param columnName 列名（表头）
     * @param dataList   要覆盖的数据列表
     */
    public static void updateColumn(String filePath, String sheetName, String columnName, List<String> dataList) {
        FileInputStream fis = null;
        Workbook workbook = null;
        FileOutputStream fos = null;

        try {
            // 1. 读取文件
            fis = new FileInputStream(filePath);

            // 根据文件扩展名选择正确的 Workbook 实现
            if (filePath.toLowerCase().endsWith(".xls")) {
                workbook = new HSSFWorkbook(fis);
            } else if (filePath.toLowerCase().endsWith(".xlsx")) {
                workbook = new XSSFWorkbook(fis);
            } else {
                throw new RuntimeException("不支持的文件格式，请使用 .xls 或 .xlsx 文件");
            }

            // 2. 获取 Sheet
            Sheet sheet = workbook.getSheet(sheetName);
            if (sheet == null) {
                throw new RuntimeException("未找到工作表：" + sheetName);
            }

            // 3. 读取第一行（表头）
            Row headerRow = sheet.getRow(0);
            if (headerRow == null) {
                throw new RuntimeException("表头不存在");
            }

            // 4. 根据列名找到列索引
            int targetColIndex = -1;
            for (Cell cell : headerRow) {
                if (columnName.equals(cell.getStringCellValue().trim())) {
                    targetColIndex = cell.getColumnIndex();
                    break;
                }
            }
            if (targetColIndex == -1) {
                throw new RuntimeException("未找到列：" + columnName);
            }

            // 5. 从第 1 行开始覆盖数据（跳过表头）
            int dataSize = dataList.size();
            int lastRowNum = sheet.getLastRowNum();

            for (int i = 1; i <= lastRowNum; i++) {
                Row row = sheet.getRow(i);
                if (row == null) {
                    row = sheet.createRow(i);
                }

                // 创建单元格（如果不存在）
                Cell cell = row.getCell(targetColIndex);
                if (cell == null) {
                    cell = row.createCell(targetColIndex);
                }

                // 赋值
                if ((i - 1) < dataSize) {
                    cell.setCellValue(dataList.get(i - 1));
                } else {
                    cell.setCellValue(""); // 超出数据则清空
                }
            }

            // 6. 写回文件
            fos = new FileOutputStream(filePath);
            workbook.write(fos);

        } catch (Exception e) {
            e.printStackTrace();
        } finally {
            // 7. 关闭流
            try {
                if (fis != null)
                    fis.close();
                if (workbook != null)
                    workbook.close();
                if (fos != null)
                    fos.close();
            } catch (IOException e) {
                e.printStackTrace();
            }
        }
    }

    /**
     * 插入多行，可同时填充数据（完整用法）
     * 
     * @param filePath    Excel文件路径（仅支持.xls）
     * @param sheetName   工作表名称
     * @param startRow    插入起始行号（Excel界面显示的行号，从1开始）
     * @param insertCount 要插入的行数
     * @param rowDataList 插入行的填充数据，外层List为行，内层List为单元格，长度必须与insertCount一致
     */
    public static void insertRows(String filePath, String sheetName, int startRow, int insertCount,
            List<List<String>> rowDataList) {
        FileInputStream fis = null;
        Workbook workbook = null;
        FileOutputStream fos = null;

        try {
            // 1. 基础参数合法性校验
            if (startRow < 1) {
                throw new IllegalArgumentException("起始行号不能小于1，Excel行号从1开始");
            }
            if (insertCount <= 0) {
                throw new IllegalArgumentException("插入行数必须大于0");
            }

            if (rowDataList != null && rowDataList.size() != insertCount) {
                throw new IllegalArgumentException("填充数据的行数必须与插入行数完全一致");
            }

            // 2. 读取Excel文件
            fis = new FileInputStream(filePath);
            workbook = new HSSFWorkbook(fis);

            // 3. 获取目标工作表
            Sheet sheet = workbook.getSheet(sheetName);
            if (sheet == null) {
                throw new RuntimeException("未找到工作表：" + sheetName);
            }

            // 4. 转换为POI内部0-based行索引
            int startRowIndex = startRow - 1;
            int lastExistRowNum = sheet.getLastRowNum();

            // 5. 核心：将起始行及以下的原有内容整体下移，腾出插入位置
            if (startRowIndex <= lastExistRowNum) {
                sheet.shiftRows(
                        startRowIndex, // 下移起始行
                        lastExistRowNum, // 下移结束行
                        insertCount, // 下移的行数
                        true, // 复制行高
                        false // 不重置公式引用（Excel自动更新）
                );
            }

            // 6. 创建新行并填充数据
            for (int i = 0; i < insertCount; i++) {
                int currentRowIndex = startRowIndex + i;
                Row newRow = sheet.createRow(currentRowIndex);

                // 填充单元格数据（如果有）
                if (rowDataList != null) {
                    List<String> cellData = rowDataList.get(i);
                    if (cellData != null) {
                        for (int colIndex = 0; colIndex < cellData.size(); colIndex++) {
                            Cell cell = newRow.createCell(colIndex);
                            cell.setCellValue(cellData.get(colIndex));
                        }
                    }
                }
            }

            // 7. 写回原文件
            fos = new FileOutputStream(filePath);
            workbook.write(fos);

        } catch (Exception e) {
            e.printStackTrace();
            throw new RuntimeException("插入Excel行失败：" + e.getMessage());
        } finally {
            // 8. 安全关闭所有流资源
            try {
                if (fis != null)
                    fis.close();
                if (workbook != null)
                    workbook.close();
                if (fos != null)
                    fos.close();
            } catch (IOException e) {
                e.printStackTrace();
            }
        }
    }

    /**
     * 删除Excel指定工作表中的指定行
     * 
     * @param filePath  Excel文件路径（仅支持.xls）
     * @param sheetName 工作表名称
     * @param rowNum    要删除的行号（Excel界面显示的行号，从1开始）
     */
    public static void deleteRow(String filePath, String sheetName, int rowNum) {
        FileInputStream fis = null;
        Workbook workbook = null;
        FileOutputStream fos = null;

        try {
            // 1. 基础参数合法性校验
            if (rowNum < 1) {
                throw new IllegalArgumentException("行号不能小于1，Excel行号从1开始");
            }

            // 2. 读取Excel文件
            fis = new FileInputStream(filePath);
            workbook = new HSSFWorkbook(fis);

            // 3. 获取目标工作表
            Sheet sheet = workbook.getSheet(sheetName);
            if (sheet == null) {
                throw new RuntimeException("未找到工作表：" + sheetName);
            }

            // 4. 转换为POI内部0-based行索引，同时校验行号是否在有效范围内
            int rowIndex = rowNum - 1;
            int lastExistRowNum = sheet.getLastRowNum();
            if (rowIndex > lastExistRowNum) {
                throw new RuntimeException("要删除的行号【" + rowNum + "】超出当前工作表最大行号【" + (lastExistRowNum + 1) + "】");
            }

            // 5. 核心：删除目标行
            Row targetRow = sheet.getRow(rowIndex);
            if (targetRow != null) {
                sheet.removeRow(targetRow);
            }

            // 6. 核心：将删除行下方的所有内容整体上移一行，消除空行
            if (rowIndex < lastExistRowNum) {
                sheet.shiftRows(
                        rowIndex + 1, // 上移起始行（删除行的下一行）
                        lastExistRowNum, // 上移结束行（工作表最后一行）
                        -1, // 上移1行（负数为上移，正数为下移）
                        true, // 复制行高
                        false // 不重置公式引用（Excel自动更新）
                );
            }

            // 7. 写回原文件
            fos = new FileOutputStream(filePath);
            workbook.write(fos);

        } catch (Exception e) {
            e.printStackTrace();
            throw new RuntimeException("删除Excel行失败：" + e.getMessage());
        } finally {
            // 8. 安全关闭所有流资源，避免文件句柄泄漏
            try {
                if (fis != null)
                    fis.close();
                if (workbook != null)
                    workbook.close();
                if (fos != null)
                    fos.close();
            } catch (IOException e) {
                e.printStackTrace();
            }
        }
    }

    /**
     * 【灵活用法】删除指定的多行（支持不连续行）
     * 
     * @param filePath   Excel文件路径（仅支持.xls）
     * @param sheetName  工作表名称
     * @param rowNumList 要删除的行号列表（Excel界面显示的行号，从1开始）
     */
    public static void deleteMultiRows(String filePath, String sheetName, List<Integer> rowNumList) {
        FileInputStream fis = null;
        Workbook workbook = null;
        FileOutputStream fos = null;

        try {
            // 1. 基础参数合法性校验
            if (rowNumList == null || rowNumList.isEmpty()) {
                throw new IllegalArgumentException("要删除的行号列表不能为空");
            }
            // 去重+过滤非法行号
            List<Integer> validRowNumList = rowNumList.stream()
                    .distinct()
                    .filter(rowNum -> rowNum >= 1)
                    .collect(Collectors.toList());
            if (validRowNumList.isEmpty()) {
                throw new IllegalArgumentException("没有符合要求的有效行号，行号必须在1-65536之间");
            }
            // 核心：行号降序排序，从最大的行号往最小的删，彻底避免行号偏移导致的删错数据
            Collections.sort(validRowNumList, Collections.reverseOrder());

            // 2. 读取Excel文件
            fis = new FileInputStream(filePath);
            workbook = new HSSFWorkbook(fis);

            // 3. 获取目标工作表
            Sheet sheet = workbook.getSheet(sheetName);
            if (sheet == null) {
                throw new RuntimeException("未找到工作表：" + sheetName);
            }
            int lastExistRowNum = sheet.getLastRowNum();

            // 4. 逐行删除（从大到小，确保行号不会偏移）
            for (int rowNum : validRowNumList) {
                int rowIndex = rowNum - 1;
                // 跳过超出当前工作表最大行的无效行
                if (rowIndex > lastExistRowNum) {
                    continue;
                }
                // 删除目标行
                Row targetRow = sheet.getRow(rowIndex);
                if (targetRow != null) {
                    sheet.removeRow(targetRow);
                }
                // 将删除行下方的内容整体上移一行，消除空行
                if (rowIndex < lastExistRowNum) {
                    sheet.shiftRows(
                            rowIndex + 1, // 上移起始行（删除行的下一行）
                            lastExistRowNum, // 上移结束行（工作表最后一行）
                            -1, // 上移1行（负数为上移，正数为下移）
                            true, // 复制行高
                            false // 不重置公式引用（Excel自动更新）
                    );
                }
                // 每删除一行，最大行号减1，确保后续上移范围正确
                lastExistRowNum--;
            }

            // 5. 写回原文件
            fos = new FileOutputStream(filePath);
            workbook.write(fos);

        } catch (Exception e) {
            e.printStackTrace();
            throw new RuntimeException("删除Excel多行失败：" + e.getMessage());
        } finally {
            // 6. 安全关闭所有流资源，避免文件句柄泄漏
            try {
                if (fis != null)
                    fis.close();
                if (workbook != null)
                    workbook.close();
                if (fos != null)
                    fos.close();
            } catch (IOException e) {
                e.printStackTrace();
            }
        }
    }

}
