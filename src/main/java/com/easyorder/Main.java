package com.easyorder;

import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.FormulaEvaluator;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.*;
import java.io.PrintStream;
import java.io.UnsupportedEncodingException;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.util.*;
import java.util.LinkedHashMap;
import java.text.SimpleDateFormat;
import java.util.Date;

/**
 * EasyOrder - 渠道订单处理工具
 */
public class Main {
    
    public static void main(String[] args) {
        // 设置输出编码为 UTF-8，确保 Windows 下中文正常显示
        try {
            System.setOut(new PrintStream(System.out, true, "UTF-8"));
            System.setErr(new PrintStream(System.err, true, "UTF-8"));
        } catch (UnsupportedEncodingException e) {
            // 如果设置失败，使用默认编码
        }
        try {
            // 获取data目录路径
            Path dataDir = Paths.get("data");
            if (!Files.exists(dataDir)) {
                System.err.println("错误: data目录不存在");
                System.exit(1);
            }
            
            // 1. 读取product.xlsx
            Path productFile = dataDir.resolve("product.xlsx");
            List<Map<String, Object>> products = loadProductConfig(productFile);
            
            // 2. 读取channel_source_order.xlsx
            Path channelOrderFile = dataDir.resolve("channel_source_order.xlsx");
            List<Order> orders = loadChannelOrders(channelOrderFile);
            
            // 3. 读取submit_order_template.xls（只读取前70行）
            Path templateFile = dataDir.resolve("submit_order_template.xls");
            List<List<String>> templateData = loadXlsFile(templateFile, 70);
            
            // 4. 创建渠道代码到正式商品名的映射
            Map<String, Map<String, Object>> channelCodeToProduct = new HashMap<>();
            for (Map<String, Object> p : products) {
                channelCodeToProduct.put((String) p.get("channel_code"), p);
            }
            
            // 5. 按项目点分组
            Map<String, List<Order>> ordersByProjectPoint = new LinkedHashMap<>();
            for (Order order : orders) {
                String projectPoint = order.projectPoint.isEmpty() ? "-" : order.projectPoint;
                ordersByProjectPoint.computeIfAbsent(projectPoint, k -> new ArrayList<>()).add(order);
            }
            
            // 6. 为每个项目点生成独立的输出文件
            SimpleDateFormat dateFormat = new SimpleDateFormat("yyyyMMdd_HHmmss");
            String timestamp = dateFormat.format(new Date());
            
            for (Map.Entry<String, List<Order>> entry : ordersByProjectPoint.entrySet()) {
                String projectPoint = entry.getKey();
                List<Order> projectOrders = entry.getValue();
                
                // 生成文件名（清理非法字符，格式：submit_order_${项目点}_时间.xls）
                String safeProjectPoint = projectPoint.replaceAll("[\\\\/:*?\"<>|]", "_");
                String fileName = "submit_order_" + safeProjectPoint + "_" + timestamp + ".xls";
                Path outputFile = dataDir.resolve(fileName);
                
                // 为该项目点更新文件
                updateXlsFile(templateFile, outputFile, projectOrders, templateData, channelCodeToProduct, projectPoint);
            }
            
        } catch (Exception e) {
            System.err.println("错误: " + e.getMessage());
            e.printStackTrace();
            System.exit(1);
        }
    }
    
    static class Order {
        String projectPoint;  // 项目点
        String channelCode;   // 渠道代码
        String channelProductName;
        int quantity;
        
        Order(String projectPoint, String channelCode, String channelProductName, int quantity) {
            this.projectPoint = projectPoint;
            this.channelCode = channelCode;
            this.channelProductName = channelProductName;
            this.quantity = quantity;
        }
    }
    
    static class MatchedOrder {
        String channelProductName;
        String productName;
        int quantity;
        
        MatchedOrder(String channelProductName, String productName, int quantity) {
            this.channelProductName = channelProductName;
            this.productName = productName;
            this.quantity = quantity;
        }
    }
    
    /**
     * 加载商品配置（从Excel文件）
     * Excel格式：name, channel_code, channel_name
     */
    static List<Map<String, Object>> loadProductConfig(Path filePath) throws IOException {
        List<Map<String, Object>> products = new ArrayList<>();
        
        try (FileInputStream fis = new FileInputStream(filePath.toFile());
             Workbook workbook = new XSSFWorkbook(fis)) {
            
            Sheet sheet = workbook.getSheetAt(0);
            if (sheet.getLastRowNum() < 1) {
                throw new IOException("Excel文件为空或只有表头: " + filePath);
            }
            
            // 读取第一行作为表头
            Row headerRow = sheet.getRow(0);
            if (headerRow == null) {
                throw new IOException("Excel文件没有表头: " + filePath);
            }
            
            // 找到各列的索引
            int nameCol = -1;
            int channelCodeCol = -1;
            int channelNameCol = -1;
            
            for (Cell cell : headerRow) {
                if (cell.getCellType() == CellType.STRING) {
                    String header = cell.getStringCellValue().trim();
                    String headerLower = header.toLowerCase();
                    int colIndex = cell.getColumnIndex();
                    // 匹配 name 列：名称、name、商品名、正式商品名等
                    if (headerLower.equals("name") || header.equals("名称") || 
                        header.contains("商品名") || header.contains("正式") || header.equals("名称")) {
                        nameCol = colIndex;
                    }
                    // 匹配 channel_code 列：渠道编码、channel_code、渠道代码、商品编号等
                    if (headerLower.equals("channel_code") || header.equals("渠道编码") || 
                        header.contains("渠道代码") || header.contains("商品编号") || 
                        header.contains("编码")) {
                        channelCodeCol = colIndex;
                    }
                    // 匹配 channel_name 列：渠道名称、channel_name、渠道商品等
                    if (headerLower.equals("channel_name") || header.equals("渠道名称") || 
                        header.contains("渠道商品") || (header.contains("渠道") && header.contains("名称"))) {
                        channelNameCol = colIndex;
                    }
                }
            }
            
            // 如果没找到，尝试按位置（第一列、第二列、第三列）
            if (nameCol < 0) nameCol = 0;
            if (channelCodeCol < 0) channelCodeCol = 1;
            if (channelNameCol < 0) channelNameCol = 2;
            
            // 读取数据行
            for (int i = 1; i <= sheet.getLastRowNum(); i++) {
                Row row = sheet.getRow(i);
                if (row == null) continue;
                
                String name = "";
                String channelCode = "";
                String channelName = "";
                
                // 读取 name
                if (nameCol >= 0) {
                    Cell cell = row.getCell(nameCol);
                    if (cell != null) {
                        // 直接读取字符串值
                        if (cell.getCellType() == CellType.STRING) {
                            name = cell.getStringCellValue().trim();
                        } else {
                            // 使用 DataFormatter 来格式化单元格值（保持原始格式）
                            DataFormatter formatter = new DataFormatter();
                            name = formatter.formatCellValue(cell).trim();
                        }
                    }
                }
                
                // 读取 channel_code
                if (channelCodeCol >= 0) {
                    Cell cell = row.getCell(channelCodeCol);
                    if (cell != null) {
                        channelCode = getCellValueAsString(cell).trim();
                    }
                }
                
                // 读取 channel_name
                if (channelNameCol >= 0) {
                    Cell cell = row.getCell(channelNameCol);
                    if (cell != null) {
                        channelName = getCellValueAsString(cell).trim();
                    }
                }
                
                // 如果 channel_code 不为空，添加到列表（必须有渠道代码才能匹配）
                if (!channelCode.isEmpty()) {
                    Map<String, Object> product = new HashMap<>();
                    // 确保 name 是字符串类型
                    product.put("name", name.isEmpty() ? "" : name);
                    product.put("channel_code", channelCode);
                    product.put("channel_name", channelName);
                    products.add(product);
                }
            }
        }
        
        if (products.isEmpty()) {
            throw new IOException("商品配置为空: " + filePath);
        }
        
        return products;
    }
    
    /**
     * 加载渠道订单
     */
    static List<Order> loadChannelOrders(Path filePath) throws IOException {
        List<Order> orders = new ArrayList<>();
        
        try (FileInputStream fis = new FileInputStream(filePath.toFile());
             Workbook workbook = new XSSFWorkbook(fis)) {
            
            Sheet sheet = workbook.getSheetAt(0);
            
            // 尝试找到真正的表头行（包含"商品名称"的行）
            int headerRowIndex = -1;
            Row headerRow = null;
            for (int i = 0; i < Math.min(5, sheet.getLastRowNum() + 1); i++) {
                Row row = sheet.getRow(i);
                if (row != null) {
                    for (Cell cell : row) {
                        if (cell.getCellType() == CellType.STRING) {
                            String cellValue = cell.getStringCellValue();
                            if (cellValue.contains("商品名称")) {
                                headerRowIndex = i;
                                headerRow = row;
                                break;
                            }
                        }
                    }
                    if (headerRowIndex >= 0) break;
                }
            }
            
            // 如果没找到，使用第一行作为表头
            if (headerRowIndex < 0) {
                headerRowIndex = 0;
                headerRow = sheet.getRow(0);
            }
            
            if (headerRow == null) {
                throw new IOException("文件中没有表头");
            }
            
            // 找到项目点列、商品编号列、商品名称列和数量列
            int projectPointCol = -1;
            int channelCodeCol = -1;
            int productNameCol = -1;
            int quantityCol = -1;
            
            for (Cell cell : headerRow) {
                if (cell.getCellType() == CellType.STRING) {
                    String header = cell.getStringCellValue().toLowerCase().trim();
                    int colIndex = cell.getColumnIndex();
                    if (header.contains("项目点")) {
                        projectPointCol = colIndex;
                    }
                    if (header.contains("商品编号") || header.contains("渠道代码")) {
                        channelCodeCol = colIndex;
                    }
                    if (header.contains("商品名称")) {
                        productNameCol = colIndex;
                    }
                    if (header.contains("预定量") || header.contains("数量") || header.contains("下单量")) {
                        quantityCol = colIndex;
                    }
                }
            }
            
            // 如果没找到项目点列，使用第一列
            if (projectPointCol < 0) {
                projectPointCol = 0;
            }
            
            // 处理数据行
            for (int i = headerRowIndex + 1; i <= sheet.getLastRowNum(); i++) {
                Row row = sheet.getRow(i);
                if (row == null) continue;
                
                String projectPoint = "";
                String channelCode = "";
                String channelProductName = "";
                int quantity = 0;
                
                // 获取项目点
                if (projectPointCol >= 0) {
                    Cell cell = row.getCell(projectPointCol);
                    if (cell != null) {
                        projectPoint = getCellValueAsString(cell).trim();
                    }
                }
                
                // 获取商品编号（渠道代码）
                if (channelCodeCol >= 0) {
                    Cell cell = row.getCell(channelCodeCol);
                    if (cell != null) {
                        channelCode = getCellValueAsString(cell).trim();
                    }
                }
                
                // 获取商品名称
                if (productNameCol >= 0) {
                    Cell cell = row.getCell(productNameCol);
                    if (cell != null) {
                        channelProductName = getCellValueAsString(cell).trim();
                    }
                } else if (row.getCell(0) != null) {
                    channelProductName = getCellValueAsString(row.getCell(0)).trim();
                }
                
                // 获取数量
                if (quantityCol >= 0) {
                    Cell cell = row.getCell(quantityCol);
                    if (cell != null) {
                        try {
                            if (cell.getCellType() == CellType.NUMERIC) {
                                quantity = (int) cell.getNumericCellValue();
                            } else {
                                String qtyStr = getCellValueAsString(cell).trim();
                                quantity = Integer.parseInt(qtyStr);
                            }
                        } catch (Exception e) {
                            // 忽略解析错误
                        }
                    }
                } else if (row.getCell(1) != null) {
                    try {
                        Cell cell = row.getCell(1);
                        if (cell.getCellType() == CellType.NUMERIC) {
                            quantity = (int) cell.getNumericCellValue();
                        }
                    } catch (Exception e) {
                        // 忽略解析错误
                    }
                }
                
                if (!channelCode.isEmpty()) {
                    orders.add(new Order(projectPoint, channelCode, channelProductName, quantity));
                }
            }
        }
        
        return orders;
    }
    
    /**
     * 获取单元格值作为字符串
     */
    static String getCellValueAsString(Cell cell) {
        if (cell == null) return "";
        switch (cell.getCellType()) {
            case STRING:
                return cell.getStringCellValue();
            case NUMERIC:
                if (DateUtil.isCellDateFormatted(cell)) {
                    return cell.getDateCellValue().toString();
                } else {
                    // 避免科学计数法
                    double numValue = cell.getNumericCellValue();
                    if (numValue == (long) numValue) {
                        return String.valueOf((long) numValue);
                    } else {
                        return String.valueOf(numValue);
                    }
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
     * 加载 .xls 文件（只读取前70行）
     */
    static List<List<String>> loadXlsFile(Path filePath, int maxRows) throws IOException {
        List<List<String>> rows = new ArrayList<>();
        
        try (FileInputStream fis = new FileInputStream(filePath.toFile());
             HSSFWorkbook workbook = new HSSFWorkbook(fis)) {
            
            Sheet sheet = workbook.getSheetAt(0);
            int maxRow = Math.min(sheet.getLastRowNum(), maxRows);
            
            for (int i = 0; i <= maxRow; i++) {
                Row row = sheet.getRow(i);
                if (row == null) continue;
                
                List<String> rowData = new ArrayList<>();
                for (int j = 0; j < row.getLastCellNum(); j++) {
                    Cell cell = row.getCell(j);
                    rowData.add(getCellValueAsString(cell));
                }
                rows.add(rowData);
            }
        }
        
        return rows;
    }
    
    /**
     * 更新 .xls 文件 - 使用 POI 精确修改，保持所有格式和隐藏内容
     */
    static void updateXlsFile(Path templateFile, Path outputFile, 
                             List<Order> orders,
                             List<List<String>> templateData,
                             Map<String, Map<String, Object>> channelCodeToProduct,
                             String projectPoint) throws IOException {
        // 先复制原始文件（保持所有格式和锁定状态）
        Files.copy(templateFile, outputFile, java.nio.file.StandardCopyOption.REPLACE_EXISTING);
        
        // 读取模板数据用于查找匹配位置（只读取前70行）
        if (templateData == null) {
            templateData = loadXlsFile(templateFile, 70);
        }
        
        if (templateData == null || templateData.isEmpty()) {
            throw new IOException("模板数据为空");
        }
        
        // 创建每个订单到模板位置的映射（使用List存储，因为可能有多个订单匹配同一位置）
        Map<Order, UpdatePosition> orderToPosition = new HashMap<>();
        
        // 处理数据（只处理前70行）
        int maxProcessRows = 70;
        int processRows = Math.min(templateData.size(), maxProcessRows);
        
        // 第一步：找到所有商品名在模板中的位置，并在商品名称所在列的右侧查找最近的"下单区"或"要货量（箱）"列
        // 表头可能在第一行到第四行，需要检查这些行
        Map<String, UpdatePosition> productNameToPosition = new HashMap<>();
        for (int i = 0; i < processRows; i++) {
            List<String> row = templateData.get(i);
            if (row == null || row.isEmpty()) continue;
            
            for (int j = 0; j < row.size(); j++) {
                String cellValue = row.get(j).trim();
                if (cellValue.isEmpty()) continue;
                
                // 检查这个单元格是否匹配任何商品名
                for (Map.Entry<String, Map<String, Object>> entry : channelCodeToProduct.entrySet()) {
                    Map<String, Object> product = entry.getValue();
                    String productName = String.valueOf(product.get("name"));
                    
                    if (cellValue.equals(productName) || 
                        (cellValue.length() >= productName.length() && 
                         cellValue.contains(productName))) {
                        
                        // 在商品名称所在列的右侧查找最近的"下单区"或"要货量（箱）"列
                        // 表头可能在第一行到第四行，需要检查这些行
                        int orderAreaCol = -1;
                        
                        // 从商品名称所在列的右侧开始查找，找到第一个表头是"下单区"或"要货量（箱）"的列
                        // 取靠右边最近的列，锁定单元格
                        int maxCol = 0;
                        for (int rowIdx = 0; rowIdx < Math.min(4, processRows); rowIdx++) {
                            List<String> checkRow = templateData.get(rowIdx);
                            if (checkRow != null && checkRow.size() > maxCol) {
                                maxCol = checkRow.size();
                            }
                        }
                        
                        for (int k = j + 1; k < Math.min(j + 50, maxCol); k++) {
                            // 检查该列在表头行（前4行）中是否是"下单区"或"要货量（箱）"
                            boolean found = false;
                            for (int headerRowIdx = 0; headerRowIdx < Math.min(4, processRows); headerRowIdx++) {
                                List<String> headerRow = templateData.get(headerRowIdx);
                                if (headerRow == null || k >= headerRow.size()) continue;
                                
                                String headerCell = headerRow.get(k).trim();
                                if (headerCell.equals("下单区") || headerCell.equals("要货量（箱）") || 
                                    headerCell.contains("下单区") || headerCell.contains("要货量")) {
                                    orderAreaCol = k;
                                    found = true;
                                    break;
                                }
                            }
                            if (found) break;
                        }
                        
                        
                        if (orderAreaCol >= 0) {
                            // 找到"下单区"列，记录位置（商品名称所在的行，下单区所在的列）
                            productNameToPosition.put(productName, new UpdatePosition(i, orderAreaCol, 0, productName));
                        }
                        break;
                    }
                }
            }
        }
        
        // 为每个订单找到对应的位置（使用 channel_code 匹配）
        for (Order order : orders) {
            Map<String, Object> product = channelCodeToProduct.get(order.channelCode);
            if (product == null) continue;
            
            String productName = String.valueOf(product.get("name"));
            UpdatePosition pos = productNameToPosition.get(productName);
            if (pos != null) {
                orderToPosition.put(order, new UpdatePosition(pos.row, pos.col, order.quantity, productName));
            }
        }
        
        // 显示项目点标题
        System.out.printf("[项目点: %s]：%n", projectPoint);
        
        // 累计每个位置的数量
        Map<String, Integer> positionToQuantity = new HashMap<>();
        
        // 统计信息
        int totalOrders = orders.size();  // 上报的渠道商品数量
        int updatedOrders = 0;  // 已更新订单的数量
        int unmatchedOrders = 0;  // 未找到匹配的数量
        
        // 显示该项目点的所有订单
        for (Order order : orders) {
            Map<String, Object> product = channelCodeToProduct.get(order.channelCode);
            
            if (product == null) {
                // 没有匹配到的订单
                System.out.printf("  [渠道代码: %s] [渠道商品: %s] -> [映射: 未找到]%n",
                    order.channelCode,
                    order.channelProductName);
                unmatchedOrders++;
                continue;
            }
            
            UpdatePosition pos = orderToPosition.get(order);
            if (pos == null) {
                // 找到了映射但没找到模板位置
                String productName = String.valueOf(product.get("name"));
                System.out.printf("  [渠道代码: %s] [渠道商品: %s] -> [映射: %s] -> [位置: 未找到]%n",
                    order.channelCode,
                    order.channelProductName,
                    productName);
                unmatchedOrders++;
                continue;
            }
            
            // 显示：渠道代码 -> 渠道商品名 -> 正式商品名 -> 定位位置 -> 修改值
            String productName = String.valueOf(product.get("name"));
            System.out.printf("  [渠道代码: %s] [渠道商品: %s] -> [映射: %s] -> [位置: 第%d行第%d列] [填充值: %d]%n",
                order.channelCode,
                order.channelProductName,
                productName,
                pos.row + 1,
                pos.col + 1,
                pos.value);
            
            // 累计数量
            String positionKey = pos.row + "," + pos.col;
            positionToQuantity.merge(positionKey, order.quantity, Integer::sum);
            updatedOrders++;
        }
        
        // 输出 summary 信息
        System.out.printf("  [Summary] 上报渠道商品: %d, 已更新订单: %d, 未找到匹配: %d%n", 
            totalOrders, updatedOrders, unmatchedOrders);
        
        // 项目点之间空一行
        System.out.println();
        
        // 执行更新
        if (!positionToQuantity.isEmpty()) {
            // 使用 POI 打开文件进行修改
            try (FileInputStream fis = new FileInputStream(outputFile.toFile());
                 HSSFWorkbook workbook = new HSSFWorkbook(fis)) {
                
                Sheet sheet = workbook.getSheetAt(0);
                
                // 执行更新（使用累计的数量）
                for (Map.Entry<String, Integer> entry : positionToQuantity.entrySet()) {
                    String[] parts = entry.getKey().split(",");
                    int row = Integer.parseInt(parts[0]);
                    int col = Integer.parseInt(parts[1]);
                    int quantity = entry.getValue();
                    
                    Row rowObj = sheet.getRow(row);
                    if (rowObj == null) continue;
                    
                    Cell cell = rowObj.getCell(col);
                    if (cell == null) {
                        cell = rowObj.createCell(col);
                    }
                    cell.setCellValue(quantity);
                }
                
                // 强制重新计算所有公式
                FormulaEvaluator evaluator = workbook.getCreationHelper().createFormulaEvaluator();
                
                // 遍历所有行和单元格，重新计算公式
                for (int rowIdx = 0; rowIdx <= sheet.getLastRowNum(); rowIdx++) {
                    Row rowObj = sheet.getRow(rowIdx);
                    if (rowObj == null) continue;
                    
                    for (int colIdx = 0; colIdx < rowObj.getLastCellNum(); colIdx++) {
                        Cell cell = rowObj.getCell(colIdx);
                        if (cell != null && cell.getCellType() == CellType.FORMULA) {
                            // 重新计算公式单元格
                            evaluator.evaluateFormulaCell(cell);
                        }
                    }
                }
                
                // 设置工作簿需要重新计算公式（下次打开Excel时会自动重新计算）
                workbook.setForceFormulaRecalculation(true);
                
                // 保存文件
                try (FileOutputStream fos = new FileOutputStream(outputFile.toFile())) {
                    workbook.write(fos);
                    fos.flush();
                }
                
                System.out.printf("✓ 已生成文件: %s%n", outputFile.getFileName());
            }
        }
    }
    
    static class UpdatePosition {
        int row;
        int col;
        int value;
        String productName;
        
        UpdatePosition(int row, int col, int value, String productName) {
            this.row = row;
            this.col = col;
            this.value = value;
            this.productName = productName;
        }
    }
}

