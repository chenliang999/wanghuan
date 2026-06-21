# EasyOrder

一个简单的Java程序，用于处理渠道订单数据。使用Apache POI库精确修改Excel文件，保证不丢失任何格式和隐藏内容。

## 功能

- 读取渠道每日下单信息 (`channel_source_order.xlsx`)
- 读取商品关联关系配置 (`product.yaml`)
- 读取提交订单模板 (`submit_order_template.xls`)
- 数据处理和匹配
- 自动更新订单模板文件（使用POI精确修改，保持所有格式和隐藏内容）

## 使用方法

1. 安装Maven（如果还没有）：
```bash
# macOS
brew install maven

# 或下载: https://maven.apache.org/download.cgi
```

2. 编译程序：
```bash
mvn clean package
```

3. 运行程序：
```bash
java -jar target/easyorder-1.0.0-jar-with-dependencies.jar
```

或者直接运行：
```bash
mvn exec:java -Dexec.mainClass="com.easyorder.Main"
```

## 文件说明

- `data/channel_source_order.xlsx`: 渠道每日下单收集的信息
- `data/submit_order_template.xls`: 最后正式提交的订单模板
- `data/product.yaml`: 商品对应的关联关系配置
- `data/submit_order_updated.xls`: 更新后的订单文件（程序自动生成，保持所有格式和隐藏内容）

## 技术栈

- Java 11+
- Apache POI 5.2.5 (用于精确处理Excel文件)
- SnakeYAML (用于解析YAML配置文件)
- Maven (构建工具)

