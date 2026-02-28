# 按日期分批下载数据使用指南

## 📋 概述

为了满足按日期范围分别生成单独Excel文件的需求，我创建了几个新工具和配置文件。您现在有多种方式来实现按日期分批下载。

## 🚀 方案一：使用专用的日期分批下载工具（推荐）

### 步骤1：运行日期分批下载工具

```bash
cd C:\Users\EDY\PRJ\mc_table_download
python date_range_downloader.py
```

### 步骤2：按提示操作

1. 程序会自动检测您当前SQL文件中的日期范围 (`between '20250917' and '20250923'`)
2. 询问是否使用检测到的日期范围
3. 您可以确认使用或手动输入新的日期范围
4. 输入基础文件名（如：ttl_elem）

### 步骤3：自动处理

程序会自动：
- 将日期范围拆分为单独的日期（2025-09-17 到 2025-09-23，共7天）
- 为每一天生成独立的SQL查询
- 执行查询并保存为单独的Excel文件

### 预期输出文件

```
C:\Users\EDY\Desktop\
├── ttl_elem_20250917.xlsx  (2025-09-17 的数据)
├── ttl_elem_20250918.xlsx  (2025-09-18 的数据)
├── ttl_elem_20250919.xlsx  (2025-09-19 的数据)
├── ttl_elem_20250920.xlsx  (2025-09-20 的数据)
├── ttl_elem_20250921.xlsx  (2025-09-21 的数据)
├── ttl_elem_20250922.xlsx  (2025-09-22 的数据)
└── ttl_elem_20250923.xlsx  (2025-09-23 的数据)
```

## 🔧 方案二：手动修改现有SQL文件

如果您喜欢手动控制，可以依次修改 `sql/ttl_elem.sql` 文件：

### 第1天：
```sql
select * from 
dwp_prd.dwd_supply_ttl_elem_data_full_d
where ds = '20250917'
；
```

### 第2天：
```sql
select * from 
dwp_prd.dwd_supply_ttl_elem_data_full_d
where ds = '20250918'
；
```

...依此类推

然后每次运行：
```bash
python maxcompute_downloader.py
```

## 📝 新增文件说明

### 1. `date_range_downloader.py`
- **功能**: 专门用于按日期范围分批下载的工具
- **特点**: 
  - 自动检测SQL中的日期范围
  - 支持日期范围拆分
  - 生成独立的Excel文件


### 2. `config_date_range.json`
- **功能**: 支持日期范围下载的配置文件
- **新增配置项**:
  - `date_range.enabled`: 启用日期范围下载
  - `date_range.split_by_date`: 按日期分割文件
  - `date_range_settings`: 日期范围下载的详细设置

### 3. `sql/ttl_elem_template.sql`
- **功能**: 支持动态日期替换的SQL模板
- **占位符**: `${date}` 会被自动替换为具体日期

## ⚙️ 高级配置

### 自定义输出路径
在 `config.json` 或 `config_date_range.json` 中修改：
```json
{
  "export": {
    "output_path": "D:\\Downloads\\Data",  // 改为您想要的路径
    "file_format": "xlsx",
    "include_timestamp": false
  }
}
```

### 调整确认阈值
如果您不想每次都确认，可以调整设置：
```json
{
  "date_range_settings": {
    "auto_confirm_small_range": true,    // 小范围自动确认
    "small_range_threshold": 5,          // 5天以下自动确认
    "max_files_warning": 10              // 超过10个文件时警告
  }
}
```

## 🎯 推荐使用流程

1. **首次使用**: 运行 `python date_range_downloader.py`
2. **确认日期范围**: 使用检测到的 `20250917` 到 `20250923`
3. **输入文件名**: 使用 `ttl_elem` 作为基础名称
4. **等待下载**: 程序会自动处理7天的数据
5. **检查结果**: 查看桌面上生成的7个Excel文件

## 🔍 故障排除

### 如果遇到日期解析问题
确保您的SQL文件中日期格式为 `'YYYYMMDD'`，例如：`'20250917'`

### 如果遇到权限问题
确保输出路径有写入权限，或更改为其他路径：
```json
"output_path": "C:\\temp"
```

### 如果某天没有数据
程序会显示 "无数据" 但继续处理其他日期

## 📞 需要帮助？

如果您在使用过程中遇到任何问题，可以：
1. 检查控制台输出的错误信息
2. 确认数据库连接配置是否正确
3. 验证SQL语法是否正确
4. 检查日期范围是否在数据表中存在

现在您可以直接运行 `python date_range_downloader.py` 来开始按日期分批下载数据！