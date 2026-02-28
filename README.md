# MaxCompute数据下载工具

这个工具可以帮助您从阿里云MaxCompute数据仓库下载全量数据并保存为Excel或CSV文件。

## 功能特点

- 🔐 使用Access Key安全连接MaxCompute
- 📊 支持下载全量数据（突破1万条限制）
- 📁 支持Excel和CSV格式导出
- 🎯 通过配置文件管理所有设置
- 🔍 分区数据量预检查功能
- 📈 显示表的基本信息（记录数、列数等）
- 🚀 支持大数据量下载和自定义SQL查询
- ⚙️ 灵活的配置管理（数据库连接、导出设置、下载任务）

## 文件结构

```
├── maxcompute_downloader.py  # 主程序
├── config.json              # 配置文件
├── requirements.txt          # 依赖包
└── README.md                # 说明文档
```

## 安装依赖

在运行脚本之前，请先安装必要的Python包：

```bash
pip install -r requirements.txt
```

## 配置文件说明

所有设置都在 `config.json` 文件中管理：

### 1. 数据库连接配置
```json
{
  "database": {
    "access_id": "您的Access Key ID",
    "access_key": "您的Access Key Secret",
    "project": "MaxCompute项目名",
    "endpoint": "服务端点URL"
  }
}
```

### 2. 导出设置
```json
{
  "export": {
    "output_path": "C:\\Users\\EDY\\Desktop",
    "file_format": "xlsx",
    "include_timestamp": true,
    "sheet_name_max_length": 31
  }
}
```

### 3. 下载任务定义
```json
{
  "download_tasks": [
    {
      "name": "任务显示名称",
      "table": "表名",
      "sql": "SQL查询语句",
      "filename": "输出文件名前缀",
      "description": "任务描述"
    }
  ]
}
```

### 4. 系统设置
```json
{
  "settings": {
    "max_records_warning": 50000,
    "progress_interval": 1000,
    "log_level": "INFO",
    "auto_confirm_small_datasets": false,
    "small_dataset_threshold": 1000
  }
}
```

## 使用方法

1. **配置设置**：编辑 `config.json` 文件，设置您的数据库连接信息和下载任务
2. **运行程序**：
   ```bash
   python maxcompute_downloader.py
   ```
3. **选择任务**：从配置文件中定义的任务列表中选择要执行的下载任务
4. **数据预检查**：程序会自动检查分区数据量并显示详细信息
5. **确认下载**：大数据量时会提示确认，小数据量可配置自动执行
6. **文件保存**：数据自动保存到配置的输出路径

## 程序流程

1. 🔧 加载配置文件 `config.json`
2. 🔗 连接到MaxCompute项目
3. 📋 显示预定义的下载任务列表
4. 🔍 执行分区数据量预检查
5. 📊 显示数据统计信息（记录数、分区占比等）
6. ⬇️ 执行SQL查询并下载数据
7. 💾 保存为指定格式文件到配置路径

## 配置示例

当前配置文件已预设了您的连接信息：
- 项目名称: dwp_prd
- 服务端点: 上海区域
- 输出路径: 桌面
- 文件格式: Excel (.xlsx)

## 注意事项

1. **网络连接**: 确保您的网络可以访问阿里云MaxCompute服务
2. **权限**: 确保您的Access Key有读取目标项目和表的权限
3. **大数据量**: 对于大表，下载可能需要较长时间，请耐心等待
4. **存储空间**: 确保桌面有足够的存储空间保存Excel文件

## 文件输出

- 文件名格式: `{表名}_{时间戳}.xlsx`
- 保存位置: 用户桌面
- 文件格式: Excel (.xlsx)

## 错误处理

如果遇到问题，请检查：
1. Access Key是否正确且有效
2. 项目名称是否正确
3. 网络连接是否正常
4. 是否有足够的权限访问目标表

## 支持的数据类型

支持MaxCompute中的所有基本数据类型，包括：
- STRING
- BIGINT
- DOUBLE
- BOOLEAN
- DATETIME
- DECIMAL
- 等等

数据会自动转换为Excel兼容的格式。
