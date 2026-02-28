#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
MaxCompute数据下载工具
从阿里云MaxCompute数据仓库下载全量数据并保存为Excel文件
"""

import os
import json
import pandas as pd
from odps import ODPS
from datetime import datetime
import logging
import re

class ConfigManager:
    """配置管理器"""

    def __init__(self, config_file='config.json'):
        self.config_file = config_file
        self.config = self.load_config()
        self.setup_logging()

    def load_config(self):
        """加载配置文件"""
        try:
            with open(self.config_file, 'r', encoding='utf-8') as f:
                config = json.load(f)
            print(f"✅ 成功加载配置文件: {self.config_file}")
            return config
        except FileNotFoundError:
            print(f"❌ 配置文件 {self.config_file} 不存在")
            raise
        except json.JSONDecodeError as e:
            print(f"❌ 配置文件格式错误: {str(e)}")
            raise
        except Exception as e:
            print(f"❌ 加载配置文件失败: {str(e)}")
            raise

    def setup_logging(self):
        """设置日志"""
        log_level = getattr(logging, self.config['settings']['log_level'], logging.INFO)
        logging.basicConfig(level=log_level, format='%(asctime)s - %(levelname)s - %(message)s')

    def get_database_config(self):
        """获取数据库配置"""
        return self.config['database']

    def get_export_config(self):
        """获取导出配置"""
        return self.config['export']

    def get_download_tasks(self):
        """获取下载任务列表"""
        return self.config['download_tasks']

    def get_settings(self):
        """获取设置"""
        return self.config['settings']

# 全局配置管理器
config_manager = ConfigManager()
logger = logging.getLogger(__name__)

class MaxComputeDownloader:
    def __init__(self, config_manager=None):
        """
        初始化MaxCompute连接

        Args:
            config_manager: 配置管理器实例
        """
        if config_manager is None:
            config_manager = globals()['config_manager']

        self.config_manager = config_manager
        db_config = config_manager.get_database_config()
        self.export_config = config_manager.get_export_config()
        self.settings = config_manager.get_settings()

        self.access_id = db_config['access_id']
        self.access_key = db_config['access_key']
        self.project = db_config['project']
        self.endpoint = db_config['endpoint']

        # 初始化ODPS连接
        try:
            self.odps = ODPS(
                access_id=self.access_id,
                secret_access_key=self.access_key,
                project=self.project,
                endpoint=self.endpoint
            )
            logger.info(f"成功连接到MaxCompute项目: {self.project}")
        except Exception as e:
            logger.error(f"连接MaxCompute失败: {str(e)}")
            raise
    
    def list_tables(self):
        """
        列出项目中的所有表
        
        Returns:
            list: 表名列表
        """
        try:
            tables = list(self.odps.list_tables())
            table_names = [table.name for table in tables]
            logger.info(f"找到 {len(table_names)} 个表")
            return table_names
        except Exception as e:
            logger.error(f"获取表列表失败: {str(e)}")
            return []
    
    def get_table_info(self, table_name):
        """
        获取表的基本信息

        Args:
            table_name: 表名

        Returns:
            dict: 表信息
        """
        try:
            table = self.odps.get_table(table_name)
            partitions = [part.name for part in table.table_schema.partitions] if table.table_schema.partitions else []

            info = {
                'name': table.name,
                'comment': table.comment,
                'columns': [(col.name, col.type, col.comment) for col in table.table_schema.columns],
                'partitions': partitions,
                'size': table.size,
                'record_num': table.record_num,
                'is_partitioned': len(partitions) > 0
            }

            # 如果是分区表，提醒用户record_num是全表统计
            if info['is_partitioned']:
                logger.info(f"表 {table_name} 是分区表，record_num ({info['record_num']}) 为全表统计")
            else:
                logger.info(f"表 {table_name} 信息获取成功，记录数: {info['record_num']}")

            return info
        except Exception as e:
            logger.error(f"获取表 {table_name} 信息失败: {str(e)}")
            return None
    
    def download_table_data(self, table_name, limit=None, partition=None):
        """
        下载表数据
        
        Args:
            table_name: 表名
            limit: 限制下载的记录数，None表示下载全部
            partition: 分区条件，例如 "dt='2023-01-01'"
            
        Returns:
            pandas.DataFrame: 数据
        """
        try:
            # 构建SQL查询
            sql = f"SELECT * FROM {table_name}"
            
            if partition:
                sql += f" WHERE {partition}"
            
            if limit:
                sql += f" LIMIT {limit}"
            
            logger.info(f"执行SQL: {sql}")
            
            # 执行查询
            with self.odps.execute_sql(sql).open_reader() as reader:
                # 读取数据
                data = []
                columns = [col.name for col in reader.schema.columns]
                
                for record in reader:
                    data.append(list(record.values))
                
                # 创建DataFrame
                df = pd.DataFrame(data, columns=columns)
                logger.info(f"成功下载 {len(df)} 条记录")
                return df
                
        except Exception as e:
            logger.error(f"下载表 {table_name} 数据失败: {str(e)}")
            return None
    
    def parse_sql_info(self, sql):
        """
        解析SQL语句，提取表名和WHERE条件

        Args:
            sql: SQL查询语句

        Returns:
            dict: {'table': 表名, 'where_condition': WHERE条件}
        """
        import re

        try:
            # 移除多余的空格和换行
            sql_clean = ' '.join(sql.strip().split())

            # 提取表名 (FROM 后面的表名)
            from_match = re.search(r'FROM\s+([^\s]+)', sql_clean, re.IGNORECASE)
            table_name = from_match.group(1) if from_match else None

            # 提取WHERE条件
            where_match = re.search(r'WHERE\s+(.+?)(?:\s+ORDER\s+BY|\s+GROUP\s+BY|\s+LIMIT|$)', sql_clean, re.IGNORECASE)
            where_condition = where_match.group(1).strip() if where_match else None

            return {
                'table': table_name,
                'where_condition': where_condition
            }
        except Exception as e:
            logger.error(f"❌ 解析SQL失败: {str(e)}")
            return {'table': None, 'where_condition': None}

    def extract_tables(self, sql):
        """从 SQL 中解析所有出现的基础表名 (FROM / JOIN)

        说明:
            - 忽略以 '(' 开头的派生表/子查询块
            - 捕获形如 project.table 或 table
            - 去重并保持出现顺序
        """
        import re
        tables = []
        seen = set()
        # 简单方式: 找出 FROM / JOIN 后第一个 token
        pattern = re.compile(r"\b(FROM|JOIN)\s+([`\w\.]+)", re.IGNORECASE)
        for m in pattern.finditer(sql):
            candidate = m.group(2).strip('`')
            if candidate.startswith('('):
                continue
            # 去除尾部逗号
            candidate = candidate.rstrip(',')
            # 去除别名: 如果后面有 AS/空格再 alias，不处理（这里保持原表名 token 即可）
            # 过滤关键字
            if candidate.upper() in {"SELECT", "ON"}:
                continue
            if candidate not in seen:
                seen.add(candidate)
                tables.append(candidate)
        return tables

    def get_partition_count(self, table_name, partition_condition):
        """
        获取特定分区的数据总量

        Args:
            table_name: 表名
            partition_condition: 分区条件，如 "ds = '20250802'"

        Returns:
            int: 分区记录数
        """
        try:
            count_sql = f"SELECT COUNT(*) as record_count FROM {table_name} WHERE {partition_condition}"
            logger.info(f"🔍 检查分区数据量: {count_sql}")

            with self.odps.execute_sql(count_sql).open_reader() as reader:
                for record in reader:
                    count = record[0]
                    logger.info(f"📊 分区实际记录数: {count:,}")
                    return count
            return 0

        except Exception as e:
            logger.error(f"❌ 获取分区记录数失败: {str(e)}")
            return None

    def get_sql_count(self, sql):
        """
        获取SQL查询的实际记录数（不下载数据）

        Args:
            sql: SQL查询语句

        Returns:
            int: 记录数
        """
        try:
            # 构建COUNT查询
            count_sql = f"SELECT COUNT(*) as record_count FROM ({sql}) t"
            logger.info(f"🔍 执行计数SQL: {count_sql}")

            with self.odps.execute_sql(count_sql).open_reader() as reader:
                for record in reader:
                    count = record[0]
                    logger.info(f"📊 SQL查询实际记录数: {count:,}")
                    return count
            return 0

        except Exception as e:
            logger.error(f"❌ 获取SQL记录数失败: {str(e)}")
            return None

    def execute_sql_and_download(self, sql, primary_table=None, partition_condition=None):
        """执行自定义SQL查询并下载数据

        Args:
            sql: SQL 查询文本
            primary_table: 若多表查询，用于预估数据量的主表
            partition_condition: 主表分区条件 (可选)
        """
        try:
            logger.info(f"执行自定义SQL: {sql}")

            if primary_table or partition_condition:
                sql_info = {'table': primary_table, 'where_condition': partition_condition}
            else:
                sql_info = self.parse_sql_info(sql)

            print("=" * 50)
            print("🔍 数据量预检查")
            print("=" * 50)

            # 如果能解析出表名和WHERE条件，先检查分区数据量
            if sql_info['table'] and sql_info['where_condition']:
                print(f"📋 表名: {sql_info['table']}")
                print(f"🎯 分区条件: {sql_info['where_condition']}")

                # 获取分区数据量
                partition_count = self.get_partition_count(sql_info['table'], sql_info['where_condition'])
                if partition_count is not None:
                    print(f"📊 该分区数据总量: {partition_count:,} 条记录")

                    # 获取表的基本信息进行对比
                    table_info = self.get_table_info(sql_info['table'].split('.')[-1])  # 移除项目名前缀
                    if table_info and table_info['is_partitioned']:
                        print(f"📈 全表记录数: {table_info['record_num']:,} 条记录")
                        print(f"🔢 分区占比: {(partition_count/table_info['record_num']*100):.2f}%")
                else:
                    print("❌ 无法获取分区数据量，将使用SQL COUNT查询")
                    # 备用方案：使用SQL COUNT查询
                    actual_count = self.get_sql_count(sql)
                    if actual_count is not None:
                        print(f"📊 SQL查询预计记录数: {actual_count:,}")
            else:
                print("🔍 无法解析SQL中的表名和分区条件，使用SQL COUNT查询")
                # 备用方案：使用SQL COUNT查询
                actual_count = self.get_sql_count(sql)
                if actual_count is not None:
                    print(f"📊 SQL查询预计记录数: {actual_count:,}")

            print("=" * 50)

            # 获取最终的记录数用于确认
            final_count = partition_count if 'partition_count' in locals() and partition_count is not None else (actual_count if 'actual_count' in locals() else None)

            # 大数据量确认
            max_warning = self.settings['max_records_warning']
            auto_confirm_small = self.settings['auto_confirm_small_datasets']
            small_threshold = self.settings['small_dataset_threshold']

            if final_count:
                if final_count <= small_threshold and auto_confirm_small:
                    print(f"✅ 数据量较小({final_count:,}条)，自动继续下载")
                elif final_count > max_warning:
                    confirm = input(f"⚠️  查询结果有 {final_count:,} 条记录，下载可能需要较长时间。是否继续? (y/n): ").strip().lower()
                    if confirm != 'y':
                        print("❌ 取消下载")
                        return None

            print(f"\n🔄 开始执行SQL查询并下载数据...")

            # 执行查询
            with self.odps.execute_sql(sql).open_reader() as reader:
                # 读取数据
                data = []
                columns = [col.name for col in reader.schema.columns]

                total_records = 0
                for record in reader:
                    data.append(list(record.values))
                    total_records += 1

                    # 根据配置显示进度
                    progress_interval = self.settings['progress_interval']
                    if total_records % progress_interval == 0:
                        logger.info(f"已读取 {total_records} 条记录...")

                # 创建DataFrame
                df = pd.DataFrame(data, columns=columns)
                logger.info(f"✅ 成功执行SQL查询，实际获得 {len(df)} 条记录")

                # 比较预期和实际记录数
                if final_count is not None and len(df) != final_count:
                    logger.warning(f"⚠️  记录数不匹配: 预期 {final_count:,}, 实际 {len(df):,}")
                    print(f"⚠️  注意: 预期记录数 {final_count:,}，实际下载 {len(df):,} 条")
                else:
                    print(f"✅ 记录数匹配: {len(df):,} 条")

                return df

        except Exception as e:
            logger.error(f"❌ 执行SQL查询失败: {str(e)}")
            return None

    def sanitize_sheet_name(self, sheet_name, max_length=31):
        """
        清理工作表名称 - 移除/替换Excel不允许的字符
        Excel工作表名称不能包含: [ ] : * ? / \
        
        Args:
            sheet_name: 原始工作表名称
            max_length: 最大长度（Excel限制为31个字符）
            
        Returns:
            清理后的工作表名称
        """
        # 定义不允许的字符
        illegal_chars = r'[\[\]:*?/\\]'
        
        # 替换非法字符为下划线
        cleaned = re.sub(illegal_chars, '_', str(sheet_name))
        
        # 限制长度
        if len(cleaned) > max_length:
            cleaned = cleaned[:max_length]
        
        # 确保不为空
        if not cleaned or cleaned.isspace():
            cleaned = 'Sheet'
            
        return cleaned

    def sanitize_dataframe(self, dataframe):
        """
        清理数据框 - 移除Excel不允许的字符
        
        Args:
            dataframe: pandas DataFrame
            
        Returns:
            清理后的DataFrame
        """
        df = dataframe.copy()
        
        # 遍历所有对象类型的列（通常是字符串）
        for col in df.columns:
            if df[col].dtype == 'object':
                # 将NaN/None转换为空字符串
                df[col] = df[col].fillna('')
                # 转换为字符串并清理控制字符（Excel不允许的字符）
                df[col] = df[col].astype(str).str.replace(r'[\x00-\x08\x0B\x0C\x0E-\x1F]', '', regex=True)
        
        return df

    def save_to_excel(self, dataframe, filename, sheet_name='Sheet1'):
        """
        保存数据到Excel文件

        Args:
            dataframe: pandas DataFrame
            filename: 文件名
            sheet_name: 工作表名称
        """
        try:
            # 从配置获取导出设置
            output_path = self.export_config['output_path']
            file_format = self.export_config['file_format']
            include_timestamp = self.export_config['include_timestamp']
            sheet_name_max_length = self.export_config['sheet_name_max_length']

            # 添加时间戳（如果配置要求）
            if include_timestamp:
                timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                base_name = filename.replace(f'.{file_format}', '') if filename.endswith(f'.{file_format}') else filename
                filename = f"{base_name}_{timestamp}.{file_format}"
            else:
                # 确保文件名有正确的扩展名
                if not filename.endswith(f'.{file_format}'):
                    filename += f'.{file_format}'

            # 构建完整路径
            full_path = os.path.join(output_path, filename)

            # 确保输出目录存在
            os.makedirs(output_path, exist_ok=True)

            # 保存文件
            if file_format.lower() == 'xlsx':
                # 清理数据框中的非法字符
                clean_df = self.sanitize_dataframe(dataframe)
                
                with pd.ExcelWriter(full_path, engine='openpyxl') as writer:
                    # 清理工作表名称 - 移除非法字符
                    safe_sheet_name = self.sanitize_sheet_name(sheet_name, sheet_name_max_length)
                    clean_df.to_excel(writer, sheet_name=safe_sheet_name, index=False)
            elif file_format.lower() == 'csv':
                dataframe.to_csv(full_path, index=False, encoding='utf-8-sig')
            else:
                raise ValueError(f"不支持的文件格式: {file_format}")

            logger.info(f"数据已保存到: {full_path}")
            return full_path

        except Exception as e:
            logger.error(f"保存文件失败: {str(e)}")
            import traceback
            logger.error(f"详细错误: {traceback.format_exc()}")
            return None

def main():
    """
    主函数 - 从配置文件读取所有设置
    """
    try:
        # 获取配置
        db_config = config_manager.get_database_config()
        export_config = config_manager.get_export_config()
        download_tasks = config_manager.get_download_tasks()
        settings = config_manager.get_settings()

        # ==================== 程序执行 ====================
        print("=" * 60)
        print("🚀 MaxCompute数据下载工具")
        print("=" * 60)
        print(f"📡 项目: {db_config['project']}")
        print(f"🌐 端点: {db_config['endpoint']}")
        print(f"📁 输出路径: {export_config['output_path']}")
        print(f"📄 文件格式: {export_config['file_format']}")
        print("=" * 60)

        # 创建下载器实例
        downloader = MaxComputeDownloader(config_manager)

        # 显示可用的下载任务
        print("\n📋 可用的下载任务:")
        print("-" * 60)

        for i, task in enumerate(download_tasks, 1):
            # 加载外部 SQL
            if 'sql' not in task and task.get('sql_file'):
                try:
                    with open(task['sql_file'], 'r', encoding='utf-8') as sf:
                        task['sql'] = sf.read()
                except Exception as e:
                    logger.error(f"读取SQL文件失败 {task.get('sql_file')}: {e}")
                    task['sql'] = ''
            # 自动解析表(当未显式配置 table 或可能多表)
            parsed_tables = []
            if 'sql' in task:
                parsed_tables = MaxComputeDownloader().extract_tables(task['sql']) if task.get('auto_detect_tables', True) else []
            task['detected_tables'] = parsed_tables
            print(f"{i:2d}. {task['name']}")
            print(f"     描述: {task['description']}")
            if task.get('table'):
                print(f"     配置表: {task['table']}")
            if parsed_tables:
                print(f"     解析表: {', '.join(parsed_tables)}")
            print(f"     SQL: {task.get('sql','')[:50]}{'...' if len(task.get('sql','')) > 50 else ''}")
            print(f"     文件名: {task['filename']}")
            print()

        # 添加选项：浏览所有表
        print(f"{len(download_tasks) + 1:2d}. 🔍 浏览项目中的所有表")
        print("-" * 60)

        # 用户选择
        while True:
            try:
                choice = input(f"请选择下载任务 (1-{len(download_tasks) + 1}) 或输入 'q' 退出: ").strip()

                if choice.lower() == 'q':
                    print("👋 再见!")
                    return

                if choice.isdigit():
                    choice_num = int(choice)
                    if 1 <= choice_num <= len(download_tasks):
                        # 执行预定义的下载任务
                        task = download_tasks[choice_num - 1]

                        # 确保 SQL 已加载
                        if 'sql' not in task and task.get('sql_file'):
                            try:
                                with open(task['sql_file'], 'r', encoding='utf-8') as sf:
                                    task['sql'] = sf.read()
                            except Exception as e:
                                logger.error(f"读取SQL文件失败 {task.get('sql_file')}: {e}")
                                print("❌ 无法读取SQL文件")
                                return

                        print(f"\n🔄 执行任务: {task['name']}")
                        print(f"📊 SQL: {task['sql']}")

                        # 若未配置 table，尝试使用解析结果；多表时询问主表
                        primary_table = task.get('table')
                        partition_condition = None
                        if not primary_table:
                            parsed = MaxComputeDownloader().extract_tables(task['sql'])
                            if len(parsed) == 1:
                                primary_table = parsed[0]
                            elif len(parsed) > 1:
                                print(f"🔍 检测到多表: {', '.join(parsed)}")
                                while True:
                                    choose = input(f"请选择用于统计数据量的主表 (1-{len(parsed)}), 或直接回车跳过: ").strip()
                                    if choose == '':
                                        break
                                    if choose.isdigit() and 1 <= int(choose) <= len(parsed):
                                        primary_table = parsed[int(choose)-1]
                                        break
                                    else:
                                        print("输入无效, 重试")
                        # 执行下载
                        df = downloader.execute_sql_and_download(task['sql'], primary_table=primary_table, partition_condition=partition_condition)

                        if df is not None and not df.empty:
                            # sheet 名优先用 primary_table 或任务名
                            sheet_name = primary_table or task.get('table') or task['name'][:31]
                            saved_path = downloader.save_to_excel(df, task['filename'], sheet_name)

                            if saved_path:
                                print("\n" + "=" * 60)
                                print("🎉 下载完成!")
                                print("=" * 60)
                                print(f"📁 文件位置: {saved_path}")
                                print(f"📊 记录数: {len(df):,}")
                                print(f"📋 列数: {len(df.columns)}")
                                print("=" * 60)
                            else:
                                print("❌ 保存文件失败")
                        else:
                            print("❌ 下载数据失败或查询结果为空")
                        break

                    elif choice_num == len(download_tasks) + 1:
                        # 浏览所有表
                        browse_all_tables(downloader)
                        break
                    else:
                        print("❌ 无效的选择，请重新输入")
                else:
                    print("❌ 请输入数字或 'q'")
            except ValueError:
                print("❌ 无效的输入")

    except Exception as e:
        logger.error(f"程序执行失败: {str(e)}")
        print(f"❌ 程序执行失败: {str(e)}")

def browse_all_tables(downloader):
    """浏览项目中的所有表"""
    print("\n🔍 正在获取项目中的所有表...")

    # 列出所有表
    tables = downloader.list_tables()

    if not tables:
        print("❌ 项目中没有找到任何表")
        return

    print(f"\n📋 找到 {len(tables)} 个表:")
    print("-" * 60)

    for i, table in enumerate(tables, 1):
        # 获取表信息
        info = downloader.get_table_info(table)
        if info:
            partition_info = ""
            if info['is_partitioned']:
                partition_info = f", 分区表({','.join(info['partitions'])})"
            print(f"{i:2d}. {table:<30} ({info['record_num']:>8,} 条记录, {len(info['columns']):>2} 列{partition_info})")
        else:
            print(f"{i:2d}. {table}")

    print("-" * 60)

    # 让用户选择表进行下载
    while True:
        try:
            choice = input(f"请选择要下载的表 (1-{len(tables)}) 或输入 'b' 返回主菜单: ").strip()

            if choice.lower() == 'b':
                return

            if choice.isdigit():
                table_index = int(choice) - 1
                if 0 <= table_index < len(tables):
                    selected_table = tables[table_index]

                    # 获取表信息并确认下载
                    table_info = downloader.get_table_info(selected_table)
                    if table_info:
                        print(f"\n📊 表信息:")
                        print(f"   表名: {table_info['name']}")
                        print(f"   注释: {table_info['comment']}")
                        print(f"   记录数: {table_info['record_num']:,}")
                        print(f"   列数: {len(table_info['columns'])}")

                        if table_info['is_partitioned']:
                            print(f"   分区字段: {', '.join(table_info['partitions'])}")
                            print(f"   ⚠️  注意: 记录数为全表统计，实际下载数量可能不同")

                        # 大数据量确认
                        if table_info['record_num'] > 50000:
                            print(f"\n⚠️  该表有 {table_info['record_num']:,} 条记录，下载可能需要较长时间")
                            confirm = input("是否继续下载? (y/n): ").strip().lower()
                            if confirm != 'y':
                                print("❌ 取消下载")
                                continue

                    # 下载数据
                    print(f"\n🔄 开始下载表 '{selected_table}' 的数据...")
                    df = downloader.download_table_data(selected_table)

                    if df is not None and not df.empty:
                        # 生成文件名
                        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                        filename = f"{selected_table}_{timestamp}.xlsx"

                        # 保存到Excel
                        saved_path = downloader.save_to_excel(df, filename, selected_table)

                        if saved_path:
                            print("\n" + "=" * 60)
                            print("🎉 下载完成!")
                            print("=" * 60)
                            print(f"📁 文件位置: {saved_path}")
                            print(f"📊 记录数: {len(df):,}")
                            print(f"📋 列数: {len(df.columns)}")
                            print("=" * 60)
                        else:
                            print("❌ 保存文件失败")
                    else:
                        print("❌ 下载数据失败或表为空")
                    break
                else:
                    print("❌ 无效的选择，请重新输入")
            else:
                print("❌ 请输入数字或 'b'")
        except ValueError:
            print("❌ 无效的输入")

if __name__ == "__main__":
    # ==================== 自定义区域 ====================
    # 您可以在这里修改配置或添加自定义逻辑

    try:
        main()
    except KeyboardInterrupt:
        print("\n\n👋 用户取消操作")
    except Exception as e:
        logger.error(f"❌ 程序执行失败: {str(e)}")
        input("按回车键退出...")
