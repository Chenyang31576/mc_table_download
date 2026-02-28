#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
MaxCompute按月分Sheet导出工具
支持日期范围内按月份分Sheet导出到Excel文件
"""

import os
import pandas as pd
from odps import ODPS
from datetime import datetime, timedelta
import logging
import re

class DateRangeDownloader:
    """按月分Sheet导出数据"""
    
    def __init__(self, config_manager):
        self.config_manager = config_manager
        db_config = config_manager.get_database_config()
        self.export_config = config_manager.get_export_config()
        self.settings = config_manager.get_settings()
        
        # 初始化ODPS连接
        self.odps = ODPS(
            access_id=db_config['access_id'],
            secret_access_key=db_config['access_key'],
            project=db_config['project'],
            endpoint=db_config['endpoint']
        )
        
    def parse_month_range(self, start_date, end_date):
        """解析日期范围，生成月份列表"""
        try:
            start = datetime.strptime(start_date, '%Y-%m-%d')
            end = datetime.strptime(end_date, '%Y-%m-%d')
            
            months = []
            current = start.replace(day=1)
            end_month = end.replace(day=1)
            
            while current <= end_month:
                months.append(current.strftime('%Y-%m'))
                if current.month == 12:
                    current = current.replace(year=current.year + 1, month=1)
                else:
                    current = current.replace(month=current.month + 1)
            
            return months
            
        except ValueError as e:
            print(f"❌ 日期格式错误: {e}")
            return []
    
    def replace_date_in_sql(self, sql_template, start_date):
        """替换SQL模板中的开始日期变量"""
        sql = sql_template.replace('${start_date}', start_date)
        return sql
    
    def execute_sql_query(self, sql, month_name):
        """执行SQL查询"""
        try:
            print(f"🔄 正在查询月份 {month_name} 的数据...")
            start_time = datetime.now()
            
            with self.odps.execute_sql(sql).open_reader() as reader:
                data = []
                columns = [col.name for col in reader.schema.columns]
                
                print(f"📋 字段数量: {len(columns)}")
                print(f"🔄 正在读取数据...")
                
                total_records = 0
                progress_interval = self.settings.get('progress_interval', 10000)
                
                for record in reader:
                    data.append(list(record.values))
                    total_records += 1
                    
                    if total_records % progress_interval == 0:
                        elapsed = datetime.now() - start_time
                        print(f"   已读取 {total_records:,} 条记录... (耗时: {elapsed})")
                
                if data:
                    df = pd.DataFrame(data, columns=columns)
                    elapsed = datetime.now() - start_time
                    print(f"✅ 查询完成! 记录数: {len(df):,} (耗时: {elapsed})")
                    return df
                else:
                    print(f"⚠️ 月份 {month_name} 无数据")
                    return pd.DataFrame()
                
        except Exception as e:
            print(f"❌ 查询失败: {str(e)}")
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
    
    def export_single_query_to_excel(self, sql_template, start_date, base_filename):
        """执行单一查询并按月份分Sheet导出到Excel"""
        
        # 替换SQL模板中的开始日期
        current_sql = self.replace_date_in_sql(sql_template, start_date)
        
        print(f"🔄 执行查询，开始日期: {start_date}")
        print(f"📋 SQL查询: {current_sql}")
        
        # 确认操作
        confirm = input(f"将查询从 {start_date} 开始的所有数据并按月分Sheet，是否继续? (y/n): ").strip().lower()
        if confirm != 'y':
            print("❌ 取消导出")
            return None
        
        # 执行查询获取所有数据
        df = self.execute_sql_query(current_sql, f"从 {start_date} 开始")
        
        if df is None or len(df) == 0:
            print("❌ 查询无数据或失败")
            return None
        
        # 准备输出文件
        output_path = self.export_config['output_path']
        os.makedirs(output_path, exist_ok=True)
        
        start_date_str = start_date.replace('-', '')
        filename = f'{base_filename}_from_{start_date_str}.xlsx'
        file_path = os.path.join(output_path, filename)
        
        print(f"💾 生成文件: {filename}")
        print(f"📊 总数据量: {len(df):,} 条")
        
        # 按月份分组数据
        if 'date_year' in df.columns and 'date_month' in df.columns:
            # 创建年月字段用于分组
            df['year_month'] = df['date_year'].astype(str) + '-' + df['date_month'].astype(str).str.zfill(2)
            unique_months = sorted(df['year_month'].unique())
            
            print(f"📅 包含月份: {', '.join(unique_months)}")
            
            # 创建Excel文件并按月份分Sheet
            with pd.ExcelWriter(file_path, engine='openpyxl') as writer:
                total_records = 0
                successful_months = []
                
                for month in unique_months:
                    print(f"\n📅 处理月份: {month}")
                    
                    # 筛选该月份的数据
                    month_df = df[df['year_month'] == month].drop('year_month', axis=1)
                    
                    if len(month_df) > 0:
                        # 清理数据框
                        month_df_clean = self.sanitize_dataframe(month_df)
                        # 写入Excel Sheet
                        sheet_name = self.sanitize_sheet_name(month)
                        month_df_clean.to_excel(writer, sheet_name=sheet_name, index=False)
                        print(f"   ✅ 写入Sheet: {sheet_name} ({len(month_df):,} 行)")
                        total_records += len(month_df)
                        successful_months.append(month)
                    else:
                        print(f"   ⚠️ 月份 {month} 无数据，跳过")
        else:
            # 如果没有月份字段，就写入单个Sheet
            print("⚠️ 数据中未找到月份字段，将写入单个Sheet")
            with pd.ExcelWriter(file_path, engine='openpyxl') as writer:
                df_clean = self.sanitize_dataframe(df)
                df_clean.to_excel(writer, sheet_name='全部数据', index=False)
                total_records = len(df)
                successful_months = ['全部数据']
        
        # 输出结果
        print(f"\n🎉 导出完成!")
        print(f"📁 文件: {filename}")
        print(f"📊 总记录数: {total_records:,}")
        print(f"📂 保存位置: {output_path}")
        if successful_months:
            print(f"✅ 成功导出Sheet: {', '.join(successful_months)}")
        
        return file_path

def main():
    """主函数"""
    try:
        import sys
        sys.path.append('.')
        from maxcompute_downloader import ConfigManager
        
        config_manager = ConfigManager()
        downloader = DateRangeDownloader(config_manager)
        
        print("=" * 50)
        print("📅 MaxCompute按月分Sheet导出工具")
        print("=" * 50)
        
        # 获取用户输入
        start_date = input("开始日期 (格式: 2024-01-01): ").strip()
        
        # 验证日期格式
        try:
            datetime.strptime(start_date, '%Y-%m-%d')
        except ValueError:
            print("❌ 日期格式错误，请使用 YYYY-MM-DD 格式")
            return
        
        base_filename = input("基础文件名 (默认: sales_data): ").strip() or "sales_data"
        
        # 读取SQL模板
        template_file = 'sql/ttl_elem_template.sql'
        try:
            with open(template_file, 'r', encoding='utf-8') as f:
                template_sql = f.read().strip()
        except FileNotFoundError:
            print(f"❌ SQL模板文件不存在: {template_file}")
            return
        
        # 执行导出
        result = downloader.export_single_query_to_excel(
            sql_template=template_sql,
            start_date=start_date,
            base_filename=base_filename
        )
        
        if result:
            print(f"\n🎉 导出成功! 文件路径: {result}")
        
    except Exception as e:
        print(f"❌ 程序出错: {str(e)}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    main()