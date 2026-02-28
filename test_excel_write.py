#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
测试 Excel 写入问题的诊断脚本
"""

import pandas as pd
import re
import os

def sanitize_sheet_name(sheet_name, max_length=31):
    """清理工作表名称"""
    illegal_chars = r'[\[\]:*?/\\]'
    cleaned = re.sub(illegal_chars, '_', str(sheet_name))
    if len(cleaned) > max_length:
        cleaned = cleaned[:max_length]
    if not cleaned or cleaned.isspace():
        cleaned = 'Sheet'
    return cleaned

def sanitize_dataframe(df):
    """清理数据框中的非法Excel字符"""
    # 检查每一列
    for col in df.columns:
        if df[col].dtype == 'object':  # 字符串列
            # 替换Excel不允许的字符
            df[col] = df[col].astype(str).str.replace(r'[\x00-\x08\x0B\x0C\x0E-\x1F]', '', regex=True)
    return df

def test_excel_write():
    """测试写入 Excel"""
    
    # 创建测试数据 - 包含可能导致问题的内容
    test_data = {
        'address': ['内蒙 胜利办安全局综合楼112号', '北京市朝阳区建国路1号', '上海市浦东新区世纪大道88号'],
        'shop_name': ['店铺1', '店铺2[禁止]', '店铺3*通配符'],
        'amount': [100, 200, 300],
    }
    
    df = pd.DataFrame(test_data)
    
    print("=" * 60)
    print("测试数据:")
    print(df)
    print("=" * 60)
    
    # 清理数据框
    df_cleaned = sanitize_dataframe(df.copy())
    
    print("\n清理后的数据:")
    print(df_cleaned)
    print("=" * 60)
    
    # 测试工作表名称清理
    test_sheet_names = [
        '内蒙 胜利办安全局综合楼112号',
        'Sheet[1]',
        'Month:2026-01',
        'Data*Test',
        'Path/To/File',
        'Normal Sheet',
        'A' * 50,  # 超长名称
    ]
    
    print("\n工作表名称清理测试:")
    for name in test_sheet_names:
        cleaned = sanitize_sheet_name(name)
        print(f"  '{name}' -> '{cleaned}'")
    print("=" * 60)
    
    # 尝试写入 Excel
    output_dir = 'test_output'
    os.makedirs(output_dir, exist_ok=True)
    
    test_files = [
        ('test_normal.xlsx', 'normal_sheet', df_cleaned),
        ('test_chinese.xlsx', '中文表名', df_cleaned),
        ('test_special.xlsx', '特殊[字]符', df_cleaned),
    ]
    
    print("\nExcel 写入测试:")
    
    try:
        import openpyxl
        print(f"✅ openpyxl 版本: {openpyxl.__version__}")
    except Exception as e:
        print(f"❌ openpyxl 导入失败: {e}")
    
    for filename, sheet_name, data in test_files:
        file_path = os.path.join(output_dir, filename)
        
        try:
            # 清理工作表名称
            safe_sheet_name = sanitize_sheet_name(sheet_name)
            
            print(f"\n  正在写入: {filename}")
            print(f"    Sheet 名称: '{sheet_name}' -> '{safe_sheet_name}'")
            
            with pd.ExcelWriter(file_path, engine='openpyxl') as writer:
                data.to_excel(writer, sheet_name=safe_sheet_name, index=False)
            
            print(f"  ✅ 成功: {file_path}")
            
        except Exception as e:
            print(f"  ❌ 失败: {str(e)}")
            print(f"     错误类型: {type(e).__name__}")
    
    print("\n" + "=" * 60)
    print("✅ 测试完成！检查 test_output/ 目录")

if __name__ == '__main__':
    test_excel_write()
