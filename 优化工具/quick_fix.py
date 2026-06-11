#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
快速修复脚本 - 批量更新现有脚本使用优化的Parquet保存工具
"""

import os
import re
import shutil
from pathlib import Path

def find_parquet_save_patterns(file_path):
    """查找文件中的Parquet保存模式"""
    patterns = [
        r'\.to_parquet\([^)]+\)',
        r'retry_operation\([^)]*to_parquet[^)]*\)',
        r'merged_data\.to_parquet',
        r'df\.to_parquet'
    ]
    
    with open(file_path, 'r', encoding='utf-8') as f:
        content = f.read()
    
    found_patterns = []
    for pattern in patterns:
        matches = re.findall(pattern, content)
        if matches:
            found_patterns.extend(matches)
    
    return found_patterns

def create_backup(file_path):
    """创建备份文件"""
    backup_path = f"{file_path}.backup"
    shutil.copy2(file_path, backup_path)
    print(f"✅ 已创建备份: {backup_path}")
    return backup_path

def update_script_with_optimizer(file_path):
    """更新脚本使用优化工具"""
    with open(file_path, 'r', encoding='utf-8') as f:
        content = f.read()
    
    # 检查是否已经包含优化工具
    if 'parquet_optimizer' in content:
        print(f"⚠️ {file_path} 已经包含优化工具")
        return False
    
    # 查找Parquet保存代码
    patterns = find_parquet_save_patterns(file_path)
    if not patterns:
        print(f"⚠️ {file_path} 未找到Parquet保存代码")
        return False
    
    # 创建备份
    backup_path = create_backup(file_path)
    
    # 添加优化工具导入
    import_section = '''
# 优化工具导入
try:
    import sys
    sys.path.append('/Users/yuqingchen/Desktop/LX系统化/优化工具')
    from parquet_optimizer import ParquetOptimizer
    OPTIMIZER_AVAILABLE = True
except ImportError:
    OPTIMIZER_AVAILABLE = False
'''
    
    # 在文件开头添加导入
    if 'import' in content:
        # 找到最后一个import语句的位置
        import_lines = content.split('\n')
        last_import_idx = 0
        for i, line in enumerate(import_lines):
            if line.strip().startswith('import ') or line.strip().startswith('from '):
                last_import_idx = i
        
        # 在最后一个import后插入
        import_lines.insert(last_import_idx + 1, import_section)
        content = '\n'.join(import_lines)
    
    # 替换Parquet保存代码
    old_pattern = r'retry_operation\(lambda: ([^)]+)\.to_parquet\(([^)]+)\)\)'
    new_replacement = r'''# 使用优化的Parquet保存工具
            if OPTIMIZER_AVAILABLE:
                optimizer = ParquetOptimizer(max_retries=5, base_timeout=30)
                parquet_success = optimizer.save_parquet_chunked(\1, \2, chunk_size=100000)
                if not parquet_success:
                    print('❌ Parquet文件保存失败')
            else:
                retry_operation(lambda: \1.to_parquet(\2))'''
    
    content = re.sub(old_pattern, new_replacement, content)
    
    # 保存更新后的文件
    with open(file_path, 'w', encoding='utf-8') as f:
        f.write(content)
    
    print(f"✅ 已更新 {file_path}")
    return True

def main():
    """主函数"""
    script_dir = "/Users/yuqingchen/Desktop/LX系统化/脚本"
    
    # 查找所有Python脚本
    python_files = []
    for root, dirs, files in os.walk(script_dir):
        for file in files:
            if file.endswith('.py'):
                python_files.append(os.path.join(root, file))
    
    print(f"找到 {len(python_files)} 个Python脚本")
    
    updated_count = 0
    for file_path in python_files:
        try:
            if update_script_with_optimizer(file_path):
                updated_count += 1
        except Exception as e:
            print(f"❌ 更新 {file_path} 失败: {str(e)}")
    
    print(f"\n✅ 更新完成，共更新了 {updated_count} 个脚本")
    print("💡 建议先测试更新后的脚本，如有问题可以使用备份文件恢复")

if __name__ == "__main__":
    main()
