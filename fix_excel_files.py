#!/usr/bin/env python3
"""
Excel文件修复工具
用于清除macOS扩展属性，解决Excel无法打开文件的问题
"""
import os
import subprocess
import glob
import sys

def fix_excel_files(directory=None):
    """
    修复指定目录或桌面上的Excel文件
    
    Args:
        directory: 要修复的目录路径，默认为桌面
    """
    if directory is None:
        directory = os.path.expanduser("~/Desktop")
    
    print(f"正在扫描目录: {directory}")
    
    # 查找所有Excel文件
    excel_patterns = [
        os.path.join(directory, "*.xlsx"),
        os.path.join(directory, "*.xls")
    ]
    
    excel_files = []
    for pattern in excel_patterns:
        excel_files.extend(glob.glob(pattern))
    
    if not excel_files:
        print("未找到Excel文件")
        return
    
    print(f"找到 {len(excel_files)} 个Excel文件:")
    for file in excel_files:
        print(f"  - {os.path.basename(file)}")
    
    # 修复每个文件
    fixed_count = 0
    for file_path in excel_files:
        try:
            print(f"\n正在修复: {os.path.basename(file_path)}")
            
            # 清除所有扩展属性
            result = subprocess.run(
                ['xattr', '-c', file_path], 
                check=False, 
                capture_output=True, 
                text=True
            )
            
            if result.returncode == 0:
                print(f"  ✅ 已清除扩展属性")
                fixed_count += 1
            else:
                print(f"  ⚠️  清除扩展属性时出现警告: {result.stderr}")
                
        except Exception as e:
            print(f"  ❌ 修复失败: {e}")
    
    print(f"\n修复完成！成功修复 {fixed_count}/{len(excel_files)} 个文件")
    
    if fixed_count > 0:
        print("\n现在可以尝试用Excel打开这些文件了。")

def main():
    """主函数"""
    print("Excel文件修复工具")
    print("=" * 50)
    
    if len(sys.argv) > 1:
        # 如果提供了目录参数
        target_dir = sys.argv[1]
        if not os.path.exists(target_dir):
            print(f"错误: 目录不存在: {target_dir}")
            sys.exit(1)
        fix_excel_files(target_dir)
    else:
        # 默认修复桌面文件
        fix_excel_files()
    
    print("\n使用方法:")
    print("  python3 fix_excel_files.py                    # 修复桌面文件")
    print("  python3 fix_excel_files.py /path/to/directory  # 修复指定目录文件")

if __name__ == "__main__":
    main()

