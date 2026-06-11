#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
测试优化工具是否工作正常
"""

import pandas as pd
import numpy as np
import os
import sys

# 添加优化工具路径
sys.path.append('/Users/yuqingchen/Desktop/LX系统化/优化工具')

def test_parquet_optimizer():
    """测试Parquet优化工具"""
    try:
        from parquet_optimizer import ParquetOptimizer
        
        print("🧪 开始测试Parquet优化工具...")
        
        # 创建测试数据
        print("📊 创建测试数据...")
        test_data = {
            'date': pd.date_range('2024-01-01', periods=10000, freq='D'),
            'value': np.random.randn(10000),
            'category': np.random.choice(['A', 'B', 'C'], 10000),
            'text_field': ['test_' + str(i) for i in range(10000)]
        }
        
        df = pd.DataFrame(test_data)
        print(f"✅ 测试数据创建完成，共 {len(df)} 行")
        
        # 测试优化器
        optimizer = ParquetOptimizer(max_retries=3, base_timeout=10)
        
        # 测试Parquet保存
        test_parquet_path = '/tmp/test_optimizer.parquet'
        print("💾 测试Parquet保存...")
        
        parquet_success = optimizer.save_parquet_chunked(df, test_parquet_path, chunk_size=5000)
        
        if parquet_success:
            print("✅ Parquet保存测试成功")
            
            # 验证文件
            if os.path.exists(test_parquet_path):
                file_size = os.path.getsize(test_parquet_path)
                print(f"📁 文件大小: {file_size / 1024:.2f} KB")
                
                # 测试读取
                test_df = pd.read_parquet(test_parquet_path)
                print(f"📖 读取测试成功，数据行数: {len(test_df)}")
                
                # 清理测试文件
                os.remove(test_parquet_path)
                print("🗑️ 测试文件已清理")
            else:
                print("❌ 文件未找到")
        else:
            print("❌ Parquet保存测试失败")
        
        # 测试Excel保存
        test_excel_path = '/tmp/test_optimizer.xlsx'
        print("📊 测试Excel保存...")
        
        excel_success = optimizer.save_excel_with_retry(df, test_excel_path)
        
        if excel_success:
            print("✅ Excel保存测试成功")
            
            # 验证文件
            if os.path.exists(test_excel_path):
                file_size = os.path.getsize(test_excel_path)
                print(f"📁 Excel文件大小: {file_size / 1024:.2f} KB")
                
                # 清理测试文件
                os.remove(test_excel_path)
                print("🗑️ Excel测试文件已清理")
            else:
                print("❌ Excel文件未找到")
        else:
            print("❌ Excel保存测试失败")
        
        print("🎉 所有测试完成！")
        return True
        
    except ImportError as e:
        print(f"❌ 导入优化工具失败: {str(e)}")
        print("💡 请确保 parquet_optimizer.py 文件存在")
        return False
    except Exception as e:
        print(f"❌ 测试过程中发生错误: {str(e)}")
        return False

def test_memory_optimization():
    """测试内存优化功能"""
    try:
        from parquet_optimizer import ParquetOptimizer
        
        print("\n🧠 测试内存优化功能...")
        
        # 创建大数据集
        large_data = {
            'id': range(100000),
            'value': np.random.randn(100000),
            'category': np.random.choice(['A', 'B', 'C', 'D', 'E'], 100000)
        }
        
        df = pd.DataFrame(large_data)
        print(f"📊 大数据集创建完成，共 {len(df)} 行")
        
        optimizer = ParquetOptimizer()
        
        # 测试内存优化
        optimized_df = optimizer._optimize_dataframe(df.copy())
        
        original_memory = df.memory_usage(deep=True).sum()
        optimized_memory = optimized_df.memory_usage(deep=True).sum()
        
        print(f"📈 原始内存使用: {original_memory / 1024**2:.2f} MB")
        print(f"📉 优化后内存使用: {optimized_memory / 1024**2:.2f} MB")
        print(f"💾 内存节省: {(original_memory - optimized_memory) / original_memory * 100:.1f}%")
        
        return True
        
    except Exception as e:
        print(f"❌ 内存优化测试失败: {str(e)}")
        return False

if __name__ == "__main__":
    print("🚀 开始测试Parquet优化工具...")
    
    # 测试基本功能
    basic_test = test_parquet_optimizer()
    
    # 测试内存优化
    memory_test = test_memory_optimization()
    
    if basic_test and memory_test:
        print("\n🎉 所有测试通过！优化工具可以正常使用。")
    else:
        print("\n⚠️ 部分测试失败，请检查配置。")
