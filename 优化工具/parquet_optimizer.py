#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Parquet文件保存优化工具
解决大文件保存超时问题
"""

import pandas as pd
import pyarrow as pa
import pyarrow.parquet as pq
import time
import logging
import os
import gc
from typing import Callable, Any, Optional
import psutil
import threading
from concurrent.futures import ThreadPoolExecutor
import warnings

# 忽略警告
warnings.filterwarnings('ignore')

class ParquetOptimizer:
    """Parquet文件保存优化器"""
    
    def __init__(self, max_retries: int = 5, base_timeout: int = 30):
        self.max_retries = max_retries
        self.base_timeout = base_timeout
        self.logger = self._setup_logger()
        
    def _setup_logger(self) -> logging.Logger:
        """设置日志记录器"""
        logger = logging.getLogger('ParquetOptimizer')
        logger.setLevel(logging.INFO)
        
        if not logger.handlers:
            handler = logging.StreamHandler()
            formatter = logging.Formatter(
                '%(asctime)s - %(name)s - %(levelname)s - %(message)s'
            )
            handler.setFormatter(formatter)
            logger.addHandler(handler)
        
        return logger
    
    def _get_memory_usage(self) -> float:
        """获取当前内存使用率"""
        return psutil.virtual_memory().percent
    
    def _check_disk_space(self, file_path: str) -> bool:
        """检查磁盘空间是否足够"""
        try:
            statvfs = os.statvfs(os.path.dirname(file_path))
            free_space = statvfs.f_frsize * statvfs.f_bavail
            # 假设需要至少1GB空间
            return free_space > 1024 * 1024 * 1024
        except:
            return True
    
    def _optimize_dataframe(self, df: pd.DataFrame) -> pd.DataFrame:
        """优化DataFrame内存使用"""
        self.logger.info(f"优化前内存使用: {df.memory_usage(deep=True).sum() / 1024**2:.2f} MB")
        
        # 优化数据类型
        for col in df.columns:
            try:
                if df[col].dtype == 'object':
                    # 尝试转换为category类型
                    if df[col].nunique() / len(df) < 0.5:
                        df[col] = df[col].astype('category')
                elif df[col].dtype == 'int64':
                    # 尝试使用更小的整数类型
                    col_min = df[col].min()
                    col_max = df[col].max()
                    if pd.notna(col_min) and pd.notna(col_max):
                        if col_min >= 0:
                            if col_max < 255:
                                df[col] = df[col].astype('uint8')
                            elif col_max < 65535:
                                df[col] = df[col].astype('uint16')
                            elif col_max < 4294967295:
                                df[col] = df[col].astype('uint32')
                elif df[col].dtype == 'float64':
                    # 尝试使用float32
                    col_min = df[col].min()
                    col_max = df[col].max()
                    if pd.notna(col_min) and pd.notna(col_max):
                        if col_min >= -3.4e38 and col_max <= 3.4e38:
                            df[col] = df[col].astype('float32')
                elif df[col].dtype == 'category':
                    # category类型的列，确保转换为字符串
                    try:
                        df[col] = df[col].astype(str).astype('category')
                    except:
                        # 如果转换失败，保持原样
                        pass
            except Exception as e:
                # 如果某列优化失败，跳过并记录日志
                self.logger.warning(f"列 {col} 优化失败: {str(e)}，保持原始类型")
                continue
        
        self.logger.info(f"优化后内存使用: {df.memory_usage(deep=True).sum() / 1024**2:.2f} MB")
        return df
    
    def save_parquet_chunked(self, df: pd.DataFrame, file_path: str, 
                           chunk_size: int = 100000) -> bool:
        """分块保存Parquet文件"""
        try:
            self.logger.info(f"开始分块保存，数据量: {len(df)} 行")
            
            # 检查磁盘空间
            if not self._check_disk_space(file_path):
                self.logger.error("磁盘空间不足")
                return False
            
            # 优化DataFrame
            df = self._optimize_dataframe(df)
            
            # 如果数据量小，直接保存
            if len(df) <= chunk_size:
                return self.save_parquet_with_retry(df, file_path)
            
            # 分块保存
            temp_dir = os.path.dirname(file_path)
            temp_files = []
            
            for i in range(0, len(df), chunk_size):
                chunk = df.iloc[i:i+chunk_size]
                temp_file = os.path.join(temp_dir, f"temp_chunk_{i//chunk_size}.parquet")
                
                self.logger.info(f"保存第 {i//chunk_size + 1} 块，行数: {len(chunk)}")
                
                if not self.save_parquet_with_retry(chunk, temp_file):
                    self.logger.error(f"保存第 {i//chunk_size + 1} 块失败")
                    return False
                
                temp_files.append(temp_file)
                
                # 清理内存
                del chunk
                gc.collect()
            
            # 合并所有临时文件
            self.logger.info("合并临时文件...")
            return self._merge_parquet_files(temp_files, file_path)
            
        except Exception as e:
            self.logger.error(f"分块保存失败: {str(e)}")
            return False
    
    def _merge_parquet_files(self, temp_files: list, output_path: str) -> bool:
        """合并Parquet文件"""
        try:
            # 读取所有临时文件
            tables = []
            for temp_file in temp_files:
                table = pq.read_table(temp_file)
                tables.append(table)
            
            # 合并表
            merged_table = pa.concat_tables(tables)
            
            # 写入最终文件
            pq.write_table(merged_table, output_path)
            
            # 清理临时文件
            for temp_file in temp_files:
                try:
                    os.remove(temp_file)
                except:
                    pass
            
            self.logger.info(f"成功合并并保存到: {output_path}")
            return True
            
        except Exception as e:
            self.logger.error(f"合并文件失败: {str(e)}")
            return False
    
    def save_parquet_with_retry(self, df: pd.DataFrame, file_path: str) -> bool:
        """带重试机制的Parquet保存"""
        for attempt in range(self.max_retries):
            try:
                # 检查内存使用率
                memory_usage = self._get_memory_usage()
                if memory_usage > 90:
                    self.logger.warning(f"内存使用率过高: {memory_usage:.1f}%")
                    gc.collect()
                    time.sleep(2)
                
                # 设置超时时间（根据尝试次数递增）
                timeout = self.base_timeout * (2 ** attempt)
                
                self.logger.info(f"第 {attempt + 1} 次尝试保存，超时时间: {timeout}秒")
                
                # 使用线程池执行保存操作
                with ThreadPoolExecutor(max_workers=1) as executor:
                    future = executor.submit(self._save_parquet_sync, df, file_path)
                    
                    try:
                        result = future.result(timeout=timeout)
                        if result:
                            self.logger.info(f"✅ 保存成功: {file_path}")
                            return True
                    except Exception as e:
                        self.logger.warning(f"保存超时或失败: {str(e)}")
                        future.cancel()
                
                # 如果不是最后一次尝试，等待后重试
                if attempt < self.max_retries - 1:
                    wait_time = min(5 * (2 ** attempt), 30)  # 指数退避，最大30秒
                    self.logger.info(f"等待 {wait_time} 秒后重试...")
                    time.sleep(wait_time)
                    
                    # 强制垃圾回收
                    gc.collect()
                
            except Exception as e:
                self.logger.error(f"第 {attempt + 1} 次尝试失败: {str(e)}")
                if attempt == self.max_retries - 1:
                    return False
        
        return False
    
    def _save_parquet_sync(self, df: pd.DataFrame, file_path: str) -> bool:
        """同步保存Parquet文件"""
        try:
            # 确保目录存在
            os.makedirs(os.path.dirname(file_path), exist_ok=True)
            
            # 保存文件
            df.to_parquet(file_path, engine='pyarrow', compression='snappy')
            
            # 验证文件是否保存成功
            if os.path.exists(file_path) and os.path.getsize(file_path) > 0:
                return True
            else:
                return False
                
        except Exception as e:
            self.logger.error(f"同步保存失败: {str(e)}")
            return False
    
    def save_excel_with_retry(self, df: pd.DataFrame, file_path: str) -> bool:
        """带重试机制的Excel保存"""
        for attempt in range(self.max_retries):
            try:
                timeout = self.base_timeout * (2 ** attempt)
                self.logger.info(f"第 {attempt + 1} 次尝试保存Excel，超时时间: {timeout}秒")
                
                with ThreadPoolExecutor(max_workers=1) as executor:
                    future = executor.submit(self._save_excel_sync, df, file_path)
                    
                    try:
                        result = future.result(timeout=timeout)
                        if result:
                            self.logger.info(f"✅ Excel保存成功: {file_path}")
                            return True
                    except Exception as e:
                        self.logger.warning(f"Excel保存超时或失败: {str(e)}")
                        future.cancel()
                
                if attempt < self.max_retries - 1:
                    wait_time = min(5 * (2 ** attempt), 30)
                    self.logger.info(f"等待 {wait_time} 秒后重试...")
                    time.sleep(wait_time)
                    gc.collect()
                
            except Exception as e:
                self.logger.error(f"第 {attempt + 1} 次Excel保存尝试失败: {str(e)}")
                if attempt == self.max_retries - 1:
                    return False
        
        return False
    
    def _save_excel_sync(self, df: pd.DataFrame, file_path: str) -> bool:
        """同步保存Excel文件"""
        try:
            os.makedirs(os.path.dirname(file_path), exist_ok=True)
            
            # 对于大文件，使用openpyxl引擎
            df.to_excel(file_path, index=False, engine='openpyxl')
            
            if os.path.exists(file_path) and os.path.getsize(file_path) > 0:
                return True
            else:
                return False
                
        except Exception as e:
            self.logger.error(f"同步Excel保存失败: {str(e)}")
            return False


def optimized_save_files(df: pd.DataFrame, parquet_path: str, 
                        excel_path: Optional[str] = None,
                        chunk_size: int = 100000) -> dict:
    """
    优化的文件保存函数
    
    Args:
        df: 要保存的DataFrame
        parquet_path: Parquet文件路径
        excel_path: Excel文件路径（可选）
        chunk_size: 分块大小
    
    Returns:
        dict: 保存结果
    """
    optimizer = ParquetOptimizer()
    results = {}
    
    # 保存Parquet文件
    print(f"开始保存Parquet文件: {parquet_path}")
    results['parquet'] = optimizer.save_parquet_chunked(df, parquet_path, chunk_size)
    
    # 保存Excel文件（如果指定）
    if excel_path:
        print(f"开始保存Excel文件: {excel_path}")
        results['excel'] = optimizer.save_excel_with_retry(df, excel_path)
    
    return results


# 使用示例
if __name__ == "__main__":
    # 创建测试数据
    import numpy as np
    
    test_data = {
        'date': pd.date_range('2024-01-01', periods=500000, freq='D'),
        'value': np.random.randn(500000),
        'category': np.random.choice(['A', 'B', 'C'], 500000)
    }
    
    df = pd.DataFrame(test_data)
    
    # 使用优化器保存
    optimizer = ParquetOptimizer()
    
    parquet_path = '/tmp/test_optimized.parquet'
    excel_path = '/tmp/test_optimized.xlsx'
    
    # 保存Parquet
    parquet_success = optimizer.save_parquet_chunked(df, parquet_path)
    print(f"Parquet保存结果: {parquet_success}")
    
    # 保存Excel
    excel_success = optimizer.save_excel_with_retry(df, excel_path)
    print(f"Excel保存结果: {excel_success}")


