# Parquet文件保存优化指南

## 问题描述
在日数据处理过程中，经常遇到Parquet文件保存超时的问题，特别是处理大量数据时。

## 优化方案

### 1. 智能重试机制
- 指数退避策略：每次重试的等待时间递增
- 动态超时：根据数据量调整超时时间
- 内存监控：在内存使用率过高时进行垃圾回收

### 2. 分块处理
- 大文件分块保存，避免一次性处理过多数据
- 自动合并临时文件
- 内存优化：及时释放不需要的数据

### 3. 数据类型优化
- 自动优化DataFrame的数据类型
- 减少内存占用
- 提高保存速度

## 使用方法

### 基本用法
```python
from parquet_optimizer import ParquetOptimizer

optimizer = ParquetOptimizer(max_retries=5, base_timeout=30)
success = optimizer.save_parquet_chunked(df, 'output.parquet', chunk_size=100000)
```

### 在现有脚本中集成
```python
try:
    # 导入优化工具
    import sys
    sys.path.append('/Users/yuqingchen/Desktop/LX系统化/优化工具')
    from parquet_optimizer import ParquetOptimizer
    
    optimizer = ParquetOptimizer(max_retries=5, base_timeout=30)
    success = optimizer.save_parquet_chunked(df, parquet_path, chunk_size=100000)
    
    if success:
        print('✅ 保存成功')
    else:
        print('❌ 保存失败')
        
except ImportError:
    # 回退到原始方法
    df.to_parquet(parquet_path, engine='pyarrow')
```

## 配置参数

- `max_retries`: 最大重试次数（默认5次）
- `base_timeout`: 基础超时时间（默认30秒）
- `chunk_size`: 分块大小（默认100000行）

## 监控功能

- 内存使用率监控
- 磁盘空间检查
- 详细的日志记录
- 进度跟踪

## 错误处理

- 自动检测超时错误
- 智能重试策略
- 详细的错误信息
- 回退机制
