import os
import pandas as pd
from flask import Flask, jsonify, request, send_file
from flask_cors import CORS
import json
from pathlib import Path

# 创建Flask应用
app = Flask(__name__)

# 允许跨域请求
# 修改前
# CORS(app, resources={r"/api/*": {"origins": "http://localhost:8080"}})

# 修改后 - 支持前端实际运行的端口
CORS(app, resources={r"/api/*": {"origins": ["http://localhost:5175", "http://localhost:5173", "http://localhost:5174"]}})

# 删除或注释掉这行重复配置
# CORS(app, resources={r"/api/*": {"origins": "http://localhost:8086"}})

# 项目根目录
BASE_DIR = Path('/Users/yuqingchen/Desktop/LX系统化')

# 数据源目录
DATA_DIR = BASE_DIR / '输出中间数据'

# 定义API路由
@app.route('/api/dashboard', methods=['GET'])
def get_dashboard_data():
    """获取仪表盘数据"""
    try:
        # 读取最新的整合数据
        monthly_data_path = DATA_DIR / '月数据' / '不递延固定' / '月数据-第三步-固定成本筛选（考核）.parquet'
        daily_data_path = DATA_DIR / '日数据' / '日数据-第五步-合并处理结果.parquet'
        
        # 检查文件是否存在
        if not monthly_data_path.exists() or not daily_data_path.exists():
            return jsonify({
                'code': 404,
                'message': '数据文件不存在',
                'data': None
            })
        
        # 读取数据
        monthly_data = pd.read_parquet(str(monthly_data_path))
        daily_data = pd.read_parquet(str(daily_data_path))
        
        # 处理数据，获取最近的统计信息
        # 这里简化处理，实际应用中可能需要更复杂的数据处理
        recent_monthly = monthly_data.sort_values('月份', ascending=False).head(3)
        recent_daily = daily_data.sort_values('日期', ascending=False).head(30)
        
        # 构建返回数据
        result = {
            'monthly': {
                'revenue': recent_monthly[recent_monthly['考核科目'] == '收入']['数值'].sum(),
                'profit': recent_monthly[recent_monthly['考核科目'] == '项目利润']['数值'].sum(),
                'games': recent_monthly['一级游戏名称'].nunique()
            },
            'daily': {
                'revenue': recent_daily[recent_daily.apply(lambda row: '财务流水' in row['指标'] if row.get('地区') == 'CN' else '流水' in row['指标'], axis=1)]['数值'].sum(),
                'dau': recent_daily[recent_daily['指标'] == 'DAU']['数值'].mean(),
                'trend': {str(k): v for k, v in recent_daily.groupby('日期')['数值'].sum().to_dict().items()}
            }
        }
        
        return jsonify({
            'code': 200,
            'message': '获取仪表盘数据成功',
            'data': result
        })
    except Exception as e:
        return jsonify({
            'code': 500,
            'message': f'获取仪表盘数据失败: {str(e)}',
            'data': None
        })

@app.route('/api/report/daily/list', methods=['GET'])
def get_daily_report_list():
    """获取日报表列表"""
    try:
        # 获取查询参数
        game = request.args.get('game')
        start_date = request.args.get('startDate')
        end_date = request.args.get('endDate')
        
        # 读取日数据
        daily_data_path = DATA_DIR / '日数据' / '日数据-第五步-合并处理结果.parquet'
        
        if not daily_data_path.exists():
            return jsonify({
                'code': 404,
                'message': '数据文件不存在',
                'data': None
            })
        
        daily_data = pd.read_parquet(str(daily_data_path))
        
        # 应用筛选条件
        if game and game != '全部':
            daily_data = daily_data[daily_data['一级游戏名称'] == game]
        
        if start_date:
            daily_data = daily_data[daily_data['日期'] >= pd.to_datetime(start_date)]
        
        if end_date:
            daily_data = daily_data[daily_data['日期'] <= pd.to_datetime(end_date)]
        
        # 按日期分组汇总数据
        result = daily_data.groupby(['日期', '一级游戏名称', '考核科目'])['数值'].sum().reset_index()
        
        # 转换为JSON格式
        result['日期'] = result['日期'].dt.strftime('%Y-%m-%d')
        result_json = result.to_dict(orient='records')
        
        return jsonify({
            'code': 200,
            'message': '获取日报表列表成功',
            'data': {
                'total': len(result_json),
                'list': result_json
            }
        })
    except Exception as e:
        return jsonify({
            'code': 500,
            'message': f'获取日报表列表失败: {str(e)}',
            'data': None
        })

@app.route('/api/report/monthly/list', methods=['GET'])
def get_monthly_report_list():
    """获取月报表列表"""
    try:
        # 获取查询参数
        game = request.args.get('game')
        year = request.args.get('year')
        month = request.args.get('month')
        
        # 读取月数据
        monthly_data_path = DATA_DIR / '整合数据' / '整合数据-第三步-月度数据整合.parquet'
        
        if not monthly_data_path.exists():
            return jsonify({
                'code': 404,
                'message': '数据文件不存在',
                'data': None
            })
        
        monthly_data = pd.read_parquet(str(monthly_data_path))
        
        # 应用筛选条件
        if game and game != '全部':
            monthly_data = monthly_data[monthly_data['一级游戏名称'] == game]
        
        if year and month:
            target_date = f"{year}年{month}月"
            monthly_data = monthly_data[monthly_data['月份'] == target_date]
        
        # 按月份分组汇总数据
        result = monthly_data.groupby(['月份', '一级游戏名称', '考核科目'])['数值'].sum().reset_index()
        
        # 转换为JSON格式
        result_json = result.to_dict(orient='records')
        
        return jsonify({
            'code': 200,
            'message': '获取月报表列表成功',
            'data': {
                'total': len(result_json),
                'list': result_json
            }
        })
    except Exception as e:
        return jsonify({
            'code': 500,
            'message': f'获取月报表列表失败: {str(e)}',
            'data': None
        })

@app.route('/api/game/all', methods=['GET'])
def get_all_games():
    """获取所有游戏列表"""
    try:
        # 读取整合数据
        monthly_data_path = DATA_DIR / '整合数据' / '整合数据-第三步-月度数据整合.parquet'
        
        if not monthly_data_path.exists():
            return jsonify({
                'code': 404,
                'message': '数据文件不存在',
                'data': None
            })
        
        monthly_data = pd.read_parquet(str(monthly_data_path))
        
        # 获取所有游戏名称
        games = monthly_data['一级游戏名称'].unique().tolist()
        
        # 构建游戏列表
        game_list = [{'id': i+1, 'name': game} for i, game in enumerate(games)]
        
        return jsonify({
            'code': 200,
            'message': '获取游戏列表成功',
            'data': game_list
        })
    except Exception as e:
        return jsonify({
            'code': 500,
            'message': f'获取游戏列表失败: {str(e)}',
            'data': None
        })

@app.route('/api/system/config', methods=['GET'])
def get_system_config():
    """获取系统配置"""
    # 返回系统配置信息
    return jsonify({
        'code': 200,
        'message': '获取系统配置成功',
        'data': {
            'system_name': 'LX数据分析系统',
            'version': '1.0.0',
            'theme': 'light',
            'language': 'zh_CN',
            'data_path': str(DATA_DIR),
            'sidebar_status': 'expanded'
        }
    })

@app.route('/api/user/login', methods=['POST'])
def login():
    """用户登录"""
    # 简单的登录验证
    data = request.get_json()
    username = data.get('username')
    password = data.get('password')
    
    # 这里简化处理，实际应用中应该有更安全的认证机制
    if username == 'admin' and password == 'admin123':
        return jsonify({
            'code': 200,
            'message': '登录成功',
            'data': {
                'token': 'sample_token_123456',
                'user': {
                    'id': 1,
                    'username': username,
                    'name': '管理员',
                    'role': 'admin'
                }
            }
        })
    else:
        return jsonify({
            'code': 401,
            'message': '用户名或密码错误',
            'data': None
        })

# 启动服务器
if __name__ == '__main__':
    app.run(port=5002, debug=True)