import axios from 'axios'
import type { GameData, GameOverview, ApiResponse, DailyReportParams, MonthlyReportParams } from '@/types'

// 创建axios实例
const api = axios.create({
  baseURL: '/api',  // 通过 Vite 代理转发到后端
  timeout: 10000,
  headers: {
    'Content-Type': 'application/json'
  }
})

// 请求拦截器
api.interceptors.request.use(
  (config) => {
    // 可以在这里添加token等认证信息
    return config
  },
  (error) => {
    return Promise.reject(error)
  }
)

// 响应拦截器
api.interceptors.response.use(
  (response) => {
    return response.data
  },
  (error) => {
    console.error('API请求错误:', error)
    return Promise.reject(error)
  }
)

// API接口定义
export const gameApi = {
  // 获取所有游戏名称
  getGameNames(): Promise<ApiResponse<any[]>> {
    return api.get('/api/game/all')
  },

  // 获取日报数据
  getDailyReport(params: DailyReportParams): Promise<ApiResponse<GameData[]>> {
    return api.get('/api/report/daily/list', { params })
  },

  // 获取月报数据
  getMonthlyReport(params: MonthlyReportParams): Promise<ApiResponse<GameData[]>> {
    return api.get('/api/report/monthly/list', { params })
  },

  // 获取仪表板数据
  getDashboardData(): Promise<ApiResponse<GameOverview[]>> {
    return api.get('/api/dashboard')
  },

  // 获取游戏详细数据
  getGameDetail(gameName: string, days: number = 30): Promise<ApiResponse<GameData[]>> {
    return api.get(`/api/game/${encodeURIComponent(gameName)}`, {
      params: { days }
    })
  },

  // 获取系统配置
  getSystemConfig(): Promise<ApiResponse<any>> {
    return api.get('/api/system/config')
  }
}

export default api