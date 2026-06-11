// 游戏数据类型
export interface GameData {
  日期: string
  一级游戏名称: string
  全球合并游戏名称: string
  项目损益表游戏名称: string
  是否国服: string
  币种: string
  收入: number
  渠道成本: number
  IP成本: number
  毛利: number
  毛利率: number
}

// 游戏概览数据
export interface GameOverview {
  gameName: string
  totalRevenue: number
  totalCost: number
  profit: number
  profitRate: number
  trend: number[] // 最近7天趋势
}

// 图表数据类型
export interface ChartData {
  date: string
  revenue: number
  cost: number
  profit: number
}

// API响应类型
export interface ApiResponse<T> {
  success: boolean
  data: T
  message?: string
}

// 日报查询参数
export interface DailyReportParams {
  startDate?: string
  endDate?: string
  gameName?: string
  groupBy?: 'date' | 'game' | 'subject'
}

// 月报查询参数
export interface MonthlyReportParams {
  year?: number
  month?: number
  gameName?: string
}