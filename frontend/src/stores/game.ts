import { defineStore } from 'pinia'
import { ref, computed } from 'vue'
import type { GameData, GameOverview } from '@/types'
import { gameApi } from '@/api'

export const useGameStore = defineStore('game', () => {
  // 状态
  const gameNames = ref<any[]>([])
  const dashboardData = ref<GameOverview[]>([])
  const dailyData = ref<GameData[]>([])
  const monthlyData = ref<GameData[]>([])
  const loading = ref(false)
  const error = ref<string | null>(null)

  // 计算属性
  const totalRevenue = computed(() => {
    return dashboardData.value.reduce((sum, game) => sum + game.totalRevenue, 0)
  })

  const totalProfit = computed(() => {
    return dashboardData.value.reduce((sum, game) => sum + game.profit, 0)
  })

  const averageProfitRate = computed(() => {
    if (dashboardData.value.length === 0) return 0
    const totalRate = dashboardData.value.reduce((sum, game) => sum + game.profitRate, 0)
    return totalRate / dashboardData.value.length
  })

  // 动作
  const fetchGameNames = async () => {
    try {
      loading.value = true
      error.value = null
      const response = await gameApi.getGameNames()
      if (response.code === 200 && response.data) {
        gameNames.value = Array.isArray(response.data) ? response.data : (response.data.list || [])
      } else {
        error.value = response.message || '获取游戏名称失败'
      }
    } catch (err) {
      error.value = '网络请求失败'
      console.error('获取游戏名称失败:', err)
    } finally {
      loading.value = false
    }
  }

  const fetchDashboardData = async () => {
    try {
      loading.value = true
      error.value = null
      const response = await gameApi.getDashboardData()
      if (response.success) {
        dashboardData.value = response.data
      } else {
        error.value = response.message || '获取仪表板数据失败'
      }
    } catch (err) {
      error.value = '网络请求失败'
      console.error('获取仪表板数据失败:', err)
    } finally {
      loading.value = false
    }
  }

  const fetchDailyData = async (params: any) => {
    try {
      loading.value = true
      error.value = null
      const response = await gameApi.getDailyReport(params)
      if (response.success) {
        dailyData.value = response.data
      } else {
        error.value = response.message || '获取日报数据失败'
      }
    } catch (err) {
      error.value = '网络请求失败'
      console.error('获取日报数据失败:', err)
    } finally {
      loading.value = false
    }
  }

  const fetchMonthlyData = async (params: any) => {
    try {
      loading.value = true
      error.value = null
      const response = await gameApi.getMonthlyReport(params)
      if (response.success) {
        monthlyData.value = response.data
      } else {
        error.value = response.message || '获取月报数据失败'
      }
    } catch (err) {
      error.value = '网络请求失败'
      console.error('获取月报数据失败:', err)
    } finally {
      loading.value = false
    }
  }

  return {
    // 状态
    gameNames,
    dashboardData,
    dailyData,
    monthlyData,
    loading,
    error,
    // 计算属性
    totalRevenue,
    totalProfit,
    averageProfitRate,
    // 动作
    fetchGameNames,
    fetchDashboardData,
    fetchDailyData,
    fetchMonthlyData
  }
})