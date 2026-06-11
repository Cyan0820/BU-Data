<template>
  <div class="game-detail">
    <el-page-header @back="$router.go(-1)" :content="gameName">
      <template #extra>
        <el-button type="primary" @click="refreshData">
          <el-icon><Refresh /></el-icon>
          刷新数据
        </el-button>
      </template>
    </el-page-header>

    <div class="content-container">
      <el-row :gutter="20">
        <!-- 游戏基本信息 -->
        <el-col :span="24">
          <el-card class="info-card">
            <template #header>
              <div class="card-header">
                <span>游戏详情 - {{ gameName }}</span>
              </div>
            </template>
            
            <el-descriptions :column="3" border>
              <el-descriptions-item label="游戏名称">{{ gameName }}</el-descriptions-item>
              <el-descriptions-item label="总收入">{{ formatCurrency(gameData?.totalRevenue || 0) }}</el-descriptions-item>
              <el-descriptions-item label="总利润">{{ formatCurrency(gameData?.totalProfit || 0) }}</el-descriptions-item>
              <el-descriptions-item label="利润率">{{ formatPercent(gameData?.profitRate || 0) }}</el-descriptions-item>
              <el-descriptions-item label="活跃用户">{{ formatNumber(gameData?.activeUsers || 0) }}</el-descriptions-item>
              <el-descriptions-item label="付费用户">{{ formatNumber(gameData?.payingUsers || 0) }}</el-descriptions-item>
            </el-descriptions>
          </el-card>
        </el-col>
      </el-row>

      <el-row :gutter="20" style="margin-top: 20px;">
        <!-- 收入趋势图 -->
        <el-col :span="12">
          <el-card>
            <template #header>
              <span>收入趋势</span>
            </template>
            <div ref="revenueChart" style="height: 300px;"></div>
          </el-card>
        </el-col>

        <!-- 利润趋势图 -->
        <el-col :span="12">
          <el-card>
            <template #header>
              <span>利润趋势</span>
            </template>
            <div ref="profitChart" style="height: 300px;"></div>
          </el-card>
        </el-col>
      </el-row>

      <el-row :gutter="20" style="margin-top: 20px;">
        <!-- 用户数据表格 -->
        <el-col :span="24">
          <el-card>
            <template #header>
              <span>历史数据</span>
            </template>
            <el-table :data="historicalData" v-loading="loading">
              <el-table-column prop="date" label="日期" width="120" />
              <el-table-column prop="revenue" label="收入" width="120">
                <template #default="{ row }">
                  {{ formatCurrency(row.revenue) }}
                </template>
              </el-table-column>
              <el-table-column prop="profit" label="利润" width="120">
                <template #default="{ row }">
                  {{ formatCurrency(row.profit) }}
                </template>
              </el-table-column>
              <el-table-column prop="profitRate" label="利润率" width="100">
                <template #default="{ row }">
                  {{ formatPercent(row.profitRate) }}
                </template>
              </el-table-column>
              <el-table-column prop="activeUsers" label="活跃用户" width="120">
                <template #default="{ row }">
                  {{ formatNumber(row.activeUsers) }}
                </template>
              </el-table-column>
              <el-table-column prop="payingUsers" label="付费用户" width="120">
                <template #default="{ row }">
                  {{ formatNumber(row.payingUsers) }}
                </template>
              </el-table-column>
            </el-table>
          </el-card>
        </el-col>
      </el-row>
    </div>
  </div>
</template>

<script setup lang="ts">
import { ref, onMounted, nextTick } from 'vue'
import { useRoute } from 'vue-router'
import { ElMessage } from 'element-plus'
import { Refresh } from '@element-plus/icons-vue'
import * as echarts from 'echarts'
import { gameApi } from '@/api'
import type { GameData } from '@/types'

const route = useRoute()
const gameName = ref(route.params.gameName as string)
const loading = ref(false)
const gameData = ref<GameData | null>(null)
const historicalData = ref<any[]>([])

const revenueChart = ref<HTMLElement>()
const profitChart = ref<HTMLElement>()

// 格式化函数
const formatCurrency = (value: number) => {
  return new Intl.NumberFormat('zh-CN', {
    style: 'currency',
    currency: 'CNY',
    minimumFractionDigits: 0,
    maximumFractionDigits: 0
  }).format(value)
}

const formatPercent = (value: number) => {
  return (value * 100).toFixed(2) + '%'
}

const formatNumber = (value: number) => {
  return new Intl.NumberFormat('zh-CN').format(value)
}

// 初始化图表
const initCharts = async () => {
  await nextTick()
  
  if (revenueChart.value) {
    const revenueChartInstance = echarts.init(revenueChart.value)
    const revenueOption = {
      title: {
        text: '收入趋势',
        left: 'center'
      },
      tooltip: {
        trigger: 'axis',
        formatter: (params: any) => {
          const data = params[0]
          return `${data.name}<br/>收入: ${formatCurrency(data.value)}`
        }
      },
      xAxis: {
        type: 'category',
        data: historicalData.value.map(item => item.date)
      },
      yAxis: {
        type: 'value',
        axisLabel: {
          formatter: (value: number) => formatCurrency(value)
        }
      },
      series: [{
        data: historicalData.value.map(item => item.revenue),
        type: 'line',
        smooth: true,
        itemStyle: {
          color: '#409EFF'
        }
      }]
    }
    revenueChartInstance.setOption(revenueOption)
  }

  if (profitChart.value) {
    const profitChartInstance = echarts.init(profitChart.value)
    const profitOption = {
      title: {
        text: '利润趋势',
        left: 'center'
      },
      tooltip: {
        trigger: 'axis',
        formatter: (params: any) => {
          const data = params[0]
          return `${data.name}<br/>利润: ${formatCurrency(data.value)}`
        }
      },
      xAxis: {
        type: 'category',
        data: historicalData.value.map(item => item.date)
      },
      yAxis: {
        type: 'value',
        axisLabel: {
          formatter: (value: number) => formatCurrency(value)
        }
      },
      series: [{
        data: historicalData.value.map(item => item.profit),
        type: 'line',
        smooth: true,
        itemStyle: {
          color: '#67C23A'
        }
      }]
    }
    profitChartInstance.setOption(profitOption)
  }
}

// 获取游戏数据
const fetchGameData = async () => {
  try {
    loading.value = true
    
    // 获取游戏基本信息
    const gameResponse = await gameApi.getGameDetail(gameName.value)
    gameData.value = gameResponse.data
    
    // 获取历史数据
    const historyResponse = await gameApi.getGameHistory(gameName.value)
    historicalData.value = historyResponse.data
    
    // 初始化图表
    await initCharts()
    
  } catch (error) {
    console.error('获取游戏数据失败:', error)
    ElMessage.error('获取游戏数据失败')
  } finally {
    loading.value = false
  }
}

// 刷新数据
const refreshData = () => {
  fetchGameData()
}

onMounted(() => {
  fetchGameData()
})
</script>

<style scoped>
.game-detail {
  padding: 20px;
}

.content-container {
  margin-top: 20px;
}

.info-card {
  margin-bottom: 20px;
}

.card-header {
  display: flex;
  justify-content: space-between;
  align-items: center;
}
</style>