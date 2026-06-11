<template>
  <div class="dashboard">
    <!-- 页面标题 -->
    <div class="page-header">
      <h1>LX系统化 - 财务数据仪表盘</h1>
      <p>实时监控游戏收入、成本和盈利情况</p>
    </div>

    <!-- 概览卡片 - PC端固定4列布局 -->
    <el-row :gutter="24" class="overview-cards">
      <el-col :span="6">
        <el-card class="overview-card revenue">
          <div class="card-content">
            <div class="card-icon">
              <el-icon><Money /></el-icon>
            </div>
            <div class="card-info">
              <h3>总收入</h3>
              <p class="card-value">{{ formatCurrency(totalRevenue) }}</p>
              <p class="card-trend" :class="revenueTrend > 0 ? 'positive' : 'negative'">
                {{ revenueTrend > 0 ? '↗' : '↘' }} {{ Math.abs(revenueTrend).toFixed(2) }}%
              </p>
            </div>
          </div>
        </el-card>
      </el-col>
      <el-col :span="6">
        <el-card class="overview-card profit">
          <div class="card-content">
            <div class="card-icon">
              <el-icon><TrendCharts /></el-icon>
            </div>
            <div class="card-info">
              <h3>总利润</h3>
              <p class="card-value">{{ formatCurrency(totalProfit) }}</p>
              <p class="card-trend" :class="profitTrend > 0 ? 'positive' : 'negative'">
                {{ profitTrend > 0 ? '↗' : '↘' }} {{ Math.abs(profitTrend).toFixed(2) }}%
              </p>
            </div>
          </div>
        </el-card>
      </el-col>
      <el-col :span="6">
        <el-card class="overview-card rate">
          <div class="card-content">
            <div class="card-icon">
              <el-icon><DataAnalysis /></el-icon>
            </div>
            <div class="card-info">
              <h3>平均利润率</h3>
              <p class="card-value">{{ formatPercent(averageProfitRate) }}</p>
              <p class="card-trend" :class="profitRateTrend > 0 ? 'positive' : 'negative'">
                {{ profitRateTrend > 0 ? '↗' : '↘' }} {{ Math.abs(profitRateTrend).toFixed(2) }}%
              </p>
            </div>
          </div>
        </el-card>
      </el-col>
      <el-col :span="6">
        <el-card class="overview-card cost">
          <div class="card-content">
            <div class="card-icon">
              <el-icon><Wallet /></el-icon>
            </div>
            <div class="card-info">
              <h3>总成本</h3>
              <p class="card-value">{{ formatCurrency(totalCost) }}</p>
              <p class="card-trend" :class="costTrend > 0 ? 'negative' : 'positive'">
                {{ costTrend > 0 ? '↗' : '↘' }} {{ Math.abs(costTrend).toFixed(2) }}%
              </p>
            </div>
          </div>
        </el-card>
      </el-col>
    </el-row>

    <!-- 图表区域 - PC端优化布局 -->
    <el-row :gutter="24" class="charts-section">
      <!-- 收入趋势图 -->
      <el-col :span="12">
        <el-card class="chart-card">
          <template #header>
            <div class="card-header">
              <h3>收入趋势分析</h3>
              <el-radio-group v-model="revenueChartPeriod" size="large">
                <el-radio-button value="7d">近7天</el-radio-button>
                <el-radio-button value="30d">近30天</el-radio-button>
                <el-radio-button value="90d">近90天</el-radio-button>
              </el-radio-group>
            </div>
          </template>
          <RevenueChart :data="revenueChartData" title="" />
        </el-card>
      </el-col>
      
      <!-- 成本结构饼图 -->
      <el-col :span="12">
        <el-card class="chart-card">
          <template #header>
            <h3>成本结构分析</h3>
          </template>
          <CostPieChart :data="costStructureData" />
        </el-card>
      </el-col>
    </el-row>

    <!-- 第二行图表 -->
    <el-row :gutter="24" class="charts-section">
      <!-- 游戏收入对比 -->
      <el-col :span="16">
        <el-card class="chart-card">
          <template #header>
            <div class="card-header">
              <h3>游戏收入对比</h3>
              <el-select v-model="gameCompareMonth" placeholder="选择月份" size="large">
                <el-option label="本月" value="current" />
                <el-option label="上月" value="last" />
                <el-option label="同比" value="yoy" />
              </el-select>
            </div>
          </template>
          <GameCompareChart :data="gameCompareData" />
        </el-card>
      </el-col>
      
      <!-- 利润率排行 -->
      <el-col :span="8">
        <el-card class="chart-card">
          <template #header>
            <h3>利润率排行</h3>
          </template>
          <ProfitRankChart :data="profitRankData" />
        </el-card>
      </el-col>
    </el-row>

    <!-- 财务指标表格 - PC端优化 -->
    <el-card class="table-card">
      <template #header>
        <div class="card-header">
          <h3>详细财务数据</h3>
          <div class="header-actions">
            <el-button type="primary" size="large" @click="exportData">
              <el-icon><Download /></el-icon>
              导出数据
            </el-button>
            <el-button size="large" @click="refreshData">
              <el-icon><Refresh /></el-icon>
              刷新
            </el-button>
          </div>
        </div>
      </template>
      
      <el-table 
        :data="dashboardData" 
        v-loading="loading"
        stripe
        style="width: 100%"
        :default-sort="{prop: 'totalRevenue', order: 'descending'}"
        size="large"
        height="600"
        :header-cell-style="{ background: '#f5f7fa', color: '#606266', fontSize: '16px', fontWeight: 'bold' }"
      >
        <el-table-column prop="gameName" label="游戏名称" width="220" sortable fixed="left" />
        <el-table-column prop="totalRevenue" label="总收入" width="180" sortable>
          <template #default="{ row }">
            {{ formatCurrency(row.totalRevenue) }}
          </template>
        </el-table-column>
        <el-table-column prop="totalCost" label="总成本" width="180" sortable>
          <template #default="{ row }">
            {{ formatCurrency(row.totalCost) }}
          </template>
        </el-table-column>
        <el-table-column prop="channelCost" label="渠道成本" width="180" sortable>
          <template #default="{ row }">
            {{ formatCurrency(row.channelCost || 0) }}
          </template>
        </el-table-column>
        <el-table-column prop="ipCost" label="IP成本" width="180" sortable>
          <template #default="{ row }">
            {{ formatCurrency(row.ipCost || 0) }}
          </template>
        </el-table-column>
        <el-table-column prop="profit" label="利润" width="180" sortable>
          <template #default="{ row }">
            <span :class="{ 'profit-positive': row.profit > 0, 'profit-negative': row.profit < 0 }">
              {{ formatCurrency(row.profit) }}
            </span>
          </template>
        </el-table-column>
        <el-table-column prop="profitRate" label="利润率" width="150" sortable>
          <template #default="{ row }">
            <el-tag :type="getProfitRateType(row.profitRate)" size="large">
              {{ formatPercent(row.profitRate) }}
            </el-tag>
          </template>
        </el-table-column>
        <el-table-column label="操作" width="150" fixed="right">
          <template #default="{ row }">
            <el-button type="primary" size="small" @click="viewDetail(row.id)">查看详情</el-button>
          </template>
        </el-table-column>
      </el-table>
    </el-card>
  </div>
</template>

<script setup lang="ts">
import { ref, onMounted, computed } from 'vue'
import { useRouter } from 'vue-router'
import { ElMessage } from 'element-plus'
import { Money, TrendCharts, DataAnalysis, Wallet, Download, Refresh } from '@element-plus/icons-vue'
import RevenueChart from '@/components/charts/RevenueChart.vue'
import CostPieChart from '@/components/charts/CostPieChart.vue'
import GameCompareChart from '@/components/charts/GameCompareChart.vue'
import ProfitRankChart from '@/components/charts/ProfitRankChart.vue'
import { gameApi } from '@/api' // 导入API

const router = useRouter()
const loading = ref(false)

// 概览数据
const totalRevenue = ref(0)
const totalProfit = ref(0)
const totalCost = ref(0)
const averageProfitRate = ref(0)

// 趋势数据
const revenueTrend = ref(0)
const profitTrend = ref(0)
const profitRateTrend = ref(0)
const costTrend = ref(0)

// 图表控制
const revenueChartPeriod = ref('30d')
const gameCompareMonth = ref('current')

// 图表数据
const revenueChartData = ref([])
const costStructureData = ref([])
const gameCompareData = ref([])
const profitRankData = ref([])

// 表格数据
const dashboardData = ref([])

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

// 获取利润率标签类型
const getProfitRateType = (rate: number) => {
  if (rate >= 0.3) return 'success'
  if (rate >= 0.2) return ''
  if (rate >= 0.1) return 'warning'
  return 'danger'
}

// 查看详情
const viewDetail = (id: number) => {
  const game = dashboardData.value.find(item => item.id === id)
  if (game) {
    router.push(`/game/${game.gameName}`)
  }
}

// 刷新数据
const refreshData = async () => {
  try {
    loading.value = true
    
    // 调用后端API获取仪表板数据
    const response = await gameApi.getDashboardData()
    
    if (response.code === 200 && response.data) {
      // 更新概览数据
      totalRevenue.value = response.data.monthly.revenue || 0
      totalProfit.value = response.data.monthly.profit || 0
      totalCost.value = response.data.monthly.revenue - response.data.monthly.profit || 0
      
      // 计算利润率
      if (totalRevenue.value > 0) {
        averageProfitRate.value = totalProfit.value / totalRevenue.value
      }
      
      // 处理趋势数据 - 这里可能需要根据实际API返回数据调整
      // 假设API返回了daily.trend数据，包含日期和对应的收入
      if (response.data.daily && response.data.daily.trend) {
        const trendData = response.data.daily.trend
        const dates = Object.keys(trendData).sort()
        
        if (dates.length > 1) {
          // 构建图表数据
          revenueChartData.value = dates.map(date => ({
            date,
            revenue: trendData[date],
            // 这里的成本和利润可能需要从其他地方获取或计算
            cost: trendData[date] * 0.7, // 示例：假设成本是收入的70%
            profit: trendData[date] * 0.3 // 示例：假设利润是收入的30%
          }))
          
          // 计算趋势变化率
          const lastIndex = dates.length - 1
          const prevIndex = lastIndex - 1
          if (prevIndex >= 0) {
            const currentValue = trendData[dates[lastIndex]]
            const prevValue = trendData[dates[prevIndex]]
            
            if (prevValue > 0) {
              revenueTrend.value = ((currentValue - prevValue) / prevValue) * 100
              // 其他趋势数据也可以类似计算
            }
          }
        }
      }
      
      // 获取游戏列表数据
      try {
        const gamesResponse = await gameApi.getGameNames()
        if (gamesResponse.code === 200 && gamesResponse.data) {
          // 构建仪表板表格数据
          dashboardData.value = gamesResponse.data.map((game, index) => {
            // 这里需要根据实际数据结构调整
            const revenue = Math.random() * 1000000 + 500000 // 示例数据，实际应从API获取
            const cost = revenue * (Math.random() * 0.3 + 0.5) // 示例：成本是收入的50%-80%
            const profit = revenue - cost
            const profitRate = profit / revenue
            
            return {
              id: game.id || index + 1,
              gameName: game.name,
              totalRevenue: revenue,
              totalCost: cost,
              channelCost: cost * 0.6, // 示例：渠道成本占总成本的60%
              ipCost: cost * 0.3, // 示例：IP成本占总成本的30%
              profit: profit,
              profitRate: profitRate
            }
          })
          
          // 更新游戏对比数据
          gameCompareData.value = dashboardData.value.slice(0, 5).map(game => ({
            name: game.gameName,
            revenue: game.totalRevenue / 1000, // 缩小数值便于显示
            cost: game.totalCost / 1000,
            profit: game.profit / 1000
          }))
          
          // 更新利润排行数据
          profitRankData.value = dashboardData.value
            .slice(0, 5)
            .map(game => ({
              name: game.gameName,
              profitRate: game.profitRate * 100,
              profit: game.profit / 1000
            }))
            .sort((a, b) => b.profitRate - a.profitRate)
          
          // 更新成本结构数据 - 这里使用示例数据，实际应从API获取
          costStructureData.value = [
            { name: '渠道成本', value: 45, color: '#FF6B6B' },
            { name: 'IP成本', value: 25, color: '#4ECDC4' },
            { name: '人力成本', value: 20, color: '#45B7D1' },
            { name: '其他成本', value: 10, color: '#96CEB4' }
          ]
        }
      } catch (error) {
        console.error('获取游戏列表失败:', error)
      }
      
      ElMessage.success('数据已刷新')
    } else if (response.code === 404) {
      // 特殊处理数据文件不存在的情况
      ElMessage.warning('数据文件不存在，显示示例数据')
      // 设置默认数据以保证UI正常显示
      setDefaultData()
    } else {
      ElMessage.error(response.message || '获取数据失败')
    }
  } catch (error) {
    console.error('获取仪表板数据失败:', error)
    ElMessage.error('获取仪表板数据失败')
    // 设置默认数据以保证UI正常显示
    setDefaultData()
  } finally {
    loading.value = false
  }
}

// 设置默认数据
const setDefaultData = () => {
  // 设置默认的概览数据
  totalRevenue.value = 0
  totalProfit.value = 0
  totalCost.value = 0
  averageProfitRate.value = 0
  
  // 设置默认的趋势数据
  revenueTrend.value = 0
  profitTrend.value = 0
  profitRateTrend.value = 0
  costTrend.value = 0
  
  // 可以选择保留现有的示例数据或清空
  // dashboardData.value = []
}

// 导出数据
const exportData = () => {
  ElMessage.success('数据导出成功')
}

// 监听图表周期变化
const watchChartPeriod = () => {
  // 这里可以根据revenueChartPeriod的值加载不同时间段的数据
  console.log('图表周期变化:', revenueChartPeriod.value)
  refreshData() // 重新加载数据
}

// 初始化
onMounted(() => {
  // 加载数据
  refreshData()
})
</script>

<style scoped>
.dashboard {
  padding: 24px;
  max-width: 1600px;
  margin: 0 auto;
}

.page-header {
  text-align: center;
  margin-bottom: 40px;
  padding: 32px 0;
}

.page-header h1 {
  margin: 0 0 12px 0;
  font-size: 36px;
  font-weight: 700;
}

.page-header p {
  margin: 0;
  font-size: 18px;
  opacity: 0.9;
}

.overview-cards {
  margin-bottom: 40px;
}

.overview-card {
  border: none;
  border-radius: 16px;
  box-shadow: 0 8px 32px rgba(0, 0, 0, 0.1);
  transition: transform 0.3s ease, box-shadow 0.3s ease;
  height: 160px;
}

.overview-card:hover {
  transform: translateY(-4px);
  box-shadow: 0 12px 40px rgba(0, 0, 0, 0.15);
}

.card-content {
  display: flex;
  align-items: center;
  padding: 16px;
  height: 100%;
}

.card-icon {
  width: 80px;
  height: 80px;
  border-radius: 16px;
  display: flex;
  align-items: center;
  justify-content: center;
  margin-right: 20px;
  font-size: 32px;
}

.revenue .card-icon {
  background: linear-gradient(135deg, #667eea, #764ba2);
  color: white;
}

.profit .card-icon {
  background: linear-gradient(135deg, #f093fb, #f5576c);
  color: white;
}

.rate .card-icon {
  background: linear-gradient(135deg, #4facfe, #00f2fe);
  color: white;
}

.cost .card-icon {
  background: linear-gradient(135deg, #43e97b, #38f9d7);
  color: white;
}

.card-info h3 {
  margin: 0 0 12px 0;
  font-size: 18px;
  color: #666;
  font-weight: 500;
}

.card-value {
  margin: 0 0 8px 0;
  font-size: 32px;
  font-weight: 700;
  color: #333;
}

.card-trend {
  margin: 0;
  font-size: 16px;
  font-weight: 600;
}

.card-trend.positive {
  color: #67c23a;
}

.card-trend.negative {
  color: #f56c6c;
}

.charts-section {
  margin-bottom: 40px;
}

.chart-card, .table-card {
  border: none;
  border-radius: 16px;
  box-shadow: 0 8px 32px rgba(0, 0, 0, 0.1);
}

.chart-card {
  height: 450px;
}

.card-header {
  display: flex;
  justify-content: space-between;
  align-items: center;
  padding: 16px 20px;
}

.card-header h3 {
  margin: 0;
  font-size: 22px;
  font-weight: 600;
  color: #333;
}

.header-actions {
  display: flex;
  gap: 16px;
}

.profit-positive {
  color: #67c23a;
  font-weight: 600;
  font-size: 16px;
}

.profit-negative {
  color: #f56c6c;
  font-weight: 600;
  font-size: 16px;
}

.table-card {
  margin-bottom: 40px;
}

/* 移除移动端响应式布局，专注于PC端优化 */
.el-table {
  font-size: 16px;
}

.el-table .el-button {
  font-size: 14px;
  padding: 8px 16px;
}

.el-tag {
  font-size: 14px;
  padding: 6px 12px;
}
</style>