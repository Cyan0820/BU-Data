<template>
  <div class="monthly-report">
    <el-form :model="queryForm" inline class="query-form">
      <el-form-item label="游戏名称">
        <el-select v-model="queryForm.gameName" placeholder="请选择游戏" clearable>
          <el-option label="全部" value="" />
          <el-option
            v-for="game in gameNames"
            :key="game.id"
            :label="game.name"
            :value="game.name"
          />
        </el-select>
      </el-form-item>
      <el-form-item label="年份">
        <el-select v-model="queryForm.year" placeholder="请选择年份">
          <el-option
            v-for="year in years"
            :key="year"
            :label="year"
            :value="year"
          />
        </el-select>
      </el-form-item>
      <el-form-item label="月份">
        <el-select v-model="queryForm.month" placeholder="请选择月份" clearable>
          <el-option label="全部" value="" />
          <el-option
            v-for="month in months"
            :key="month.value"
            :label="month.label"
            :value="month.value"
          />
        </el-select>
      </el-form-item>
      <el-form-item>
        <el-button type="primary" @click="fetchData">查询</el-button>
      </el-form-item>
    </el-form>

    <el-table :data="reportData" v-loading="loading" border>
      <el-table-column prop="月份" label="月份" width="120" />
      <el-table-column prop="一级游戏名称" label="游戏名称" width="150" />
      <el-table-column prop="收入" label="收入" width="120" align="right">
        <template #default="{ row }">
          {{ formatNumber(row.收入) }}
        </template>
      </el-table-column>
      <el-table-column prop="渠道成本" label="渠道成本" width="120" align="right">
        <template #default="{ row }">
          {{ formatNumber(row.渠道成本) }}
        </template>
      </el-table-column>
      <el-table-column prop="IP成本" label="IP成本" width="120" align="right">
        <template #default="{ row }">
          {{ formatNumber(row.IP成本) }}
        </template>
      </el-table-column>
      <el-table-column prop="毛利" label="毛利" width="120" align="right">
        <template #default="{ row }">
          {{ formatNumber(row.毛利) }}
        </template>
      </el-table-column>
      <el-table-column prop="毛利率" label="毛利率" width="100" align="right">
        <template #default="{ row }">
          {{ (row.毛利率 * 100).toFixed(2) }}%
        </template>
      </el-table-column>
    </el-table>
  </div>
</template>

<script setup lang="ts">
import { ref, onMounted } from 'vue'
import { gameApi } from '@/api'
import type { GameData } from '@/types'

const loading = ref(false)
const gameNames = ref<any[]>([])
const reportData = ref<GameData[]>([])
const queryForm = ref({
  gameName: '',
  year: new Date().getFullYear(),
  month: ''
})

const years = ref<number[]>([])
const months = ref([
  { label: '1月', value: 1 },
  { label: '2月', value: 2 },
  { label: '3月', value: 3 },
  { label: '4月', value: 4 },
  { label: '5月', value: 5 },
  { label: '6月', value: 6 },
  { label: '7月', value: 7 },
  { label: '8月', value: 8 },
  { label: '9月', value: 9 },
  { label: '10月', value: 10 },
  { label: '11月', value: 11 },
  { label: '12月', value: 12 }
])

const formatNumber = (num: number) => {
  return new Intl.NumberFormat('zh-CN').format(num)
}

const initYears = () => {
  const currentYear = new Date().getFullYear()
  for (let i = currentYear; i >= currentYear - 5; i--) {
    years.value.push(i)
  }
}

const fetchGameNames = async () => {
  try {
    const response = await gameApi.getGameNames()
    console.log('gameNames response', response)
    if (response.code === 200 && response.data) {
      gameNames.value = Array.isArray(response.data) ? response.data : (response.data.list || [])
      console.log('gameNames.value', gameNames.value)
    }
  } catch (error) {
    console.error('获取游戏名称失败:', error)
  }
}

const fetchData = async () => {
  loading.value = true
  try {
    // 只在 month 有值时才传递 month 字段
    const params: any = {
      gameName: queryForm.value.gameName,
      year: queryForm.value.year
    }
    if (queryForm.value.month !== '') {
      params.month = queryForm.value.month
    }
    console.log('fetchData called', params)
    const response = await gameApi.getMonthlyReport(params)
    console.log('response', response)
    if (response.code === 200 && response.data) {
      reportData.value = Array.isArray(response.data) ? response.data : (response.data.list || [])
    }
  } catch (error) {
    console.error('获取月报数据失败:', error)
  } finally {
    loading.value = false
  }
}

onMounted(() => {
  console.log('MonthlyReport mounted')
  initYears()
  fetchGameNames()
  fetchData()
})
</script>

<style scoped>
.monthly-report {
  padding: 20px;
}

.query-form {
  margin-bottom: 20px;
  padding: 20px;
  background: #f5f7fa;
  border-radius: 8px;
}
</style>