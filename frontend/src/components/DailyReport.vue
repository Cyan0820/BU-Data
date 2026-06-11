<template>
  <div class="daily-report">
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
      <el-form-item label="日期范围">
        <el-date-picker
          v-model="dateRange"
          type="daterange"
          range-separator="至"
          start-placeholder="开始日期"
          end-placeholder="结束日期"
          format="YYYY-MM-DD"
          value-format="YYYY-MM-DD"
        />
      </el-form-item>
      <el-form-item>
        <el-button type="primary" @click="fetchData">查询</el-button>
      </el-form-item>
    </el-form>

    <el-table :data="reportData" v-loading="loading" border>
      <el-table-column prop="日期" label="日期" width="120" />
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
const dateRange = ref<[string, string]>()
const queryForm = ref({
  gameName: ''
})

const formatNumber = (num: number) => {
  return new Intl.NumberFormat('zh-CN').format(num)
}

const fetchGameNames = async () => {
  try {
    const response = await gameApi.getGameNames()
    if (response.code === 200 && response.data) {
      gameNames.value = Array.isArray(response.data) ? response.data : (response.data.list || [])
    }
  } catch (error) {
    console.error('获取游戏名称失败:', error)
  }
}

const fetchData = async () => {
  loading.value = true
  try {
    const params = {
      gameName: queryForm.value.gameName,
      startDate: dateRange.value?.[0],
      endDate: dateRange.value?.[1]
    }
    const response = await gameApi.getDailyReport(params)
    if (response.success) {
      reportData.value = response.data
    }
  } catch (error) {
    console.error('获取日报数据失败:', error)
  } finally {
    loading.value = false
  }
}

onMounted(() => {
  fetchGameNames()
  fetchData()
})
</script>

<style scoped>
.daily-report {
  padding: 20px;
}

.query-form {
  margin-bottom: 20px;
  padding: 20px;
  background: #f5f7fa;
  border-radius: 8px;
}
</style>