<template>
  <div class="reports-container">
    <el-card class="page-header">
      <h2>数据报表</h2>
      <p>查看日报和月报数据</p>
    </el-card>

    <el-tabs v-model="activeTab" class="reports-tabs">
      <el-tab-pane label="日报" name="daily">
        <DailyReport />
      </el-tab-pane>
      <el-tab-pane label="月报" name="monthly">
        <MonthlyReport />
      </el-tab-pane>
    </el-tabs>
  </div>
</template>

<script setup lang="ts">
import { ref } from 'vue'
import DailyReport from '@/components/DailyReport.vue'
import MonthlyReport from '@/components/MonthlyReport.vue'

const activeTab = ref('daily')
</script>

<style scoped>
.reports-container {
  padding: 20px;
}

.page-header {
  margin-bottom: 20px;
}

.page-header h2 {
  margin: 0 0 8px 0;
  color: #303133;
}

.page-header p {
  margin: 0;
  color: #909399;
}

.reports-tabs {
  background: white;
  border-radius: 8px;
  padding: 20px;
}
</style>