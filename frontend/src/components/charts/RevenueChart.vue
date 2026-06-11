<template>
  <div class="chart-container">
    <v-chart class="chart" :option="option" autoresize />
  </div>
</template>

<script setup lang="ts">
import { ref, computed } from 'vue'
import { use } from 'echarts/core'
import { CanvasRenderer } from 'echarts/renderers'
import { LineChart, BarChart } from 'echarts/charts'
import {
  TitleComponent,
  TooltipComponent,
  LegendComponent,
  GridComponent
} from 'echarts/components'
import VChart from 'vue-echarts'

use([
  CanvasRenderer,
  LineChart,
  BarChart,
  TitleComponent,
  TooltipComponent,
  LegendComponent,
  GridComponent
])

interface Props {
  data: Array<{date: string, revenue: number, cost: number, profit: number}>
  title?: string
}

const props = withDefaults(defineProps<Props>(), {
  title: '收入趋势图'
})

const option = computed(() => ({
  title: {
    text: props.title,
    left: 'center'
  },
  tooltip: {
    trigger: 'axis',
    formatter: (params: any) => {
      let result = `${params[0].axisValue}<br/>`
      params.forEach((param: any) => {
        result += `${param.seriesName}: ¥${param.value.toLocaleString()}<br/>`
      })
      return result
    }
  },
  legend: {
    data: ['收入', '成本', '利润'],
    top: 30
  },
  grid: {
    left: '3%',
    right: '4%',
    bottom: '3%',
    containLabel: true
  },
  xAxis: {
    type: 'category',
    data: props.data.map(item => item.date)
  },
  yAxis: {
    type: 'value',
    axisLabel: {
      formatter: (value: number) => `¥${(value / 10000).toFixed(1)}万`
    }
  },
  series: [
    {
      name: '收入',
      type: 'line',
      data: props.data.map(item => item.revenue),
      smooth: true,
      itemStyle: { color: '#409EFF' }
    },
    {
      name: '成本',
      type: 'line',
      data: props.data.map(item => item.cost),
      smooth: true,
      itemStyle: { color: '#F56C6C' }
    },
    {
      name: '利润',
      type: 'bar',
      data: props.data.map(item => item.profit),
      itemStyle: { color: '#67C23A' }
    }
  ]
}))
</script>

<style scoped>
.chart-container {
  width: 100%;
  height: 400px;
}
.chart {
  height: 100%;
  width: 100%;
}
</style>