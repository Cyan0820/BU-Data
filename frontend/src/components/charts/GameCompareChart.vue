<template>
  <div class="game-compare-chart">
    <v-chart :option="chartOption" style="height: 300px" />
  </div>
</template>

<script setup lang="ts">
import { ref, computed } from 'vue'
import { use } from 'echarts/core'
import { CanvasRenderer } from 'echarts/renderers'
import { BarChart } from 'echarts/charts'
import {
  TitleComponent,
  TooltipComponent,
  LegendComponent,
  GridComponent
} from 'echarts/components'
import VChart from 'vue-echarts'

use([
  CanvasRenderer,
  BarChart,
  TitleComponent,
  TooltipComponent,
  LegendComponent,
  GridComponent
])

interface GameData {
  name: string
  revenue: number
  cost: number
  profit: number
}

interface Props {
  data?: GameData[]
}

const props = withDefaults(defineProps<Props>(), {
  data: () => [
    { name: '游戏A', revenue: 1200, cost: 800, profit: 400 },
    { name: '游戏B', revenue: 980, cost: 650, profit: 330 },
    { name: '游戏C', revenue: 850, cost: 600, profit: 250 },
    { name: '游戏D', revenue: 720, cost: 480, profit: 240 },
    { name: '游戏E', revenue: 650, cost: 450, profit: 200 }
  ]
})

const chartOption = computed(() => ({
  title: {
    text: '游戏收入对比分析',
    left: 'center',
    textStyle: {
      fontSize: 16,
      fontWeight: 'bold'
    }
  },
  tooltip: {
    trigger: 'axis',
    axisPointer: {
      type: 'shadow'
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
    top: '15%',
    containLabel: true
  },
  xAxis: {
    type: 'category',
    data: props.data.map(item => item.name)
  },
  yAxis: {
    type: 'value',
    name: '金额 (万元)'
  },
  series: [
    {
      name: '收入',
      type: 'bar',
      data: props.data.map(item => item.revenue),
      itemStyle: {
        color: '#5470C6'
      }
    },
    {
      name: '成本',
      type: 'bar',
      data: props.data.map(item => item.cost),
      itemStyle: {
        color: '#FF6B6B'
      }
    },
    {
      name: '利润',
      type: 'bar',
      data: props.data.map(item => item.profit),
      itemStyle: {
        color: '#4ECDC4'
      }
    }
  ]
}))
</script>

<style scoped>
.game-compare-chart {
  width: 100%;
  height: 300px;
}
</style>