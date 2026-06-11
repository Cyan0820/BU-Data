<template>
  <div class="profit-rank-chart">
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
  GridComponent
} from 'echarts/components'
import VChart from 'vue-echarts'

use([
  CanvasRenderer,
  BarChart,
  TitleComponent,
  TooltipComponent,
  GridComponent
])

interface ProfitData {
  name: string
  profitRate: number
  profit: number
}

interface Props {
  data?: ProfitData[]
}

const props = withDefaults(defineProps<Props>(), {
  data: () => [
    { name: '游戏A', profitRate: 33.3, profit: 400 },
    { name: '游戏B', profitRate: 33.7, profit: 330 },
    { name: '游戏C', profitRate: 29.4, profit: 250 },
    { name: '游戏D', profitRate: 33.3, profit: 240 },
    { name: '游戏E', profitRate: 30.8, profit: 200 }
  ].sort((a, b) => b.profitRate - a.profitRate)
})

const chartOption = computed(() => ({
  title: {
    text: '游戏利润率排行',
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
    },
    formatter: function(params: any) {
      const data = params[0]
      const item = props.data.find(d => d.name === data.name)
      return `${data.name}<br/>利润率: ${data.value}%<br/>利润: ${item?.profit}万元`
    }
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
    data: props.data.map(item => item.name),
    axisLabel: {
      interval: 0,
      rotate: 45
    }
  },
  yAxis: {
    type: 'value',
    name: '利润率 (%)',
    min: 0,
    max: 50
  },
  series: [
    {
      name: '利润率',
      type: 'bar',
      data: props.data.map((item, index) => ({
        value: item.profitRate,
        name: item.name,
        itemStyle: {
          color: index < 2 ? '#4ECDC4' : index < 4 ? '#45B7D1' : '#96CEB4'
        }
      })),
      barWidth: '60%'
    }
  ]
}))
</script>

<style scoped>
.profit-rank-chart {
  width: 100%;
  height: 300px;
}
</style>