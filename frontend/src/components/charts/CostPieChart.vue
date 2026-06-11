<template>
  <div class="cost-pie-chart">
    <v-chart :option="chartOption" style="height: 300px" />
  </div>
</template>

<script setup lang="ts">
import { ref, computed } from 'vue'
import { use } from 'echarts/core'
import { CanvasRenderer } from 'echarts/renderers'
import { PieChart } from 'echarts/charts'
import {
  TitleComponent,
  TooltipComponent,
  LegendComponent
} from 'echarts/components'
import VChart from 'vue-echarts'

use([
  CanvasRenderer,
  PieChart,
  TitleComponent,
  TooltipComponent,
  LegendComponent
])

interface Props {
  data?: Array<{ name: string; value: number; color?: string }>
}

const props = withDefaults(defineProps<Props>(), {
  data: () => [
    { name: '渠道成本', value: 45, color: '#FF6B6B' },
    { name: 'IP成本', value: 25, color: '#4ECDC4' },
    { name: '人力成本', value: 20, color: '#45B7D1' },
    { name: '其他成本', value: 10, color: '#96CEB4' }
  ]
})

const chartOption = computed(() => ({
  title: {
    text: '成本结构分析',
    left: 'center',
    textStyle: {
      fontSize: 16,
      fontWeight: 'bold'
    }
  },
  tooltip: {
    trigger: 'item',
    formatter: '{a} <br/>{b}: {c} ({d}%)'
  },
  legend: {
    orient: 'vertical',
    left: 'left',
    top: 'middle'
  },
  series: [
    {
      name: '成本构成',
      type: 'pie',
      radius: ['40%', '70%'],
      center: ['60%', '50%'],
      avoidLabelOverlap: false,
      itemStyle: {
        borderRadius: 10,
        borderColor: '#fff',
        borderWidth: 2
      },
      label: {
        show: false,
        position: 'center'
      },
      emphasis: {
        label: {
          show: true,
          fontSize: 20,
          fontWeight: 'bold'
        }
      },
      labelLine: {
        show: false
      },
      data: props.data.map(item => ({
        value: item.value,
        name: item.name,
        itemStyle: {
          color: item.color
        }
      }))
    }
  ]
}))
</script>

<style scoped>
.cost-pie-chart {
  width: 100%;
  height: 300px;
}
</style>