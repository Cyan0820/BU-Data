<template>
  <div id="app">
    <el-container>
      <!-- 顶部导航 -->
      <el-header class="app-header">
        <div class="header-content">
          <div class="logo">
            <h2>LX系统化</h2>
          </div>
          <el-menu
            :default-active="activeIndex"
            class="header-menu"
            mode="horizontal"
            @select="handleSelect"
          >
            <el-menu-item index="/">仪表板</el-menu-item>
            <el-menu-item index="/reports">报表查询</el-menu-item>
          </el-menu>
        </div>
      </el-header>
      
      <!-- 主要内容区域 -->
      <el-main class="app-main">
        <div class="main-container">
          <RouterView />
        </div>
      </el-main>
    </el-container>
  </div>
</template>

<script setup lang="ts">
import { ref, watch } from 'vue'
import { useRoute, useRouter } from 'vue-router'

const route = useRoute()
const router = useRouter()
const activeIndex = ref(route.path)

// 监听路由变化
watch(
  () => route.path,
  (newPath) => {
    activeIndex.value = newPath
  }
)

// 处理菜单选择
const handleSelect = (key: string) => {
  router.push(key)
}
</script>

<style>
#app {
  font-family: 'Helvetica Neue', Helvetica, 'PingFang SC', 'Hiragino Sans GB', 'Microsoft YaHei', '微软雅黑', Arial, sans-serif;
  height: 100vh;
  min-width: 1200px; /* 确保最小宽度适合桌面端 */
}

.app-header {
  background: #fff;
  box-shadow: 0 2px 8px rgba(0, 0, 0, 0.1);
  padding: 0;
  height: 60px;
}

.header-content {
  display: flex;
  align-items: center;
  justify-content: space-between;
  height: 100%;
  max-width: 1400px;
  margin: 0 auto;
  padding: 0 24px;
}

.logo h2 {
  margin: 0;
  color: #409EFF;
  font-weight: bold;
  font-size: 24px;
}

.header-menu {
  border-bottom: none;
}

.header-menu .el-menu-item {
  font-size: 16px;
  padding: 0 24px;
}

.app-main {
  background: #f5f7fa;
  padding: 24px;
  overflow-x: auto;
}

.main-container {
  max-width: 1600px;
  margin: 0 auto;
  width: 100%;
}

/* 全局样式重置 */
* {
  box-sizing: border-box;
}

body {
  margin: 0;
  padding: 0;
}

/* 响应式设计 */
@media (max-width: 1200px) {
  #app {
    min-width: auto;
  }
  
  .header-content {
    padding: 0 16px;
  }
  
  .app-main {
    padding: 16px;
  }
}

@media (max-width: 768px) {
  .header-content {
    flex-direction: column;
    height: auto;
    padding: 16px;
  }
  
  .header-menu {
    margin-top: 16px;
  }
  
  .app-main {
    padding: 12px;
  }
}
</style>
