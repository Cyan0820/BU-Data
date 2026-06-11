import { createRouter, createWebHistory } from 'vue-router'
import Dashboard from '../views/Dashboard.vue'

const router = createRouter({
  history: createWebHistory(import.meta.env.BASE_URL),
  routes: [
    {
      path: '/',
      name: 'dashboard',
      component: Dashboard,
    },
    {
      path: '/dashboard',
      redirect: '/'
    },
    {
      path: '/game/:gameName',
      name: 'gameDetail',
      component: () => import('../views/GameDetail.vue'),
      props: true
    },
    {
      path: '/reports',
      name: 'reports',
      component: () => import('../views/Reports.vue')
    }
  ],
})

export default router
