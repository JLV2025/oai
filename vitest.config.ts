import { defineConfig } from 'vitest/config';

// 单元测试只覆盖纯 Node 逻辑（服务路由、提示词、配置等），默认使用 node 环境。
export default defineConfig({
  test: {
    environment: 'node',
    include: ['tests/**/*.test.{ts,tsx}'],
  },
});
