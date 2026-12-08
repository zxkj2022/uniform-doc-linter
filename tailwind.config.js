/** @type {import('tailwindcss').Config} */
export default {
  content: ['./index.html', './src/**/*.{ts,tsx}'],
  theme: {
    extend: {
      colors: {
        /* 画布与卡片：通透云白 + 极淡冷调分层 */
        canvas: '#F9FAFF',
        surface: '#FFFFFF',
        ink: '#0B1220',
        muted: '#5B6478',
        line: '#E3E8F6',
        /* 主原色 · 克莱因电光蓝 */
        accent: '#2563EB',
        /* 年轻潮玩点缀 · 柠檬明黄 */
        lemon: '#FACC15',
        /* 警示原色 · 珊瑚赤红 */
        error: '#FF4D4F',
        /* 通关原色 · 薄荷翠绿 */
        pass: '#10B981',
        warning: '#D97706',
        /* 三端角色色标 */
        student: '#2563EB',
        monitor: '#4F46E5',
        affairs: '#EA580C',
      },
      fontFamily: {
        sans: [
          '"Helvetica Neue"',
          '"Segoe UI"',
          '"PingFang SC"',
          '"Hiragino Sans GB"',
          '"Noto Sans SC"',
          '"Source Han Sans SC"',
          '"Microsoft YaHei"',
          'sans-serif',
        ],
        mono: [
          '"JetBrains Mono"',
          '"IBM Plex Mono"',
          '"SF Mono"',
          '"Cascadia Mono"',
          'Menlo',
          'Consolas',
          'monospace',
        ],
      },
      fontSize: {
        '2xs': ['0.6875rem', { lineHeight: '1rem' }],
      },
      borderRadius: {
        /* 同心圆角：子元素半径始终小于父容器 */
        sm: '0.5rem',
        DEFAULT: '0.625rem',
        md: '0.75rem',
        lg: '1rem',
        xl: '1.25rem',
        '2xl': '1.5rem',
      },
      boxShadow: {
        panel: '0 1px 2px 0 rgba(37, 99, 235, 0.06)',
        card: '0 1px 2px 0 rgba(15, 23, 42, 0.04), 0 10px 28px -16px rgba(37, 99, 235, 0.22)',
        lift: '0 2px 4px -1px rgba(15, 23, 42, 0.05), 0 18px 40px -18px rgba(37, 99, 235, 0.32)',
        drawer: '-16px 0 40px -16px rgba(15, 23, 42, 0.18)',
      },
    },
  },
  plugins: [],
};
