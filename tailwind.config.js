/** @type {import('tailwindcss').Config} */
export default {
  content: ['./index.html', './src/**/*.{ts,tsx}'],
  theme: {
    extend: {
      colors: {
        /* 90% 面积：极浅暖纸灰画布 + 纯白纸面工作区 */
        canvas: '#F8F8F6',
        surface: '#FFFFFF',
        /* 正文深墨灰 / 辅助中性暖灰 */
        ink: '#18181B',
        muted: '#52525B',
        subtle: '#71717A',
        /* 统一压细的 1px 极轻边框 */
        line: '#E7E5E4',
        /* 全站唯一主强调色：公文藏青 */
        accent: '#1E3A5F',
        'accent-hover': '#172E4D',
        /* 语义色：只用于 6px 圆点 / 紧凑数字徽标 / 圆环细弧 / 2px 细竖条 */
        pass: '#15803D',
        error: '#DC2626',
        warning: '#B45309',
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
        sm: '0.375rem',
        DEFAULT: '0.5rem',
        md: '0.625rem',
        lg: '0.75rem',
        xl: '1rem',
        '2xl': '1.25rem',
      },
      boxShadow: {
        /* 纸面精校：几乎不用阴影，靠 1px 细边框分层 */
        panel: '0 1px 2px 0 rgba(24, 24, 27, 0.04)',
        card: '0 1px 2px 0 rgba(24, 24, 27, 0.05), 0 8px 24px -20px rgba(24, 24, 27, 0.18)',
        lift: '0 2px 4px -1px rgba(24, 24, 27, 0.06), 0 16px 36px -20px rgba(24, 24, 27, 0.28)',
        drawer: '-16px 0 40px -20px rgba(24, 24, 27, 0.22)',
      },
    },
  },
  plugins: [],
};
