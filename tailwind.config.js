/** @type {import('tailwindcss').Config} */
export default {
  content: ['./index.html', './src/**/*.{ts,tsx}'],
  theme: {
    extend: {
      colors: {
        canvas: '#F7F9FC',
        surface: '#FFFFFF',
        ink: '#0F172A',
        muted: '#475569',
        subtle: '#52647A',
        line: 'rgba(15, 23, 42, 0.08)',
        accent: '#2563EB',
        'accent-hover': '#1D4ED8',
        signal: '#06B6D4',
        highlight: '#22D3EE',
        graphite: '#0B1220',
        pass: '#116C38',
        error: '#B91C1C',
        warning: '#92400E',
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
          '"Geist Mono"',
          'ui-monospace',
          'SFMono-Regular',
          'Menlo',
          'Monaco',
          'Consolas',
          'monospace',
        ],
      },
      fontSize: {
        '2xs': ['0.6875rem', { lineHeight: '1rem' }],
      },
      borderRadius: {
        /* 同心圆角：子元素半径始终小于父容器 */
        full: '10px',
        sm: '10px',
        DEFAULT: '10px',
        md: '10px',
        lg: '10px',
        xl: '16px',
        '2xl': '16px',
      },
      transitionProperty: {
        DEFAULT: 'transform, opacity',
        colors: 'transform, opacity',
        all: 'transform, opacity',
      },
      boxShadow: {
        panel: '0 1px 2px rgb(15 23 42 / 4%)',
        card: '0 2px 4px rgb(15 23 42 / 4%)',
        lift: '0 4px 8px rgb(15 23 42 / 6%)',
        drawer: '-4px 0 12px rgb(15 23 42 / 8%)',
      },
    },
  },
  plugins: [],
};
