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
        subtle: '#64748B',
        line: 'rgba(15, 23, 42, 0.08)',
        accent: '#2563EB',
        'accent-hover': '#1D4ED8',
        signal: '#06B6D4',
        'signal-ink': '#0E7490',
        graphite: '#0B1220',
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
        sm: '0.375rem',
        DEFAULT: '0.625rem',
        md: '0.625rem',
        lg: '1rem',
        xl: '1rem',
        '2xl': '1rem',
      },
      boxShadow: {
        panel: '0 1px 2px rgba(15, 23, 42, 0.03)',
        card: '0 1px 3px rgba(15, 23, 42, 0.04)',
        lift: '0 4px 12px rgba(15, 23, 42, 0.06)',
        drawer: '-8px 0 24px -12px rgba(15, 23, 42, 0.12)',
      },
    },
  },
  plugins: [],
};
