/** @type {import('tailwindcss').Config} */
export default {
  content: ['./index.html', './src/**/*.{ts,tsx}'],
  theme: {
    extend: {
      colors: {
        canvas: 'rgb(var(--bg-rgb) / <alpha-value>)',
        surface: 'rgb(var(--surface-rgb) / <alpha-value>)',
        ink: 'rgb(var(--ink-rgb) / <alpha-value>)',
        muted: 'rgb(var(--muted-rgb) / <alpha-value>)',
        subtle: 'rgb(var(--subtle-rgb) / <alpha-value>)',
        line: 'rgb(var(--border-rgb) / calc(var(--border-alpha) * <alpha-value>))',
        accent: 'rgb(var(--accent-rgb) / <alpha-value>)',
        'accent-hover': 'rgb(var(--accent-hover-rgb) / <alpha-value>)',
        signal: 'rgb(var(--signal-rgb) / <alpha-value>)',
        'signal-ink': 'rgb(var(--signal-ink-rgb) / <alpha-value>)',
        'signal-soft': 'rgb(var(--signal-rgb) / calc(var(--signal-soft-alpha) * <alpha-value>))',
        'technical-bg': 'rgb(var(--technical-bg-rgb) / <alpha-value>)',
        'technical-ink': 'rgb(var(--technical-ink-rgb) / <alpha-value>)',
        'technical-signal': 'rgb(var(--technical-signal-rgb) / <alpha-value>)',
        pass: 'rgb(var(--pass-rgb) / <alpha-value>)',
        error: 'rgb(var(--error-rgb) / <alpha-value>)',
        warning: 'rgb(var(--warning-rgb) / <alpha-value>)',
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
        mono: ['var(--font-mono)'],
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
        panel: '0 1px 2px 0 rgb(var(--ink-rgb) / 0.04)',
        card: '0 1px 2px 0 rgb(var(--ink-rgb) / 0.05), 0 8px 24px -20px rgb(var(--ink-rgb) / 0.18)',
        lift: '0 2px 4px -1px rgb(var(--ink-rgb) / 0.06), 0 16px 36px -20px rgb(var(--ink-rgb) / 0.28)',
        drawer: '-16px 0 40px -20px rgb(var(--ink-rgb) / 0.22)',
      },
      transitionProperty: {
        DEFAULT: 'transform, opacity',
        all: 'transform, opacity',
        colors: 'transform, opacity',
        shadow: 'transform, opacity',
      },
      animation: {
        spin: 'spin 300ms linear infinite',
      },
    },
  },
  plugins: [],
};
