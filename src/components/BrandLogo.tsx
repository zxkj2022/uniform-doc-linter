import { useId } from 'react';

interface BrandLogoProps {
  variant?: 'light' | 'dark';
  size?: number;
}

export function BrandLogo({ size = 28, variant = 'light' }: BrandLogoProps) {
  const gradId = `brand-gradient-${useId()}`;
  const gridColor = variant === 'dark' ? '#F1F5F9' : '#0F172A';

  return (
    <svg
      width={size}
      height={size}
      viewBox="0 0 100 100"
      fill="none"
      xmlns="http://www.w3.org/2000/svg"
      aria-hidden="true"
      className="shrink-0"
    >
      <defs>
        <linearGradient id={gradId} x1="58" y1="42" x2="90" y2="12" gradientUnits="userSpaceOnUse">
          <stop offset="0%" stopColor="#2563EB" />
          <stop offset="100%" stopColor="#60A5FA" />
        </linearGradient>
      </defs>
      <path d="M19 18H46V44A8 8 0 0 1 38 52H12V25A7 7 0 0 1 19 18Z" fill={gridColor} />
      <path d="M12 56H46V90H30A18 18 0 0 1 12 72Z" fill={gridColor} />
      <path d="M58 56H84V72A18 18 0 0 1 66 90H50V64A8 8 0 0 1 58 56Z" fill={gridColor} />
      <rect x="52" y="22" width="28" height="28" rx="5" fill={gridColor} />
      <path d="M59 36.5L64 41.5L73.5 31" stroke={`url(#${gradId})`} strokeWidth="4.2" strokeLinecap="round" strokeLinejoin="round" />
      <path d="M61 13H83A5 5 0 0 1 88 18V41" stroke={`url(#${gradId})`} strokeWidth="6.5" strokeLinecap="butt" />
    </svg>
  );
}
