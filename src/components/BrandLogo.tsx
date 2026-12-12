import { useId } from 'react';

interface BrandLogoProps {
  size?: number;
  variant?: 'light' | 'dark';
}

export function BrandLogo({ size = 28, variant = 'light' }: BrandLogoProps) {
  const gradId = `brand-${useId().replace(/:/g, '')}`;
  const gridColor = variant === 'dark' ? '#F1F5F9' : '#0F172A';

  return (
    <svg width={size} height={size} viewBox="0 0 100 100" fill="none" xmlns="http://www.w3.org/2000/svg" className="shrink-0" aria-hidden>
      <defs>
        <linearGradient id={gradId} x1="58" y1="42" x2="90" y2="12" gradientUnits="userSpaceOnUse">
          <stop offset="0%" stopColor="#2563EB" />
          <stop offset="100%" stopColor="#06B6D4" />
        </linearGradient>
      </defs>
      <path d="M15 19H45V49A6 6 0 0 1 39 55H9V25A6 6 0 0 1 15 19Z" fill={gridColor} />
      <path d="M9 59.5H38.5A6.5 6.5 0 0 1 45 66V95.5H28A19 19 0 0 1 9 76.5Z" fill={gridColor} />
      <path d="M56 59.5H85.5V76.5A19 19 0 0 1 66.5 95.5H49.5V66A6.5 6.5 0 0 1 56 59.5Z" fill={gridColor} />
      <rect x="51.5" y="21.3" width="31.7" height="31.7" rx="4" fill={gridColor} />
      <path d="M60 38L64.5 42.5L74.5 32" stroke={`url(#${gradId})`} strokeWidth="4.2" strokeLinecap="round" strokeLinejoin="round" />
      <path d="M63 12.5H90A2 2 0 0 1 92 14.5V41.5" stroke={`url(#${gradId})`} strokeWidth="6.5" strokeLinecap="butt" />
    </svg>
  );
}
