/**
 * PrivacyMaskToggle.tsx — 下沉到各工作台结果工具条内的「隐私打码」开关.
 *
 * 顶栏瘦身后不再常驻这个开关；只在真正有结果可打码的地方出现。
 */
import { Eye, EyeOff } from 'lucide-react';
import { usePrivacyMask } from '../hooks/usePrivacyMask';

export function PrivacyMaskToggle({ className = '' }: { className?: string }) {
  const { masked, toggle } = usePrivacyMask();
  return (
    <button
      type="button"
      onClick={toggle}
      aria-pressed={masked}
      title={
        masked
          ? '关闭隐私打码，恢复显示真实信息'
          : '开启隐私打码：只隐藏页面展示的姓名与号码，下载文档保留原文'
      }
      className={`inline-flex items-center gap-1.5 rounded-full border px-2.5 py-1 text-2xs font-medium transition-transform transition-colors duration-150 active:scale-[0.98] ${
        masked
          ? 'border-accent bg-accent text-white'
          : 'border-line bg-surface text-muted hover:border-accent/40 hover:text-ink'
      } ${className}`}
    >
      {masked ? (
        <EyeOff className="h-3.5 w-3.5" strokeWidth={1.75} aria-hidden />
      ) : (
        <Eye className="h-3.5 w-3.5" strokeWidth={1.75} aria-hidden />
      )}
      <span>{masked ? '打码中' : '隐私打码'}</span>
    </button>
  );
}
