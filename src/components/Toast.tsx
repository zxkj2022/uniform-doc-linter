/**
 * Toast.tsx — 导航下方的轻提示队列（纯前端、零依赖）。
 *
 * 只用于「复制成功 / 已应用规则 / 已撤销 / 导出完成」等非打断确认反馈：
 *  - 桌面靠右、手机居中，最多堆叠 3 条；
 *  - 150ms 淡入、200ms 淡出，只动 `opacity` / `transform`；
 *  - 尊重 `prefers-reduced-motion`。
 */
import {
  createContext,
  useCallback,
  useContext,
  useEffect,
  useMemo,
  useRef,
  useState,
  type ReactNode,
} from 'react';
import { Check, Info, TriangleAlert, X } from 'lucide-react';

export type ToastTone = 'default' | 'success' | 'warning';

interface ToastItem {
  id: number;
  message: string;
  tone: ToastTone;
}

interface ToastApi {
  toast: (message: string, tone?: ToastTone) => void;
}

const ToastContext = createContext<ToastApi>({ toast: () => undefined });

/** 轻提示队列：非打断、克制堆叠。 */
export function useToast(): ToastApi {
  return useContext(ToastContext);
}

const MAX_VISIBLE = 3;
const DURATION_MS = 2600;

const TONE_ICON: Record<ToastTone, ReactNode> = {
  default: <Info className="h-3.5 w-3.5 text-subtle" strokeWidth={1.75} aria-hidden />,
  success: <Check className="h-3.5 w-3.5 text-pass" strokeWidth={2} aria-hidden />,
  warning: <TriangleAlert className="h-3.5 w-3.5 text-warning" strokeWidth={1.75} aria-hidden />,
};

export function ToastProvider({ children }: { children: ReactNode }) {
  const [items, setItems] = useState<ToastItem[]>([]);
  const stack = useRef<HTMLDivElement>(null);
  useEffect(() => {
    const header = document.getElementById('app-header');
    if (!header) return;
    const update = () => {
      if (stack.current) stack.current.style.top = `${header.getBoundingClientRect().bottom + 16}px`;
    };
    update();
    const observer = new ResizeObserver(update);
    observer.observe(header);
    return () => observer.disconnect();
  }, []);
  const seq = useRef(0);
  const timers = useRef(new Map<number, number>());

  const dismiss = useCallback((id: number): void => {
    const timer = timers.current.get(id);
    if (timer !== undefined) window.clearTimeout(timer);
    timers.current.delete(id);
    setItems((prev) => prev.filter((item) => item.id !== id));
  }, []);

  const toast = useCallback(
    (message: string, tone: ToastTone = 'default'): void => {
      seq.current += 1;
      const id = seq.current;
      setItems((prev) => [...prev.slice(-(MAX_VISIBLE - 1)), { id, message, tone }]);
      const timer = window.setTimeout(() => dismiss(id), DURATION_MS);
      timers.current.set(id, timer);
    },
    [dismiss],
  );

  useEffect(() => {
    const pending = timers.current;
    return () => {
      pending.forEach((timer) => window.clearTimeout(timer));
      pending.clear();
    };
  }, []);

  const api = useMemo<ToastApi>(() => ({ toast }), [toast]);

  return (
    <ToastContext.Provider value={api}>
      {children}
      <div
        role="status"
        aria-live="polite"
        ref={stack}
        className="toast-stack pointer-events-none fixed inset-x-4 z-50 flex flex-col items-center gap-2 sm:w-max sm:left-auto sm:right-4 sm:items-end"
      >
        {items.map((item) => (
          <div
            key={item.id}
            className="flex max-w-full items-center sm:max-w-[420px] gap-2 rounded-full border border-line bg-surface px-3.5 py-2 text-xs text-ink shadow-lift fade-in"
          >
            {TONE_ICON[item.tone]}
            <span className="min-w-0 truncate">{item.message}</span>
            <button
              type="button"
              onClick={() => dismiss(item.id)}
              aria-label="关闭提示"
              className="pointer-events-auto shrink-0 rounded-full p-0.5 text-subtle transition-colors duration-150 hover:text-ink"
            >
              <X className="h-3 w-3" strokeWidth={1.75} aria-hidden />
            </button>
          </div>
        ))}
      </div>
    </ToastContext.Provider>
  );
}
