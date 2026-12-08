/**
 * usePrivacyMask.tsx — 全站「一键隐私打码演示模式」开关.
 *
 * 只影响渲染：所有组件拿到的都是脱敏后的展示副本，底层 `ArrayBuffer`、
 * 无损写回与归档导出一律不被触碰（见 `core/privacyMask.ts`）。
 */
import { createContext, useCallback, useContext, useMemo, useState, type ReactNode } from 'react';
import { maskFieldValue, maskFreeText } from '../core/privacyMask';

export interface PrivacyMaskValue {
  masked: boolean;
  setMasked: (next: boolean) => void;
  toggle: () => void;
  /** 普通文本（内嵌号码自动脱敏）。 */
  text: (value: string) => string;
  /** 按规则包字段 key 脱敏。 */
  field: (fieldKey: string | null | undefined, value: string) => string;
}

const noop = (): void => undefined;

const PrivacyMaskContext = createContext<PrivacyMaskValue>({
  masked: false,
  setMasked: noop,
  toggle: noop,
  text: (value) => value,
  field: (_key, value) => value,
});

export function PrivacyMaskProvider({
  children,
  defaultMasked = false,
}: {
  children: ReactNode;
  defaultMasked?: boolean;
}) {
  const [masked, setMasked] = useState(defaultMasked);

  const toggle = useCallback(() => setMasked((current) => !current), []);

  const value = useMemo<PrivacyMaskValue>(
    () => ({
      masked,
      setMasked,
      toggle,
      text: (input: string) => (masked ? maskFreeText(input) : input),
      field: (fieldKey: string | null | undefined, input: string) =>
        masked ? maskFieldValue(fieldKey, input) : input,
    }),
    [masked, toggle],
  );

  return <PrivacyMaskContext.Provider value={value}>{children}</PrivacyMaskContext.Provider>;
}

export function usePrivacyMask(): PrivacyMaskValue {
  return useContext(PrivacyMaskContext);
}
