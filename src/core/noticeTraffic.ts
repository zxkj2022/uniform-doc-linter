// 只保留本次页面会话中主动提交的通知载荷大小，不记录内容、接口地址或密钥。
let bytes = 0;
const listeners = new Set<() => void>();

export const getOutboundBytes = () => bytes;

export function subscribeOutbound(listener: () => void) {
  listeners.add(listener);
  return () => listeners.delete(listener);
}

export function recordOutbound(content: string) {
  bytes += new TextEncoder().encode(content).byteLength;
  listeners.forEach(listener => listener());
}
