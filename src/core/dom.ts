/**
 * Minimal XML/DOM plumbing shared by the engine.
 *
 * Browser builds use the native `DOMParser` / `XMLSerializer`; Node (vitest,
 * CLI verification) falls back to `@xmldom/xmldom`. Both expose the same
 * namespace-aware DOM, so the engine never needs to know which one is live.
 */
import {
  DOMParser as XmldomParser,
  XMLSerializer as XmldomSerializer,
} from '@xmldom/xmldom';

export const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
export const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const XML_NS = 'http://www.w3.org/XML/1998/namespace';

interface ParserLike {
  parseFromString(source: string, type: string): Document;
}

interface SerializerLike {
  serializeToString(node: Node): string;
}

type ParserCtor = new () => ParserLike;
type SerializerCtor = new () => SerializerLike;

const globalScope = globalThis as {
  DOMParser?: ParserCtor;
  XMLSerializer?: SerializerCtor;
};

const parser: ParserLike = globalScope.DOMParser
  ? new globalScope.DOMParser()
  : (new XmldomParser() as unknown as ParserLike);

const serializer: SerializerLike = globalScope.XMLSerializer
  ? new globalScope.XMLSerializer()
  : (new XmldomSerializer() as unknown as SerializerLike);

/** Parse XML strictly. Throws with the parser message on malformed input. */
export function parseXml(source: string): Document {
  const doc = parser.parseFromString(source, 'application/xml');
  const failure = firstElement(doc, 'parsererror') ?? doc.documentElement?.getElementsByTagName('parsererror').item(0);
  if (failure) {
    throw new Error(`XML 解析失败：${(failure.textContent ?? '').trim().slice(0, 200)}`);
  }
  if (!doc.documentElement) {
    throw new Error('XML 解析失败：缺少根元素');
  }
  return doc;
}

export function serializeXml(document: Document): string {
  const root = document.documentElement;
  if (!root) throw new Error('无法序列化空文档');
  return serializer.serializeToString(root);
}

/* ------------------------------------------------------------------ */
/* Element helpers (local-name based, so prefixes never matter)         */
/* ------------------------------------------------------------------ */

export function isElement(node: Node | null | undefined): node is Element {
  return !!node && node.nodeType === 1;
}

export function localNameOf(node: Node): string {
  const named = node as { localName?: string | null; nodeName?: string };
  if (named.localName) return named.localName;
  const raw = named.nodeName ?? '';
  const colon = raw.indexOf(':');
  return colon === -1 ? raw : raw.slice(colon + 1);
}

/** Direct element children, optionally filtered by local name. */
export function childElements(parent: Element | Document, localName?: string): Element[] {
  const out: Element[] = [];
  const nodes = parent.childNodes;
  for (let i = 0; i < nodes.length; i += 1) {
    const node = nodes.item(i);
    if (!isElement(node)) continue;
    if (localName && localNameOf(node) !== localName) continue;
    out.push(node);
  }
  return out;
}

export function firstElement(parent: Element | Document, localName: string): Element | null {
  const nodes = parent.childNodes;
  for (let i = 0; i < nodes.length; i += 1) {
    const node = nodes.item(i);
    if (isElement(node) && localNameOf(node) === localName) return node;
  }
  return null;
}

/**
 * Depth-first descendants with the given local name.
 * `stopAt` lets callers avoid descending into nested structures.
 */
export function descendantElements(
  root: Element | Document,
  localName: string,
  stopAt: readonly string[] = [],
): Element[] {
  const out: Element[] = [];
  const walk = (node: Node): void => {
    const children = node.childNodes;
    for (let i = 0; i < children.length; i += 1) {
      const child = children.item(i);
      if (!isElement(child)) continue;
      const name = localNameOf(child);
      if (stopAt.includes(name)) continue;
      if (name === localName) out.push(child);
      walk(child);
    }
  };
  walk(root);
  return out;
}

/** Read a `w:`-prefixed attribute regardless of how the parser stored it. */
export function wAttr(el: Element | null | undefined, name: string): string | null {
  if (!el) return null;
  const qualified = `w:${name}`;
  const direct = el.getAttribute(qualified);
  if (direct !== null && direct !== '') return direct;
  const ns = el.getAttributeNS(W_NS, name);
  if (ns !== null && ns !== '') return ns;
  const attrs = el.attributes;
  for (let i = 0; i < attrs.length; i += 1) {
    const attr = attrs.item(i);
    if (!attr) continue;
    if (localNameOf(attr) === name) {
      const value = attr.value;
      if (value !== '') return value;
    }
  }
  return null;
}

/** `r:id` / `r:embed` style attribute lookup. */
export function rAttr(el: Element, name: string): string | null {
  const direct = el.getAttribute(`r:${name}`);
  if (direct) return direct;
  const ns = el.getAttributeNS(R_NS, name);
  if (ns) return ns;
  const attrs = el.attributes;
  for (let i = 0; i < attrs.length; i += 1) {
    const attr = attrs.item(i);
    if (attr && localNameOf(attr) === name && attr.value) return attr.value;
  }
  return null;
}

export function createW(document: Document, localName: string): Element {
  return document.createElementNS(W_NS, `w:${localName}`);
}

export function setWAttr(el: Element, name: string, value: string): void {
  el.setAttributeNS(W_NS, `w:${name}`, value);
}

/** XML 1.0 forbids most control characters — strip them before writing. */
export function stripInvalidXmlChars(value: string): string {
  // eslint-disable-next-line no-control-regex
  return value.replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '');
}

/** Nearest ancestor with the given local name (inclusive of `start`). */
export function closestElement(start: Node | null, localName: string): Element | null {
  let node: Node | null = start;
  while (node) {
    if (isElement(node) && localNameOf(node) === localName) return node;
    node = node.parentNode;
  }
  return null;
}

export function elementIndexWithin(parent: Element, child: Element): number {
  const siblings = childElements(parent);
  return siblings.indexOf(child);
}
