export interface LibraryTemplate {
  scenario: string;
  filename: string;
  arcname: string;
  source: string;
  province: string;
  size_bytes: number;
  tables: number;
  form_type: string;
}

export interface LibraryManifest {
  total_files: number;
  scenario_counts: Record<string, number>;
  templates: LibraryTemplate[];
}

// Separate path segments so Chinese names, spaces, '#' and '%' work on static hosts.
export function libraryUrl(folder: 'template-library' | 'real-demos', path: string): string {
  return `${import.meta.env.BASE_URL}${folder}/${path.split('/').map(encodeURIComponent).join('/')}`;
}

let manifest: Promise<LibraryManifest> | undefined;

export function loadLibrary(): Promise<LibraryManifest> {
  manifest ??= fetch(libraryUrl('template-library', 'uniform_9scenarios_manifest.json'))
    .then(async (response) => {
      if (!response.ok) throw new Error('空表目录加载失败');
      const data: LibraryManifest = await response.json();
      if (!Array.isArray(data.templates) || data.total_files !== data.templates.length || !data.scenario_counts) {
        throw new Error('空表目录不完整');
      }
      return data;
    })
    .catch((error) => {
      manifest = undefined;
      throw error;
    });
  return manifest;
}

export async function fetchTemplate(folder: 'template-library' | 'real-demos', path: string, signal?: AbortSignal) {
  const response = await fetch(libraryUrl(folder, path), { signal });
  if (!response.ok) throw new Error(`文件加载失败（${response.status}），请重试`);
  const bytes = new Uint8Array(await response.arrayBuffer());
  if (bytes[0] !== 0x50 || bytes[1] !== 0x4b) throw new Error('没有取得 Word 文件，请刷新后重试');
  return bytes;
}
