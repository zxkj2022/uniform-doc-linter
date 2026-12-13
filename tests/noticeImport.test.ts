import { readFile } from 'node:fs/promises';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { extractNoticeText, recognizeNoticeScreenshot } from '../src/core/noticeImport';
import { openPdfDocument } from '../src/core/pdfInspector';

const request = vi.fn<typeof fetch>();
beforeEach(() => {
  vi.stubGlobal('fetch', request.mockReset());
});
afterEach(() => vi.unstubAllGlobals());

async function fixture(path: string): Promise<File> {
  const url = new URL(`./fixtures/official-notices/原文_PDF与DOCX/${path}`, import.meta.url);
  return new File([await readFile(url)], path.split('/').pop()!);
}

const pdfPath = '01_困难认定/重庆大学_关于做好2025_2026学年家庭经济困难学生认定工作的通知.pdf';

describe('本地导入通知', () => {
  afterEach(() => expect(request).not.toHaveBeenCalled());

  it('实际 DOCX 按正文、表格单元格、后续段落顺序提取', async () => {
    const file = await fixture('08_盲审脱敏与送审/南京大学_优秀博硕士学位论文盲审评选材料报送说明.docx');
    const text = await extractNoticeText(file);
    expect(text).toContain('2024年南京大学优秀博士硕士学位论文评选材料报送说明\n一、电子文档命名规则');
    expect(text).toContain('文件内容\n格式\n命名规则\n1.学位论文原文\nPDF\n用YB');
    expect(text).toMatch(/YB_10284_.*_LW\n2\.南京大学优秀博士硕士学位论文推荐表\nWORD[\s\S]+论文题目”请据实填写，不得简略。$/);
  });

  it('实际 PDF 保留行尾并按页导入完三页，终稿默认仍拼接连续文本', async () => {
    const file = await fixture(pdfPath);
    const text = await extractNoticeText(file);
    expect(text).toContain('关于做好 2025-2026 学年\n家庭经济困难学生认定工作的通知\n为认真做好');
    expect(text).toContain('姓名、性别、\n\n学号、认定等次');
    expect(text).toContain('咨询学校资助管理中心。\n\n附件：1.重庆大学');
    expect(text).toMatch(/重庆大学博雅学院\n2025 年 9 月 25 日$/);

    const doc = await openPdfDocument(await file.arrayBuffer());
    try {
      expect(await doc.pageText(1)).toBe(text.split('\n\n')[0].replace(/\n/g, ''));
    } finally {
      await doc.destroy();
    }
  });

  it('TXT 支持 UTF-8 BOM、Windows 中文编码及不同换行，保留空行', async () => {
    const utf8 = new File(['\ufeff通知\r\n\r\n一、填表\r二、提交'], '通知.TXT');
    expect(await extractNoticeText(utf8)).toBe('通知\n\n一、填表\n二、提交');
    const gbk = new File([new Uint8Array([0xcd, 0xa8, 0xd6, 0xaa, 0xd5, 0xfd, 0xce, 0xc4])], '通知.txt');
    expect(await extractNoticeText(gbk)).toBe('通知正文');
  });

  it('无文字、损坏、非原件均不自动调用识图', async () => {
    await expect(extractNoticeText(new File(['  '], '空.txt'))).rejects.toThrow('未提取到文字');
    await expect(extractNoticeText(new File(['错误'], '损坏.pdf'))).rejects.toThrow('无法读取 PDF');
    await expect(extractNoticeText(new File([], '通知.png'))).rejects.toThrow('DOCX、PDF 或 TXT');
  });
});

describe('仅公开截图可选识图', () => {
  const image = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=';
  const config = { baseUrl: 'https://vision.invalid/v1/', model: 'vision-test', apiKey: 'test-only' };

  it('未配置 Key 时不发请求，并指出原件和微信或系统提取文字两条替代路径', async () => {
    await expect(recognizeNoticeScreenshot(image, { ...config, apiKey: '  ' })).rejects.toThrow(
      /未配置 API Key.*未发送.*拖入 DOCX \/ PDF.*微信.*系统.*提取文字.*粘贴/,
    );
    expect(request).not.toHaveBeenCalled();
  });

  it('拒绝伪装成截图的文档和远程图片，不发送请求', async () => {
    for (const value of ['data:image/png;base64,JVBERi0=', 'https://vision.invalid/photo.jpg']) {
      await expect(recognizeNoticeScreenshot(value, config)).rejects.toThrow('PNG 或 JPG');
    }
    expect(request).not.toHaveBeenCalled();
  });

  it('以兼容 Vision 格式仅传截图和固定指令，按段落返回识别文字', async () => {
    request.mockResolvedValueOnce(Response.json({ choices: [{ message: { content: '通知\n提交时间' } }] }));
    expect(await recognizeNoticeScreenshot(image, config)).toBe('通知\n提交时间');
    expect(request).toHaveBeenCalledTimes(1);
    const [url, options] = request.mock.calls[0];
    expect(url).toBe('https://vision.invalid/v1/chat/completions');
    expect(options).toMatchObject({ method: 'POST', credentials: 'omit', redirect: 'error' });
    expect(JSON.parse(String(options?.body))).toEqual({
      model: config.model,
      messages: [{ role: 'user', content: [
        { type: 'text', text: expect.stringContaining('只返回原文') },
        { type: 'image_url', image_url: { url: image } },
      ] }],
    });
  });

  it('接口拒绝、返回空内容或网络失败均引导手动导入，不回显响应详情', async () => {
    request.mockResolvedValueOnce(new Response('敏感错误详情', { status: 401 }))
      .mockResolvedValueOnce(Response.json({ choices: [] }))
      .mockRejectedValueOnce(new Error('敏感错误详情'));
    for (const pattern of [/HTTP 401/, /未识别出文字/, /识图失败/]) {
      const error = await recognizeNoticeScreenshot(image, config).catch((reason: Error) => reason.message);
      expect(error).toMatch(pattern);
      expect(error).toContain('提取文字');
      expect(error).not.toContain('敏感错误详情');
    }
  });
});
