/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useRef } from 'react';
import { GoogleGenAI } from '@google/genai';
import ReactMarkdown from 'react-markdown';
import remarkGfm from 'remark-gfm';
import rehypeRaw from 'rehype-raw';
import { FileText, Settings, Sparkles, Copy, Check, AlertCircle, Loader2, Upload } from 'lucide-react';
// @ts-ignore
import * as mammoth from 'mammoth';
import TurndownService from 'turndown';
// @ts-ignore
import { gfm } from 'turndown-plugin-gfm';

const ai = new GoogleGenAI({ apiKey: process.env.GEMINI_API_KEY });

export default function App() {
  const [requirements, setRequirements] = useState('');
  const [draft, setDraft] = useState('');
  const [result, setResult] = useState('');
  const [isProcessing, setIsProcessing] = useState(false);
  const [error, setError] = useState('');
  const [copied, setCopied] = useState(false);
  const [imageMap, setImageMap] = useState<Record<string, string>>({});
  const fileInputRef = useRef<HTMLInputElement>(null);

  const handleFileUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    try {
      const arrayBuffer = await file.arrayBuffer();
      const newImageMap: Record<string, string> = {};
      let imageCounter = 0;

      const options = {
        convertImage: mammoth.images.imgElement(function(image) {
          return image.read("base64").then(function(imageBuffer) {
            imageCounter++;
            const id = `__IMAGE_${imageCounter}__`;
            newImageMap[id] = "data:" + image.contentType + ";base64," + imageBuffer;
            return { src: id, alt: `图片 ${imageCounter}` };
          });
        })
      };

      const result = await mammoth.convertToHtml({ arrayBuffer }, options);
      const html = result.value;

      const turndownService = new TurndownService({ headingStyle: 'atx' });
      turndownService.use(gfm);
      const markdown = turndownService.turndown(html);

      setImageMap(newImageMap);
      setDraft(markdown);
      setError('');
    } catch (err) {
      console.error(err);
      setError('读取 Word 文档失败，请确保上传的是有效的 .docx 文件。');
    }
    // Reset input so the same file can be uploaded again if needed
    if (fileInputRef.current) {
      fileInputRef.current.value = '';
    }
  };

  const handleFormat = async () => {
    if (!draft.trim()) {
      setError('请提供论文初稿内容。');
      return;
    }

    setIsProcessing(true);
    setError('');
    setResult('');

    try {
      const baseRules = `1. **综合规范**：这是一篇【大学生毕业论文】，请务必严格按照中国大陆高校本科毕业论文的标准学术规范进行排版。将用户提供的【特定排版要求】与【毕业论文通用规范】结合。
2. **目录与层级**：仔细检查并自动生成【目录】（Table of Contents）。**务必检查章节编号的逻辑连贯性**（例如：不能出现两个“第五章”或编号跳跃），自动修正初稿中错误的章节序号，确保层级结构准确无误。
3. **论文结构**：确保包含标准的毕业论文结构（如中英文摘要、目录、引言/绪论、正文各章节、结论、致谢、参考文献等），如果缺失结构标记，请根据内容合理推断并添加适当的标题层级。
4. **正文引用标号**：正文中的参考文献引用标号（如[1]或【1】）必须改为上标格式，请使用HTML标签 <sup>[1]</sup>。
5. **文末参考文献**：底下的参考文献列表必须以**段落的形式排版**（如 [1] 作者. 标题...），**不要**使用Markdown的无序列表（* 或 -），严格遵循 GB/T 7714 参考文献著录规则。
6. **表格**：保留Markdown表格格式。`;

      const prompt = `你是一个专业的学术论文排版助手。
请根据以下【特定排版要求】和【基础排版规则】，对【论文初稿】进行格式排版和逻辑修正。

**严格遵守以下规则：**
1. **绝对不要**修改论文的核心内容、学术观点、数据或论述。
2. **允许并必须**修正明显的格式和编号逻辑错误（如章节序号重复、错乱等）。
3. 如果要求中包含字体、字号等Markdown无法直接体现的格式，请在文档开头用Markdown引用块（>）简要说明这些格式要求已应用。
4. **极其重要**：初稿中可能包含 Markdown 表格（如 |...|...|）和图片占位符（如 ![图片 X](__IMAGE_Y__)）。你**必须原样保留**所有的表格内容和图片占位符，绝对不能删除、修改或遗漏它们！
5. **极其重要**：正文中的文献引用（如[1]）请务必使用 <sup>[1]</sup> 标签包裹，变成右上角上标形式。文末的参考文献请使用普通段落排版，不要用列表。
6. 直接输出排版后的论文内容，不要包含任何多余的解释或客套话。

【基础排版规则】：
${baseRules}

【特定排版要求】（用户提供，优先级最高）：
${requirements.trim() ? requirements : '（用户未提供特定要求，请完全按照基础排版规则执行）'}

【论文初稿】：
${draft}`;

      const response = await ai.models.generateContent({
        model: 'gemini-3.1-pro-preview',
        contents: prompt,
      });

      setResult(response.text || '');
    } catch (err: any) {
      console.error(err);
      setError(err.message || '处理过程中发生错误，请重试。');
    } finally {
      setIsProcessing(false);
    }
  };

  const handleCopy = async () => {
    try {
      const htmlNode = document.getElementById('markdown-result');
      if (htmlNode && navigator.clipboard && window.ClipboardItem) {
        const htmlContent = `
          <html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" xmlns="http://www.w3.org/TR/REC-html40">
          <head><meta charset="utf-8"></head>
          <body>${htmlNode.innerHTML}</body>
          </html>
        `;
        const clipboardItem = new ClipboardItem({
          'text/plain': new Blob([result], { type: 'text/plain' }),
          'text/html': new Blob([htmlContent], { type: 'text/html' })
        });
        await navigator.clipboard.write([clipboardItem]);
      } else {
        await navigator.clipboard.writeText(result);
      }
      setCopied(true);
      setTimeout(() => setCopied(false), 2000);
    } catch (err) {
      console.error('Copy failed', err);
      // Fallback
      navigator.clipboard.writeText(result).then(() => {
        setCopied(true);
        setTimeout(() => setCopied(false), 2000);
      });
    }
  };

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 font-sans">
      {/* Header */}
      <header className="bg-white border-b border-slate-200 sticky top-0 z-10">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 h-16 flex items-center justify-between">
          <div className="flex items-center gap-2 text-indigo-600">
            <Sparkles className="w-6 h-6" />
            <h1 className="text-xl font-semibold tracking-tight text-slate-900">论文排版助手</h1>
          </div>
          <div className="text-sm text-slate-500">
            AI 驱动的学术格式化工具
          </div>
        </div>
      </header>

      {/* Main Content */}
      <main className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-8">
        <div className="grid grid-cols-1 lg:grid-cols-2 gap-8">
          
          {/* Left Column: Inputs */}
          <div className="space-y-6">
            <div className="bg-white rounded-2xl shadow-sm border border-slate-200 p-6">
              <div className="flex items-center gap-2 mb-4 text-slate-800">
                <Settings className="w-5 h-5 text-indigo-500" />
                <h2 className="text-lg font-medium">排版要求文档</h2>
              </div>
              <p className="text-sm text-slate-500 mb-4">
                请在此处粘贴论文的格式要求（可选）。如果留空，将自动使用标准学术论文格式并生成目录。
              </p>
              <textarea
                value={requirements}
                onChange={(e) => setRequirements(e.target.value)}
                placeholder="例如：一级标题居中，二级标题左对齐，参考文献采用APA格式...（留空则使用默认标准格式）"
                className="w-full h-48 p-4 bg-slate-50 border border-slate-200 rounded-xl focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 outline-none transition-all resize-none text-sm"
              />
            </div>

            <div className="bg-white rounded-2xl shadow-sm border border-slate-200 p-6">
              <div className="flex items-center justify-between mb-4">
                <div className="flex items-center gap-2 text-slate-800">
                  <FileText className="w-5 h-5 text-indigo-500" />
                  <h2 className="text-lg font-medium">论文初稿内容</h2>
                </div>
                <div>
                  <input
                    type="file"
                    accept=".docx"
                    ref={fileInputRef}
                    onChange={handleFileUpload}
                    className="hidden"
                  />
                  <button
                    onClick={() => fileInputRef.current?.click()}
                    className="flex items-center gap-1.5 px-3 py-1.5 text-sm font-medium text-indigo-600 bg-indigo-50 hover:bg-indigo-100 rounded-lg transition-colors cursor-pointer"
                  >
                    <Upload className="w-4 h-4" />
                    上传 .docx 文件
                  </button>
                </div>
              </div>
              <p className="text-sm text-slate-500 mb-4">
                请在此处粘贴需要排版的论文初稿纯文本，或点击右上角上传 Word (.docx) 文档。
              </p>
              <textarea
                value={draft}
                onChange={(e) => setDraft(e.target.value)}
                placeholder="在此粘贴您的论文内容，或上传 .docx 文件..."
                className="w-full h-96 p-4 bg-slate-50 border border-slate-200 rounded-xl focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 outline-none transition-all resize-none text-sm"
              />
            </div>

            {error && (
              <div className="flex items-center gap-2 text-red-600 bg-red-50 p-4 rounded-xl text-sm border border-red-100">
                <AlertCircle className="w-5 h-5 shrink-0" />
                <p>{error}</p>
              </div>
            )}

            <button
              onClick={handleFormat}
              disabled={isProcessing}
              className="w-full py-4 bg-indigo-600 hover:bg-indigo-700 disabled:bg-indigo-400 text-white rounded-xl font-medium transition-colors flex items-center justify-center gap-2 shadow-sm cursor-pointer"
            >
              {isProcessing ? (
                <>
                  <Loader2 className="w-5 h-5 animate-spin" />
                  正在智能排版中...
                </>
              ) : (
                <>
                  <Sparkles className="w-5 h-5" />
                  开始排版
                </>
              )}
            </button>
          </div>

          {/* Right Column: Output */}
          <div className="bg-white rounded-2xl shadow-sm border border-slate-200 flex flex-col h-[calc(100vh-8rem)] sticky top-24">
            <div className="p-6 border-b border-slate-100 flex items-center justify-between bg-white rounded-t-2xl">
              <div className="flex items-center gap-2 text-slate-800">
                <Check className="w-5 h-5 text-emerald-500" />
                <h2 className="text-lg font-medium">排版结果</h2>
              </div>
              {result && (
                <button
                  onClick={handleCopy}
                  className="flex items-center gap-1.5 px-3 py-1.5 text-sm font-medium text-slate-600 hover:text-indigo-600 hover:bg-indigo-50 rounded-lg transition-colors cursor-pointer"
                >
                  {copied ? <Check className="w-4 h-4" /> : <Copy className="w-4 h-4" />}
                  {copied ? '已复制' : '复制结果'}
                </button>
              )}
            </div>
            
            <div className="flex-1 overflow-auto p-6 bg-slate-50 rounded-b-2xl">
              {result ? (
                <div id="markdown-result" className="prose prose-slate prose-sm sm:prose-base max-w-none academic-content">
                  <ReactMarkdown 
                    remarkPlugins={[remarkGfm]}
                    rehypePlugins={[rehypeRaw]}
                    components={{
                      img: ({node, ...props}) => {
                        if (!props.src) return null;
                        return <img {...props} alt={props.alt || ''} />;
                      }
                    }}
                  >
                    {result.replace(/__IMAGE_\d+__/g, (match) => imageMap[match] || match)}
                  </ReactMarkdown>
                </div>
              ) : (
                <div className="h-full flex flex-col items-center justify-center text-slate-400 space-y-4">
                  <FileText className="w-12 h-12 opacity-20" />
                  <p className="text-sm">排版后的论文将显示在这里</p>
                </div>
              )}
            </div>
          </div>

        </div>
      </main>
    </div>
  );
}
