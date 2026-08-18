"use client";

import { ChangeEvent, ReactNode, useMemo, useState } from "react";

type Provider = "openai" | "gemini";

const PROVIDER_DEFAULTS: Record<Provider, { label: string; model: string }> = {
  openai: { label: "OpenAI", model: "Luna" },
  gemini: { label: "Gemini", model: "Gemini 3.5 Flash-Lite" },
};

const SAMPLE_MARKDOWN = `## 회의 개요

- 회의 목적: AI 신약개발 플랫폼 구축지원사업 2단계 평가
- 핵심 결론: A등급 조건부 선정, 지원금 10억 8천만 원
- 참석: 평가위원 4명, 발표자 1명, 간사 1명

## 결정사항

- 데이터셋 확보 및 검증계획서 제출
- 선행기술조사 결과서 제출
- 파일럿 제약사 1곳 이상 MOU 체결 확인서 제출

## 액션아이템

- 데이터셋 검증계획서를 협약 전 제출
- 선행기술조사 결과서를 협약 전 제출
- 파일럿 제약사와의 MOU 체결을 완료하고 확인서 제출`;

function readUint32(view: DataView, offset: number) {
  return view.getUint32(offset, true);
}

async function extractDocxText(file: File) {
  const buffer = await file.arrayBuffer();
  const view = new DataView(buffer);
  let eocd = -1;

  for (let offset = buffer.byteLength - 22; offset >= 0; offset -= 1) {
    if (readUint32(view, offset) === 0x06054b50) {
      eocd = offset;
      break;
    }
  }
  if (eocd < 0) throw new Error("DOCX 압축 구조를 읽을 수 없습니다.");

  const centralSize = readUint32(view, eocd + 12);
  const centralOffset = readUint32(view, eocd + 16);
  const decoder = new TextDecoder();
  let cursor = centralOffset;
  let documentEntry:
    | { method: number; compressedSize: number; localOffset: number }
    | undefined;

  while (cursor < centralOffset + centralSize) {
    if (readUint32(view, cursor) !== 0x02014b50) break;
    const method = view.getUint16(cursor + 10, true);
    const compressedSize = readUint32(view, cursor + 20);
    const nameLength = view.getUint16(cursor + 28, true);
    const extraLength = view.getUint16(cursor + 30, true);
    const commentLength = view.getUint16(cursor + 32, true);
    const localOffset = readUint32(view, cursor + 42);
    const name = decoder.decode(
      new Uint8Array(buffer, cursor + 46, nameLength),
    );

    if (name === "word/document.xml") {
      documentEntry = { method, compressedSize, localOffset };
      break;
    }
    cursor += 46 + nameLength + extraLength + commentLength;
  }

  if (!documentEntry) throw new Error("DOCX 본문을 찾을 수 없습니다.");
  const localOffset = documentEntry.localOffset;
  const localNameLength = view.getUint16(localOffset + 26, true);
  const localExtraLength = view.getUint16(localOffset + 28, true);
  const dataStart = localOffset + 30 + localNameLength + localExtraLength;
  const compressed = new Uint8Array(
    buffer,
    dataStart,
    documentEntry.compressedSize,
  );
  let xmlBytes: Uint8Array;

  if (documentEntry.method === 0) {
    xmlBytes = compressed;
  } else if (documentEntry.method === 8) {
    const stream = new Blob([compressed]).stream().pipeThrough(
      new DecompressionStream("deflate-raw"),
    );
    xmlBytes = new Uint8Array(await new Response(stream).arrayBuffer());
  } else {
    throw new Error("지원하지 않는 DOCX 압축 방식입니다.");
  }

  const xml = new DOMParser().parseFromString(
    decoder.decode(xmlBytes),
    "application/xml",
  );
  if (xml.getElementsByTagName("parsererror").length) {
    throw new Error("DOCX 본문 XML을 해석할 수 없습니다.");
  }

  const namespace =
    "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const paragraphs = Array.from(xml.getElementsByTagNameNS(namespace, "p"));
  const lines = paragraphs
    .map((paragraph) =>
      Array.from(paragraph.getElementsByTagNameNS(namespace, "t"))
        .map((node) => node.textContent ?? "")
        .join(""),
    )
    .map((line) => line.trim())
    .filter(Boolean);

  if (!lines.length) throw new Error("DOCX에서 전사문 텍스트를 찾지 못했습니다.");
  return lines.join("\n");
}

function renderInline(text: string): ReactNode[] {
  return text.split(/(\*\*.*?\*\*)/g).map((part, index) =>
    part.startsWith("**") && part.endsWith("**") ? (
      <strong key={index}>{part.slice(2, -2)}</strong>
    ) : (
      <span key={index}>{part}</span>
    ),
  );
}

function MarkdownPreview({ markdown }: { markdown: string }) {
  const blocks = markdown.split(/\n\s*\n/).filter(Boolean);
  return (
    <div className="markdown-preview">
      {blocks.map((block, index) => {
        const lines = block.split("\n").filter((line) => line.trim());
        if (!lines.length) return null;
        if (lines.every((line) => line.trim().startsWith("- "))) {
          return (
            <ul key={index}>
              {lines.map((line) => (
                <li key={line}>{renderInline(line.replace(/^-\s+/, ""))}</li>
              ))}
            </ul>
          );
        }
        if (lines[0].startsWith("## ")) {
          return <h3 key={index}>{renderInline(lines[0].slice(3))}</h3>;
        }
        if (lines[0].startsWith("# ")) {
          return <h2 key={index}>{renderInline(lines[0].slice(2))}</h2>;
        }
        if (lines.every((line) => line.includes("|"))) {
          const rows = lines.filter((line) => !/^\s*\|?\s*:?-+/.test(line));
          return (
            <div className="markdown-table" key={index}>
              {rows.map((row) => (
                <div className="markdown-table-row" key={row}>
                  {row
                    .split("|")
                    .map((cell) => cell.trim())
                    .filter(Boolean)
                    .map((cell) => (
                      <span key={cell}>{renderInline(cell)}</span>
                    ))}
                </div>
              ))}
            </div>
          );
        }
        return <p key={index}>{renderInline(lines.join(" "))}</p>;
      })}
    </div>
  );
}

async function summarizeWithOpenAI(
  apiKey: string,
  model: string,
  transcript: string,
) {
  const response = await fetch("https://api.openai.com/v1/chat/completions", {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
      Authorization: `Bearer ${apiKey}`,
    },
    body: JSON.stringify({
      model,
      temperature: 0.2,
      messages: [
        {
          role: "system",
          content:
            "당신은 실무 회의록 편집자입니다. 전사문에 없는 담당자, 기한, 결정은 추정하지 말고 비워 두세요. 한국어 Markdown으로 회의 개요, 안건, 핵심 논의, 결정사항, 액션아이템, 미결사항, 리스크를 간결하게 작성하세요.",
        },
        { role: "user", content: `다음 전사문을 회의록으로 변환하세요.\n\n${transcript}` },
      ],
    }),
  });
  const data = await response.json();
  if (!response.ok) throw new Error(data?.error?.message ?? "OpenAI 요청에 실패했습니다.");
  return data?.choices?.[0]?.message?.content ?? "요약 결과가 비어 있습니다.";
}

async function summarizeWithGemini(
  apiKey: string,
  model: string,
  transcript: string,
) {
  const endpoint = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(model)}:generateContent?key=${encodeURIComponent(apiKey)}`;
  const response = await fetch(endpoint, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      contents: [
        {
          parts: [
            {
              text: `당신은 실무 회의록 편집자입니다. 전사문에 없는 담당자, 기한, 결정은 추정하지 말고 비워 두세요. 한국어 Markdown으로 회의 개요, 안건, 핵심 논의, 결정사항, 액션아이템, 미결사항, 리스크를 간결하게 작성하세요.\n\n전사문:\n${transcript}`,
            },
          ],
        },
      ],
      generationConfig: { temperature: 0.2 },
    }),
  });
  const data = await response.json();
  if (!response.ok) throw new Error(data?.error?.message ?? "Gemini 요청에 실패했습니다.");
  return (
    data?.candidates?.[0]?.content?.parts?.map((part: { text?: string }) => part.text ?? "").join("\n") ??
    "요약 결과가 비어 있습니다."
  );
}

export default function Home() {
  const [provider, setProvider] = useState<Provider>("openai");
  const [apiKey, setApiKey] = useState("");
  const [showKey, setShowKey] = useState(false);
  const [model, setModel] = useState(PROVIDER_DEFAULTS.openai.model);
  const [fileName, setFileName] = useState("");
  const [transcript, setTranscript] = useState("");
  const [result, setResult] = useState(SAMPLE_MARKDOWN);
  const [isExample, setIsExample] = useState(true);
  const [isSummarizing, setIsSummarizing] = useState(false);
  const [error, setError] = useState("");

  const characterCount = useMemo(() => transcript.length.toLocaleString("ko-KR"), [transcript]);

  const handleProviderChange = (nextProvider: Provider) => {
    setProvider(nextProvider);
    setModel(PROVIDER_DEFAULTS[nextProvider].model);
    setError("");
  };

  const handleFile = async (event: ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (!file) return;
    setError("");
    setFileName(file.name);
    try {
      const text = await extractDocxText(file);
      setTranscript(text);
      setIsExample(false);
    } catch (fileError) {
      setTranscript("");
      setError(fileError instanceof Error ? fileError.message : "파일을 읽지 못했습니다.");
    }
  };

  const handleSummarize = async () => {
    if (!transcript) {
      setError("먼저 회의록 DOCX 파일을 업로드해 주세요.");
      return;
    }
    if (!apiKey.trim()) {
      setError(`${PROVIDER_DEFAULTS[provider].label} API 키를 입력해 주세요.`);
      return;
    }
    setError("");
    setIsSummarizing(true);
    try {
      const markdown = provider === "openai"
        ? await summarizeWithOpenAI(apiKey.trim(), model.trim(), transcript)
        : await summarizeWithGemini(apiKey.trim(), model.trim(), transcript);
      setResult(markdown);
      setIsExample(false);
    } catch (summaryError) {
      setError(summaryError instanceof Error ? summaryError.message : "요약 중 오류가 발생했습니다.");
    } finally {
      setIsSummarizing(false);
    }
  };

  return (
    <main className="site-shell">
      <header className="topbar">
        <a className="brand" href="#top" aria-label="MinuteFlow 홈">
          <span className="brand-mark">M</span>
          <span>MinuteFlow</span>
        </a>
        <div className="topbar-note"><span className="live-dot" /> 브라우저에서 바로 처리</div>
      </header>

      <section className="hero" id="top">
        <div className="hero-copy">
          <div className="eyebrow"><span>MEETING INTELLIGENCE</span><i /></div>
          <h1>회의 전사문을,<br /><em>결정 가능한</em> 회의록으로.</h1>
          <p>전사문 파일 하나를 올리고, 원하는 AI 엔진을 선택하세요. 핵심 논의와 결정사항, 액션아이템을 실무 문서로 정리합니다.</p>
          <div className="hero-points">
            <span><b>01</b> DOCX 업로드</span>
            <span><b>02</b> 엔진 선택</span>
            <span><b>03</b> Markdown 결과</span>
          </div>
        </div>
        <div className="hero-card">
          <div className="hero-card-label">MINUTES / 01</div>
          <div className="hero-card-line wide" /><div className="hero-card-line" /><div className="hero-card-line short" />
          <div className="hero-card-divider" />
          <div className="hero-card-grid"><span>결정사항</span><strong>03</strong><span>액션아이템</span><strong>06</strong></div>
          <div className="hero-card-stamp">READY<br /><small>TO SHARE</small></div>
        </div>
      </section>

      <section className="workspace" aria-label="회의록 요약 작업 영역">
        <div className="workspace-heading">
          <div><span className="section-kicker">WORKSPACE</span><h2>회의록 만들기</h2></div>
          <span className="privacy-note">API 키는 저장하지 않고 이 브라우저 세션에서만 사용됩니다.</span>
        </div>

        <div className="workflow-grid">
          <section className="control-panel">
            <div className="step-heading"><span>01</span><div><h3>전사문 업로드</h3><p>.docx 파일을 올려주세요.</p></div></div>
            <label className="upload-zone" htmlFor="transcript-file">
              <input id="transcript-file" type="file" accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document" onChange={handleFile} />
              <span className="upload-icon">↑</span>
              <strong>{fileName || "회의록 파일을 끌어놓거나 선택"}</strong>
              <small>DOCX · 브라우저에서 텍스트만 추출</small>
            </label>
            <div className="file-meta"><span>{fileName ? "업로드 완료" : "파일 미선택"}</span><b>{characterCount}자</b></div>

            <div className="panel-rule" />
            <div className="step-heading"><span>02</span><div><h3>요약 엔진 선택</h3><p>사용 중인 API 키를 직접 입력하세요.</p></div></div>
            <div className="provider-toggle" role="group" aria-label="요약 엔진">
              {(Object.keys(PROVIDER_DEFAULTS) as Provider[]).map((item) => (
                <button key={item} className={provider === item ? "active" : ""} onClick={() => handleProviderChange(item)} type="button"><span>{item === "openai" ? "O" : "✦"}</span>{PROVIDER_DEFAULTS[item].label}</button>
              ))}
            </div>
            <label className="field-label" htmlFor="api-key">{PROVIDER_DEFAULTS[provider].label} API 키</label>
            <div className="key-input-wrap"><input id="api-key" type={showKey ? "text" : "password"} value={apiKey} onChange={(event) => setApiKey(event.target.value)} placeholder="sk-... 또는 API 키 입력" autoComplete="off" /><button type="button" onClick={() => setShowKey(!showKey)}>{showKey ? "숨김" : "표시"}</button></div>
            <label className="field-label" htmlFor="model">모델</label>
            <input className="text-input" id="model" value={model} onChange={(event) => setModel(event.target.value)} />
            <button className="summarize-button" type="button" onClick={handleSummarize} disabled={isSummarizing}>{isSummarizing ? "회의록을 정리하는 중..." : "회의록 생성하기"}<span>↗</span></button>
            {error && <p className="error-message" role="alert">{error}</p>}
          </section>

          <section className="result-panel">
            <div className="result-topline"><div className="step-heading"><span>03</span><div><h3>회의록 결과</h3><p>Markdown으로 바로 확인하고 복사하세요.</p></div></div><span className={isExample ? "status-chip example" : "status-chip"}>{isExample ? "예시 결과" : "생성 완료"}</span></div>
            <div className="result-toolbar"><span><i className="green-dot" /> {isExample ? "샘플 미리보기" : "AI 요약 결과"}</span><span>MARKDOWN</span></div>
            <div className="result-scroll"><MarkdownPreview markdown={result} /></div>
            <div className="result-footer"><span>회의 개요 · 논의 · 결정 · 액션아이템</span><button type="button" onClick={() => navigator.clipboard?.writeText(result)}>결과 복사 <span>↗</span></button></div>
          </section>
        </div>
      </section>

      <footer className="footer"><span>MinuteFlow</span><span>실무자의 시간을 아끼는 회의록</span><span>© 2026</span></footer>
    </main>
  );
}
