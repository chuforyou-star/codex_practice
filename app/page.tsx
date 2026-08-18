"use client";

import { ChangeEvent, ReactNode, useMemo, useState } from "react";

type Provider = "openai" | "gemini";
type Step = 1 | 2 | 3;

const PROVIDER_DEFAULTS: Record<Provider, { label: string; model: string }> = {
  openai: { label: "OpenAI", model: "Luna" },
  gemini: { label: "Gemini", model: "Gemini 3.5 Flash-Lite" },
};

const SAMPLE_MARKDOWN = `# AI 신약개발 플랫폼 평가위원회

## 회의 개요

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
  let documentEntry: { method: number; compressedSize: number; localOffset: number } | undefined;

  while (cursor < centralOffset + centralSize) {
    if (readUint32(view, cursor) !== 0x02014b50) break;
    const method = view.getUint16(cursor + 10, true);
    const compressedSize = readUint32(view, cursor + 20);
    const nameLength = view.getUint16(cursor + 28, true);
    const extraLength = view.getUint16(cursor + 30, true);
    const commentLength = view.getUint16(cursor + 32, true);
    const localOffset = readUint32(view, cursor + 42);
    const name = decoder.decode(new Uint8Array(buffer, cursor + 46, nameLength));
    if (name === "word/document.xml") {
      documentEntry = { method, compressedSize, localOffset };
      break;
    }
    cursor += 46 + nameLength + extraLength + commentLength;
  }

  if (!documentEntry) throw new Error("DOCX 본문을 찾을 수 없습니다.");
  const localNameLength = view.getUint16(documentEntry.localOffset + 26, true);
  const localExtraLength = view.getUint16(documentEntry.localOffset + 28, true);
  const dataStart = documentEntry.localOffset + 30 + localNameLength + localExtraLength;
  const compressed = new Uint8Array(buffer, dataStart, documentEntry.compressedSize);
  let xmlBytes: Uint8Array;
  if (documentEntry.method === 0) {
    xmlBytes = compressed;
  } else if (documentEntry.method === 8) {
    const stream = new Blob([compressed]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
    xmlBytes = new Uint8Array(await new Response(stream).arrayBuffer());
  } else {
    throw new Error("지원하지 않는 DOCX 압축 방식입니다.");
  }

  const xml = new DOMParser().parseFromString(decoder.decode(xmlBytes), "application/xml");
  if (xml.getElementsByTagName("parsererror").length) throw new Error("DOCX 본문 XML을 해석할 수 없습니다.");
  const namespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const lines = Array.from(xml.getElementsByTagNameNS(namespace, "p"))
    .map((paragraph) => Array.from(paragraph.getElementsByTagNameNS(namespace, "t")).map((node) => node.textContent ?? "").join(""))
    .map((line) => line.trim())
    .filter(Boolean);
  if (!lines.length) throw new Error("DOCX에서 전사문 텍스트를 찾지 못했습니다.");
  return lines.join("\n");
}

function renderInline(text: string): ReactNode[] {
  return text.split(/(\*\*.*?\*\*)/g).map((part, index) =>
    part.startsWith("**") && part.endsWith("**") ? <strong key={index}>{part.slice(2, -2)}</strong> : <span key={index}>{part}</span>,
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
          return <ul key={index}>{lines.map((line) => <li key={line}>{renderInline(line.replace(/^-\s+/, ""))}</li>)}</ul>;
        }
        if (lines[0].startsWith("# ")) return <h2 key={index}>{renderInline(lines[0].slice(2))}</h2>;
        if (lines[0].startsWith("## ")) return <h3 key={index}>{renderInline(lines[0].slice(3))}</h3>;
        if (lines.every((line) => line.includes("|"))) {
          const rows = lines.filter((line) => !/^\s*\|?\s*:?-+/.test(line));
          return <div className="markdown-table" key={index}>{rows.map((row) => <div className="markdown-table-row" key={row}>{row.split("|").map((cell) => cell.trim()).filter(Boolean).map((cell) => <span key={cell}>{renderInline(cell)}</span>)}</div>)}</div>;
        }
        return <p key={index}>{renderInline(lines.join(" "))}</p>;
      })}
    </div>
  );
}

async function summarizeWithOpenAI(apiKey: string, model: string, transcript: string, style: string, length: string, notes: string) {
  const response = await fetch("https://api.openai.com/v1/chat/completions", {
    method: "POST",
    headers: { "Content-Type": "application/json", Authorization: `Bearer ${apiKey}` },
    body: JSON.stringify({
      model,
      temperature: 0.2,
      messages: [
        { role: "system", content: `당신은 실무 회의록 편집자입니다. 전사문에 없는 담당자, 기한, 결정은 추정하지 말고 비워 두세요. 한국어 Markdown으로 작성하세요. 요약 스타일은 ${style}, 분량은 ${length}입니다. ${notes ? `추가 지침: ${notes}` : ""}` },
        { role: "user", content: `회의 개요, 안건, 핵심 논의, 결정사항, 액션아이템, 미결사항, 리스크를 포함해 다음 전사문을 회의록으로 변환하세요.\n\n${transcript}` },
      ],
    }),
  });
  const data = await response.json();
  if (!response.ok) throw new Error(data?.error?.message ?? "OpenAI 요청에 실패했습니다.");
  return data?.choices?.[0]?.message?.content ?? "요약 결과가 비어 있습니다.";
}

async function summarizeWithGemini(apiKey: string, model: string, transcript: string, style: string, length: string, notes: string) {
  const endpoint = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(model)}:generateContent?key=${encodeURIComponent(apiKey)}`;
  const prompt = `당신은 실무 회의록 편집자입니다. 전사문에 없는 담당자, 기한, 결정은 추정하지 말고 비워 두세요. 한국어 Markdown으로 작성하세요. 요약 스타일은 ${style}, 분량은 ${length}입니다. ${notes ? `추가 지침: ${notes}` : ""}\n\n회의 개요, 안건, 핵심 논의, 결정사항, 액션아이템, 미결사항, 리스크를 포함해 다음 전사문을 회의록으로 변환하세요.\n\n${transcript}`;
  const response = await fetch(endpoint, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      contents: [{ parts: [{ text: prompt }] }],
      generationConfig: { temperature: 0.2 },
    }),
  });
  const data = await response.json();
  if (!response.ok) throw new Error(data?.error?.message ?? "Gemini 요청에 실패했습니다.");
  return data?.candidates?.[0]?.content?.parts?.map((part: { text?: string }) => part.text ?? "").join("\n") ?? "요약 결과가 비어 있습니다.";
}

const STEPS = [
  { id: 1, name: "Input", detail: "자료 입력" },
  { id: 2, name: "Process", detail: "요약 설정" },
  { id: 3, name: "Output", detail: "결과 확인" },
];

export default function Home() {
  const [step, setStep] = useState<Step>(1);
  const [provider, setProvider] = useState<Provider>("openai");
  const [apiKey, setApiKey] = useState("");
  const [showKey, setShowKey] = useState(false);
  const [model, setModel] = useState(PROVIDER_DEFAULTS.openai.model);
  const [inputMode, setInputMode] = useState<"file" | "text">("file");
  const [fileName, setFileName] = useState("");
  const [transcript, setTranscript] = useState("");
  const [style, setStyle] = useState("실무형");
  const [length, setLength] = useState("표준");
  const [notes, setNotes] = useState("");
  const [result, setResult] = useState("");
  const [isSummarizing, setIsSummarizing] = useState(false);
  const [error, setError] = useState("");

  const characterCount = useMemo(() => transcript.length.toLocaleString("ko-KR"), [transcript]);
  const inputReady = Boolean(apiKey.trim() && transcript.trim());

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
      setTranscript(await extractDocxText(file));
      setInputMode("file");
    } catch (fileError) {
      setTranscript("");
      setError(fileError instanceof Error ? fileError.message : "파일을 읽지 못했습니다.");
    }
  };

  const handleGenerate = async () => {
    if (!inputReady) {
      setError("API 키와 전사문을 모두 입력해 주세요.");
      setStep(1);
      return;
    }
    setError("");
    setIsSummarizing(true);
    try {
      const markdown = provider === "openai"
        ? await summarizeWithOpenAI(apiKey.trim(), model.trim(), transcript, style, length, notes)
        : await summarizeWithGemini(apiKey.trim(), model.trim(), transcript, style, length, notes);
      setResult(markdown);
      setStep(3);
    } catch (summaryError) {
      setError(summaryError instanceof Error ? summaryError.message : "요약 중 오류가 발생했습니다.");
    } finally {
      setIsSummarizing(false);
    }
  };

  const downloadResult = (extension: "md" | "txt") => {
    if (!result) return;
    const blob = new Blob([result], { type: extension === "md" ? "text/markdown;charset=utf-8" : "text/plain;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const anchor = document.createElement("a");
    anchor.href = url;
    anchor.download = `meeting-minutes.${extension}`;
    anchor.click();
    URL.revokeObjectURL(url);
  };

  return (
    <main className="site-shell">
      <header className="topbar">
        <a className="brand" href="#top" aria-label="MinuteFlow 홈"><span className="brand-mark">M</span><span>MinuteFlow</span></a>
        <div className="topbar-note"><span className="live-dot" /> 브라우저에서 바로 처리</div>
      </header>

      <section className="hero compact-hero" id="top">
        <div className="hero-copy"><div className="eyebrow"><span>MEETING INTELLIGENCE / 3 STEPS</span><i /></div><h1>전사문을 넣고,<br /><em>결과만</em> 가져가세요.</h1><p>입력부터 설정, 최종 보고서까지 세 화면으로 나눠 한 단계씩 처리합니다.</p></div>
        <div className="hero-card"><div className="hero-card-label">WORKFLOW / 03</div><div className="hero-card-step done"><b>01</b><span>INPUT</span><em>자료 입력</em></div><div className="hero-card-step active"><b>02</b><span>PROCESS</span><em>요약 설정</em></div><div className="hero-card-step"><b>03</b><span>OUTPUT</span><em>결과 확인</em></div><div className="hero-card-stamp">READY<br /><small>TO SHARE</small></div></div>
      </section>

      <section className="workspace" aria-label="회의록 요약 작업 영역">
        <div className="workspace-heading"><div><span className="section-kicker">WORKFLOW</span><h2>회의록 만들기</h2></div><span className="privacy-note">API 키는 저장하지 않고 이 브라우저 세션에서만 사용됩니다.</span></div>
        <nav className="stepper" aria-label="회의록 생성 단계">
          {STEPS.map((item) => <button key={item.id} type="button" className={`${step === item.id ? "current" : ""} ${step > item.id ? "complete" : ""}`} onClick={() => item.id < step || (item.id === 3 && result) ? setStep(item.id as Step) : undefined} disabled={item.id > step && !(item.id === 3 && result)}><span className="step-number">{String(item.id).padStart(2, "0")}</span><span><b>{item.name}</b><small>{item.detail}</small></span>{item.id < 3 && <i>→</i>}</button>)}
        </nav>

        <div className="screen-card">
          {step === 1 && <section className="screen-content input-screen"><div className="screen-heading"><div><span className="screen-kicker">01 / INPUT</span><h3>자료를 입력하세요.</h3><p>API 키, 모델 설정, 파일 또는 회의록 전문을 입력합니다.</p></div><span className="screen-badge">필수 입력 2개</span></div><div className="input-layout"><div className="form-column"><div className="field-block"><label className="field-label">요약 엔진</label><div className="provider-toggle" role="group" aria-label="요약 엔진"><button type="button" className={provider === "openai" ? "active" : ""} onClick={() => handleProviderChange("openai")}><b>O</b> OpenAI</button><button type="button" className={provider === "gemini" ? "active" : ""} onClick={() => handleProviderChange("gemini")}><b>✦</b> Gemini</button></div></div><div className="two-fields"><div className="field-block"><label className="field-label" htmlFor="api-key">{PROVIDER_DEFAULTS[provider].label} API 키</label><div className="key-input-wrap"><input id="api-key" type={showKey ? "text" : "password"} value={apiKey} onChange={(event) => setApiKey(event.target.value)} placeholder="API 키 입력" autoComplete="off" /><button type="button" onClick={() => setShowKey(!showKey)}>{showKey ? "숨김" : "표시"}</button></div></div><div className="field-block"><label className="field-label" htmlFor="model">모델</label><input className="text-input" id="model" value={model} onChange={(event) => setModel(event.target.value)} /></div></div></div><div className="source-column"><div className="source-tabs"><button type="button" className={inputMode === "file" ? "active" : ""} onClick={() => setInputMode("file")}>파일 업로드</button><button type="button" className={inputMode === "text" ? "active" : ""} onClick={() => setInputMode("text")}>전문 붙여넣기</button></div>{inputMode === "file" ? <label className="upload-zone" htmlFor="transcript-file"><input id="transcript-file" type="file" accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document" onChange={handleFile} /><span className="upload-icon">↑</span><strong>{fileName || "회의록 DOCX를 끌어놓거나 선택"}</strong><small>DOCX · 브라우저에서 텍스트만 추출</small></label> : <textarea className="transcript-input" value={transcript} onChange={(event) => { setTranscript(event.target.value); setFileName(""); }} placeholder="회의 전사문 전문을 붙여넣으세요." />}</div></div><div className="screen-footer"><span>{transcript ? `${fileName || "전문 입력"} · ${characterCount}자` : "자료를 입력하면 다음 단계가 열립니다."}</span><button className="primary-button" type="button" onClick={() => inputReady ? setStep(2) : setError("API 키와 전사문을 모두 입력해 주세요.")} disabled={!inputReady}>다음: Process <b>→</b></button></div>{error && <p className="error-message" role="alert">{error}</p>}</section>}

          {step === 2 && <section className="screen-content process-screen"><div className="screen-heading"><div><span className="screen-kicker">02 / PROCESS</span><h3>어떤 회의록으로 만들까요?</h3><p>요약 스타일과 출력 분량을 선택하면 설정에 맞춰 생성합니다.</p></div><span className="screen-badge">Input 완료</span></div><div className="process-layout"><div><div className="setting-block"><label className="field-label">요약 스타일</label><div className="choice-grid">{[{name:"실무형",desc:"결정과 할 일을 중심으로"},{name:"임원 보고형",desc:"핵심만 빠르게 파악"},{name:"상세 기록형",desc:"논의 흐름까지 보존"}].map((item) => <button key={item.name} type="button" className={style === item.name ? "selected" : ""} onClick={() => setStyle(item.name)}><span className="choice-radio">{style === item.name ? "✓" : ""}</span><b>{item.name}</b><small>{item.desc}</small></button>)}</div></div><div className="setting-block"><label className="field-label">출력 분량</label><div className="length-toggle">{["간결", "표준", "상세"].map((item) => <button key={item} type="button" className={length === item ? "active" : ""} onClick={() => setLength(item)}>{item}</button>)}</div></div><div className="setting-block"><label className="field-label" htmlFor="notes">추가 지침 <small>(선택)</small></label><textarea className="notes-input" id="notes" value={notes} onChange={(event) => setNotes(event.target.value)} placeholder="예: 결정사항과 담당자 중심으로 정리" /></div></div><aside className="process-summary"><span className="summary-label">CURRENT SETUP</span><div className="summary-row"><span>엔진</span><b>{PROVIDER_DEFAULTS[provider].label}</b></div><div className="summary-row"><span>모델</span><b>{model}</b></div><div className="summary-row"><span>입력</span><b>{fileName || "전문 입력"}</b></div><div className="summary-row"><span>분량</span><b>{length}</b></div><div className="summary-rule" /><p>전사문에 없는 담당자·기한·결정은 추정하지 않고 비워 둡니다.</p></aside></div><div className="screen-footer"><button className="secondary-button" type="button" onClick={() => setStep(1)}>← 이전</button><button className="primary-button" type="button" onClick={handleGenerate} disabled={isSummarizing}>{isSummarizing ? "요약 생성 중..." : "요약 시작하기"} <b>→</b></button></div>{error && <p className="error-message" role="alert">{error}</p>}</section>}

          {step === 3 && <section className="screen-content output-screen"><div className="screen-heading"><div><span className="screen-kicker">03 / OUTPUT</span><h3>최종 보고서를 확인하세요.</h3><p>결과를 검토하고 Markdown 파일로 다운로드할 수 있습니다.</p></div><span className="screen-badge success">생성 완료</span></div><div className="output-layout"><article className="report-viewer"><div className="viewer-toolbar"><span><i className="green-dot" /> Markdown preview</span><span>{length} · {style}</span></div><div className="report-scroll"><MarkdownPreview markdown={result || SAMPLE_MARKDOWN} /></div></article><aside className="output-aside"><div className="output-metric"><span>REPORT STATUS</span><strong>READY</strong><small>검토 후 바로 공유할 수 있습니다.</small></div><div className="output-details"><div><span>엔진</span><b>{PROVIDER_DEFAULTS[provider].label}</b></div><div><span>모델</span><b>{model}</b></div><div><span>입력 분량</span><b>{characterCount}자</b></div></div><button className="download-button" type="button" onClick={() => downloadResult("md")} disabled={!result}>Markdown 다운로드 <b>↓</b></button><button className="secondary-button full" type="button" onClick={() => navigator.clipboard?.writeText(result || SAMPLE_MARKDOWN)}>결과 복사</button><button className="text-button" type="button" onClick={() => setStep(2)}>설정으로 돌아가기</button></aside></div></section>}
        </div>
      </section>
      <footer className="footer"><span>MinuteFlow</span><span>실무자의 시간을 아끼는 회의록</span><span>© 2026</span></footer>
    </main>
  );
}
