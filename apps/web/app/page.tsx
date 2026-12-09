"use client";

import { useEffect, useRef, useState } from "react";
import {
  ArrowDownToLine, ArrowLeft, ArrowRight, ArrowUpRight, BookOpen, Check, ChevronRight,
  CircleAlert, FileCheck2, FileText, ListChecks, LoaderCircle, LockKeyhole, ShieldCheck,
  UploadCloud, X,
} from "lucide-react";

type Stage = "uploaded" | "queued" | "validating" | "classifying" | "formatting" |
  "verifying" | "exporting" | "completed" | "failed";
type Status = { id: string; status: Stage; message?: string; metadata?: Record<string, string> };
type Report = Status & {
  profile: string;
  version: string;
  pages?: number;
  changes: string[];
  warnings: string[];
  pending: string[];
  limitations: string[];
  integrity?: { passed: boolean; original_blocks: number; images: number; tables: number };
  elements: Record<string, number>;
  elapsed_seconds: number;
};
type Profile = { fonts: string[]; name: string; version: string; max_upload_bytes: number };
const stages: { key: Stage; name: string }[] = [
  { key: "validating", name: "Validando documento" },
  { key: "classifying", name: "Identificando estrutura" },
  { key: "formatting", name: "Aplicando formatação" },
  { key: "verifying", name: "Validando resultado" },
  { key: "exporting", name: "Gerando arquivos" },
];
const fields = [
  ["institution", "Instituição", 160], ["course", "Curso", 160],
  ["authors", "Nome dos autores", 240], ["title", "Título do trabalho", 240],
  ["subtitle", "Subtítulo (opcional)", 200], ["discipline", "Disciplina", 160],
  ["professor", "Nome do professor", 160], ["city", "Cidade", 120], ["year", "Ano", 4],
  ["nature", "Natureza do trabalho", 400],
] as const;
const toggles = [
  ["cover", "Gerar capa"], ["title_page", "Gerar folha de rosto"], ["toc", "Gerar sumário"],
] as const;

async function api<T>(url: string, init?: RequestInit): Promise<T> {
  const response = await fetch(`/api/v1${url}`, init);
  if (!response.ok) {
    const data = await response.json().catch(() => ({}));
    const description = data.errors?.[0]?.message?.replace(/^Value error, /, "");
    throw new Error(description || data.detail || "Não foi possível completar esta etapa.");
  }
  return (response.status === 204 ? undefined : await response.json()) as T;
}

function Brand() {
  return <a className="brand" href="/" aria-label="Normaliza, página inicial">
    <span className="brand-mark"><FileCheck2 size={22} strokeWidth={1.9} /></span>
    <span>normaliza<span className="brand-dot">.</span></span>
  </a>;
}

export default function Home() {
  const input = useRef<HTMLInputElement>(null);
  const focus = useRef<HTMLHeadingElement>(null);
  const [screen, setScreen] = useState<"upload" | "config" | "processing" | "result">("upload");
  const [file, setFile] = useState<File | null>(null);
  const [dragging, setDragging] = useState(false);
  const [job, setJob] = useState<Status | null>(null);
  const [report, setReport] = useState<Report | null>(null);
  const [profiles, setProfiles] = useState<Profile[]>([]);
  const [error, setError] = useState("");
  const [busy, setBusy] = useState(false);
  const uploadLimit = profiles[0]?.max_upload_bytes ?? 10 * 1024 * 1024;
  const sizeLabel = `${(uploadLimit / (1024 * 1024)).toLocaleString("pt-BR", { maximumFractionDigits: 2 })} MB`;

  useEffect(() => {
    let cancelled = false;
    api<Profile[]>("/profiles").then((rules) => {
      if (!cancelled) setProfiles(rules);
    }).catch(() => { /* The upload action can retry the profile request. */ });
    return () => { cancelled = true; };
  }, []);

  useEffect(() => {
    if (screen !== "upload") focus.current?.focus();
  }, [screen]);

  useEffect(() => {
    if (screen !== "processing" || !job?.id) return;
    const identifier = job.id;
    let cancelled = false;
    let timer: ReturnType<typeof setTimeout>;
    async function poll() {
      try {
        const status = await api<Status>(`/documents/${identifier}/status`);
        if (cancelled) return;
        setError("");
        setJob(status);
        if (status.status === "completed" || status.status === "failed") {
          const result = await api<Report>(`/documents/${identifier}/report`);
          if (cancelled) return;
          setReport(result);
          setScreen("result");
          return;
        }
      } catch (cause) {
        if (cancelled) return;
        setError(cause instanceof Error ? cause.message : "Falha ao consultar o processamento.");
      }
      timer = setTimeout(poll, 700);
    }
    void poll();
    return () => { cancelled = true; clearTimeout(timer); };
  }, [screen, job?.id]);

  function selectFile(candidate?: File) {
    if (!candidate) return;
    if (!candidate.name.toLowerCase().endsWith(".docx") || candidate.size > uploadLimit || !candidate.size) {
      setFile(null);
      setError(`Escolha um arquivo .docx válido com até ${sizeLabel}.`);
      return;
    }
    setFile(candidate);
    setError("");
  }

  async function upload() {
    if (!file) { input.current?.click(); return; }
    setBusy(true);
    setError("");
    try {
      const rules = profiles.length ? profiles : await api<Profile[]>("/profiles");
      const form = new FormData();
      form.set("file", file);
      const status = await api<Status>("/documents", { method: "POST", body: form });
      setProfiles(rules);
      setJob(status);
      setScreen("config");
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : "Falha ao enviar arquivo.");
    } finally {
      setBusy(false);
    }
  }

  async function start(event: React.FormEvent<HTMLFormElement>) {
    event.preventDefault();
    if (!job) return;
    const data = new FormData(event.currentTarget);
    const options = Object.fromEntries([
      ...fields.map(([key]) => [key, data.get(key) || ""]),
      ...toggles.map(([key]) => [key, data.has(key)]),
      ["font", data.get("font")],
      ["layout", data.get("layout")],
    ]);
    setBusy(true);
    setError("");
    try {
      const status = await api<Status>(`/documents/${job.id}/normalize`, {
        method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify(options),
      });
      setJob(status);
      setScreen("processing");
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : "Falha ao iniciar a normalização.");
    } finally {
      setBusy(false);
    }
  }

  async function reset() {
    setBusy(true);
    setError("");
    try {
      if (job && screen !== "processing") {
        await api(`/documents/${job.id}`, { method: "DELETE" }).catch((cause: Error) => {
          if (!cause.message.includes("expirada")) throw cause;
        });
      }
      setJob(null);
      setReport(null);
      setFile(null);
      setScreen("upload");
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : "Falha ao remover o documento.");
    } finally {
      setBusy(false);
    }
  }

  const step = screen === "upload" ? 0 : screen === "config" ? 1 : 2;
  const completed = report?.status === "completed";
  const base = job ? `/api/v1/documents/${job.id}` : "";
  const phase = stages.findIndex(({ key }) => job?.status === key);

  return <div className="shell">
    <header className="topbar">
      <div className="container top-inner">
        <Brand />
        <a className="top-link" href="#como-funciona"><BookOpen size={17} /> Como funciona</a>
      </div>
    </header>

    <main className="container main">
      {screen === "upload" ? <div className="hero">
        <div className="hero-copy">
          <span className="eyebrow"><span /> FORMATAÇÃO ACADÊMICA</span>
          <h1>Você escreve.<br /><em>Nós formatamos.</em></h1>
          <p className="intro">Envie seu trabalho em Word e receba uma versão formatada com um perfil baseado na ABNT. O conteúdo original é preservado.</p>
          <div className="hero-features">
            <span><FileCheck2 size={17} /> DOCX e PDF</span>
            <i aria-hidden="true" />
            <span><ShieldCheck size={17} /> Conteúdo preservado</span>
          </div>
        </div>

        <section className="card upload-card" aria-labelledby="upload-title">
          <Steps active={step} />
          <div className="card-body">
            <h2 id="upload-title">Envie seu documento</h2>
            <p className="subtitle">Comece com o arquivo Word do seu trabalho.</p>
            <input ref={input} type="file" accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
              className="sr-only" tabIndex={-1} aria-label="Escolher arquivo DOCX"
              onChange={(event) => { selectFile(event.target.files?.[0]); event.target.value = ""; }} />
            <div className={`dropzone ${dragging ? "dragging" : ""} ${file ? "selected" : ""}`}
              onDragOver={(event) => { event.preventDefault(); if (!busy) setDragging(true); }}
              onDragLeave={(event) => { if (!event.currentTarget.contains(event.relatedTarget as Node)) setDragging(false); }}
              onDrop={(event) => { event.preventDefault(); setDragging(false); if (!busy) selectFile(event.dataTransfer.files[0]); }}>
              {file ? <div className="file-selected">
                <span className="upload-icon"><FileText size={25} /></span>
                <strong title={file.name}>{file.name}</strong>
                <span className="file-spec">{(file.size / 1024).toLocaleString("pt-BR", { maximumFractionDigits: 0 })} KB</span>
                <button type="button" className="remove" onClick={() => setFile(null)} disabled={busy} aria-label="Remover arquivo"><X size={18} /></button>
              </div> : <button type="button" className="drop-button" onClick={() => input.current?.click()} disabled={busy}>
                <span className="upload-icon"><UploadCloud size={26} strokeWidth={1.8} /></span>
                <strong>Arraste seu arquivo aqui</strong>
                <span className="choose">ou <b>selecione do seu computador</b></span>
                <span className="file-spec">.DOCX <span>·</span> Até {sizeLabel}</span>
              </button>}
            </div>
            {error && <ErrorMessage message={error} />}
            <button className="primary full" type="button" onClick={upload} disabled={busy}>
              {busy ? <LoaderCircle size={17} className="animate-spin" /> : null}
              {busy ? "Validando arquivo…" : "Iniciar normalização"}
              {!busy && <ArrowRight size={18} />}
            </button>
            <p className="private"><LockKeyhole size={14} /> Seu arquivo fica disponível temporariamente.</p>
          </div>
        </section>
      </div> : <section className="card workflow">
        <Steps active={step} />
        <div className="card-body">
          {screen === "config" && <form key={job?.id} onSubmit={start} autoComplete="off">
            <div className="workflow-title">
              <h1 tabIndex={-1} ref={focus}>Configure seu documento</h1>
              <p className="subtitle">Escolha a fonte e informe os dados para os elementos que deseja gerar.</p>
            </div>
            <div className="attached-file"><FileText size={17} /><span>{file?.name}</span><Check size={17} /></div>
            <fieldset><legend>Dados acadêmicos</legend>
              <p className="subtitle">Revise os dados identificados neste DOCX e preencha os campos necessários que estiverem vazios.</p>
              <div className="form-grid">{fields.map(([key, label, max]) => <label key={key}>
                {label}
                {key === "nature" ? <textarea name={key} maxLength={max} rows={2} defaultValue={job?.metadata?.[key] ?? ""} /> :
                  <input name={key} autoComplete="off" defaultValue={job?.metadata?.[key] ?? ""} maxLength={max} inputMode={key === "year" ? "numeric" : undefined}
                    pattern={key === "year" ? "[0-9]{4}" : undefined} />}
              </label>)}</div>
            </fieldset>
            <fieldset><legend>Formatação</legend>
              <div className="font-label">
                <label htmlFor="font">Fonte</label>
                <select id="font" name="font" defaultValue={profiles[0]?.fonts[0]}>
                  {profiles[0]?.fonts.map(font => <option key={font}>{font}</option>)}
                </select>
              </div>
              <div className="font-label">
                <label htmlFor="layout">Perfil de paginação</label>
                <select id="layout" name="layout" defaultValue="completo">
                  <option value="completo">Trabalho acadêmico completo</option>
                  <option value="compacto">Trabalho acadêmico compacto</option>
                </select>
              </div>
              <div className="choices">{toggles.map(([key, label]) => <label key={key}>
                <input type="checkbox" name={key} /> {label}
              </label>)}</div>
            </fieldset>
            {error && <ErrorMessage message={error} />}
            <div className="actions spread">
              <button type="button" className="secondary" disabled={busy} onClick={reset}><ArrowLeft size={17} /> Trocar arquivo</button>
              <button type="submit" className="primary" disabled={busy}>
                {busy ? "Iniciando…" : "Formatar documento"} <ArrowRight size={17} />
              </button>
            </div>
          </form>}

          {screen === "processing" && <div className="processing">
            <span className="upload-icon"><LoaderCircle size={26} className="animate-spin" /></span>
            <h1 tabIndex={-1} ref={focus}>Formatando seu trabalho</h1>
            <p className="subtitle" role="status">{phase >= 0 ? stages[phase].name : "Aguardando processamento"}</p>
            <ol className="stage-list">{stages.map(({ key, name }, index) => <li key={key} className={index === phase ? "current" : ""}>
              <span>{index < phase ? <Check size={15} /> : index === phase ? <LoaderCircle size={15} className="animate-spin" /> : index + 1}</span>
              {name}
            </li>)}</ol>
            {error && <ErrorMessage message={error} />}
          </div>}

          {screen === "result" && report && <div className="results">
            <div className="result-heading">
              <span className={`upload-icon ${completed ? "success" : ""}`}>{completed ? <FileCheck2 size={26} /> : <CircleAlert size={26} />}</span>
              <div>
                <h1 tabIndex={-1} ref={focus}>{completed ? "Seu documento está pronto" : "Processamento interrompido"}</h1>
                <p className="subtitle">{completed ? `${report.pages} ${report.pages === 1 ? "página" : "páginas"} · Perfil ${profiles[0]?.name || report.profile} v${report.version}` : report.message}</p>
              </div>
            </div>
            {completed && <>
              <div className="actions">
                <a className="primary" href={`${base}/download/docx`}><ArrowDownToLine size={17} /> Baixar DOCX</a>
                <a className="secondary" href={`${base}/download/pdf`}><ArrowDownToLine size={17} /> Baixar PDF</a>
              </div>
              <div className="preview-header"><h2>Prévia do PDF</h2>
                <a href={`${base}/preview`} target="_blank" rel="noreferrer">Abrir PDF <ArrowUpRight size={15} /></a>
              </div>
              <iframe className="pdf" title="Prévia do documento formatado" src={`${base}/preview#view=FitH`} />
            </>}
            <div className="report">
              <h2>Relatório de normalização</h2>
              {report.integrity?.passed && <p className="verified"><ShieldCheck size={17} /> Integridade verificada · {report.integrity.original_blocks} blocos originais preservados</p>}
              <ReportList title="Alterações realizadas" values={report.changes} />
              <ReportList title="Avisos e pendências" values={[...report.warnings, ...report.pending]} />
              <ReportList title="Limitações" values={report.limitations} />
              <details><summary>Elementos identificados</summary>
                <dl>{Object.entries(report.elements).filter(([, count]) => count > 0).map(([kind, count]) =>
                  <div key={kind}><dt>{kind}</dt><dd>{count}</dd></div>)}</dl>
              </details>
              <p className="subtitle">Tempo de processamento: {report.elapsed_seconds.toLocaleString("pt-BR", { maximumFractionDigits: 2 })} s</p>
            </div>
            {error && <ErrorMessage message={error} />}
            <button type="button" className="secondary" disabled={busy} onClick={reset}><ArrowLeft size={17} /> Formatar outro documento</button>
          </div>}
        </div>
      </section>}

      <section className="how" id="como-funciona" aria-labelledby="how-title">
        <div className="how-heading"><h2 id="how-title">Como funciona</h2><span /></div>
        <div className="how-grid">
          <How icon={<UploadCloud size={21} />} title="Envie seu trabalho" text={`Use um arquivo Word (.docx) de até ${sizeLabel}.`} />
          <How icon={<ListChecks size={21} />} title="Ajuste a formatação" text="Escolha a fonte, a capa e os elementos opcionais." />
          <How icon={<ArrowDownToLine size={21} />} title="Baixe os arquivos" text="Confira a prévia e o relatório antes de baixar." />
        </div>
      </section>
    </main>
    <footer><div className="container footer-inner"><span>Normaliza</span><span>Ferramenta de formatação acadêmica</span></div></footer>
  </div>;
}

function Steps({ active }: { active: number }) {
  const labels = ["Envio", "Configuração", "Resultado"];
  return <ol className="steps" aria-label="Etapas da normalização">{labels.map((label, index) =>
    <li key={label} aria-current={index === active ? "step" : undefined} className={index <= active ? "step-active" : ""}>
      {index > 0 && <ChevronRight size={15} className="step-divider" aria-hidden="true" />}
      <span className="step-number">{index < active ? <Check size={13} /> : index + 1}</span>{label}
    </li>
  )}</ol>;
}

function How({ icon, title, text }: { icon: React.ReactNode; title: string; text: string }) {
  return <div className="how-item"><span className="how-icon">{icon}</span><div><h3>{title}</h3><p>{text}</p></div></div>;
}

function ErrorMessage({ message }: { message: string }) {
  return <p className="error" role="alert"><CircleAlert size={17} /> {message}</p>;
}

function ReportList({ title, values }: { title: string; values: string[] }) {
  if (!values.length) return null;
  return <div className="report-section"><h3>{title}</h3><ul>{values.map((item, index) => <li key={index}>{item}</li>)}</ul></div>;
}
