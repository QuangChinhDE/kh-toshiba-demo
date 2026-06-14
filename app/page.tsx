"use client";

import { useMemo, useRef, useState } from "react";
import {
  ArrowLeft,
  ArrowRight,
  Copy,
  Download,
  ExternalLink,
  FileSpreadsheet,
  ListChecks,
  RefreshCcw,
  Send,
  TableProperties,
  Upload,
  Wand2,
  X
} from "lucide-react";
import { STANDARD_COLUMNS, type AnalyzeMappingResponse, type MappingConfig, type MappingEntry, type ParsedWorkbook, type StandardColumn } from "@/lib/domain";
import { getSheetByName, parseWorkbookFromArrayBuffer } from "@/lib/excel";
import { transformRows } from "@/lib/mapping";
import {
  buildExportFileName,
  buildStandardExportTable,
  STANDARD_EXPORT_MIME_TYPE,
  STANDARD_EXPORT_SHEET_NAME
} from "@/lib/standard-export";

const PREVIEW_ROW_LIMIT = 15;

type Notice = {
  type: "info" | "success" | "error";
  text: string;
};

type SubmitResult = {
  ok: boolean;
  ticketUrl?: string | null;
  rowCount?: number;
  response?: unknown;
  fileReceived?: boolean | null;
  error?: string;
  status?: number;
  details?: unknown;
  debug?: {
    request?: unknown;
    response?: unknown;
    responseSummary?: unknown;
  };
};

type StepKey = "mapping" | "preview";

const BLANK_OPTION = "__blank";
const CONSTANT_OPTION = "__constant";
const CUSTOM_MODEL_OPTION = "__custom_model";
const OPENAI_MODEL_OPTIONS = [
  { value: "gpt-3.5-turbo", label: "gpt-3.5-turbo" },
  { value: "gpt-4o-mini", label: "gpt-4o-mini" },
  { value: "gpt-4.1-mini", label: "gpt-4.1-mini" },
  { value: "gpt-4.1", label: "gpt-4.1" },
  { value: CUSTOM_MODEL_OPTION, label: "Custom model" }
];

export default function Home() {
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [taxiPartner, setTaxiPartner] = useState("");
  const [file, setFile] = useState<File | null>(null);
  const [workbook, setWorkbook] = useState<ParsedWorkbook | null>(null);
  const [sheetName, setSheetName] = useState("");
  const [mapping, setMapping] = useState<MappingConfig | null>(null);
  const [analysis, setAnalysis] = useState<AnalyzeMappingResponse | null>(null);
  const [openAiApiKey, setOpenAiApiKey] = useState("");
  const [openAiModel, setOpenAiModel] = useState("gpt-3.5-turbo");
  const [customOpenAiModel, setCustomOpenAiModel] = useState("");
  const [ticketName, setTicketName] = useState("");
  const [ticketUsername, setTicketUsername] = useState("");
  const [submitResult, setSubmitResult] = useState<SubmitResult | null>(null);
  const [activeStep, setActiveStep] = useState<StepKey>("mapping");
  const [notice, setNotice] = useState<Notice | null>(null);
  const [isParsing, setIsParsing] = useState(false);
  const [isAnalyzing, setIsAnalyzing] = useState(false);
  const [isSubmitting, setIsSubmitting] = useState(false);

  const selectedSheet = useMemo(() => {
    if (!workbook) {
      return null;
    }

    return getSheetByName(workbook, sheetName);
  }, [workbook, sheetName]);

  const transformResult = useMemo(() => {
    if (!selectedSheet || !mapping) {
      return null;
    }

    return transformRows(selectedSheet.rows, mapping);
  }, [mapping, selectedSheet]);

  const previewRows = transformResult?.rows.slice(0, PREVIEW_ROW_LIMIT) ?? [];
  const selectedOpenAiModel =
    openAiModel === CUSTOM_MODEL_OPTION ? customOpenAiModel.trim() : openAiModel;
  const canAnalyze = Boolean(
    file &&
      taxiPartner.trim() &&
      selectedSheet &&
      openAiApiKey.trim() &&
      selectedOpenAiModel &&
      !isAnalyzing
  );
  const canOpenPreview = Boolean(mapping && transformResult);
  const canSubmit = Boolean(
    mapping &&
      transformResult?.rows.length &&
      ticketName.trim() &&
      ticketUsername.trim() &&
      !isSubmitting
  );
  const canExport = Boolean(transformResult?.rows.length);

  async function handleFileChange(event: React.ChangeEvent<HTMLInputElement>) {
    const nextFile = event.target.files?.[0];
    if (!nextFile) {
      return;
    }

    resetAnalysisState();
    setIsParsing(true);
    setNotice({ type: "info", text: "Reading Excel file..." });

    try {
      const parsedWorkbook = parseWorkbookFromArrayBuffer(await nextFile.arrayBuffer(), nextFile.name);
      setFile(nextFile);
      setWorkbook(parsedWorkbook);
      setSheetName(parsedWorkbook.sheets[0]?.name ?? "");
      setNotice({
        type: "success",
        text: `${nextFile.name} imported.`
      });
    } catch (error) {
      setNotice({ type: "error", text: getErrorMessage(error) });
    } finally {
      setIsParsing(false);
    }
  }

  async function handleAnalyze() {
    if (!file || !selectedSheet) {
      return;
    }

    setIsAnalyzing(true);
    setSubmitResult(null);
    setNotice({ type: "info", text: "Analyzing mapping..." });

    try {
      const formData = new FormData();
      formData.append("file", file);
      formData.append("taxiPartner", taxiPartner.trim());
      formData.append("sheetName", selectedSheet.name);
      formData.append("openAiApiKey", openAiApiKey.trim());
      formData.append("openAiModel", selectedOpenAiModel);

      const response = await fetch("/api/analyze-mapping", {
        method: "POST",
        body: formData
      });

      const result = await response.json();
      if (!response.ok) {
        throw new Error(result.error ?? "Mapping analysis failed.");
      }

      const analysisResponse = result as AnalyzeMappingResponse;
      setAnalysis(analysisResponse);
      setMapping(analysisResponse.mapping);
      setActiveStep("mapping");
      setNotice({
        type: analysisResponse.aiUsed ? "success" : "info",
        text: analysisResponse.aiUsed ? "AI mapping completed." : "Default mapping applied."
      });
    } catch (error) {
      setNotice({ type: "error", text: getErrorMessage(error) });
    } finally {
      setIsAnalyzing(false);
    }
  }

  function handleSheetChange(nextSheetName: string) {
    setSheetName(nextSheetName);
    resetAnalysisState();
    setActiveStep("mapping");
    setNotice({ type: "info", text: `${nextSheetName} selected.` });
  }

  function updateMapping(column: StandardColumn, patch: Partial<MappingEntry>) {
    setMapping((current) => {
      if (!current) {
        return current;
      }

      return {
        ...current,
        [column]: {
          ...current[column],
          ...patch
        }
      };
    });
    setSubmitResult(null);
  }

  function handleSourceChange(column: StandardColumn, value: string) {
    if (value === BLANK_OPTION) {
      updateMapping(column, {
        sourceType: "blank",
        sourceColumn: null,
        constantValue: null
      });
      return;
    }

    if (value === CONSTANT_OPTION) {
      updateMapping(column, {
        sourceType: "constant",
        sourceColumn: null,
        constantValue: mapping?.[column].constantValue ?? ""
      });
      return;
    }

    updateMapping(column, {
      sourceType: "column",
      sourceColumn: value,
      constantValue: null
    });
  }

  async function handleSubmitTicket() {
    if (!transformResult) {
      return;
    }

    setIsSubmitting(true);
    setSubmitResult(null);
    setNotice({ type: "info", text: "Submitting ticket to Base..." });

    try {
      const response = await fetch("/api/submit-ticket", {
        method: "POST",
        headers: {
          "Content-Type": "application/json"
        },
        body: JSON.stringify({
          name: ticketName.trim(),
          username: ticketUsername.trim(),
          taxiPartner: taxiPartner.trim(),
          rows: transformResult.rows
        })
      });
      const result = await response.json();

      if (!response.ok) {
        setSubmitResult({
          ...(result as SubmitResult),
          ok: false
        });
        setNotice({ type: "error", text: result.error ?? "Submit failed." });
        return;
      }

      setSubmitResult(result as SubmitResult);
      setNotice({
        type: "success",
        text: result.ticketUrl
          ? "Ticket created. Link is ready below."
          : "Ticket created. The API did not return a ticket link yet."
      });
    } catch (error) {
      setNotice({ type: "error", text: getErrorMessage(error) });
    } finally {
      setIsSubmitting(false);
    }
  }

  async function copyDebugValue(value: string) {
    try {
      await navigator.clipboard.writeText(value);
      setNotice({ type: "success", text: "Value copied." });
    } catch {
      setNotice({ type: "error", text: "Could not copy value." });
    }
  }

  async function handleExportExcel() {
    if (!transformResult?.rows.length) {
      return;
    }

    const XLSX = await import("xlsx");
    const table = buildStandardExportTable(transformResult.rows);
    const worksheet = XLSX.utils.aoa_to_sheet(table);
    const workbook = XLSX.utils.book_new();

    XLSX.utils.book_append_sheet(workbook, worksheet, STANDARD_EXPORT_SHEET_NAME);
    const buffer = XLSX.write(workbook, {
      bookType: "xlsx",
      type: "array"
    });
    const blob = new Blob([buffer], {
      type: STANDARD_EXPORT_MIME_TYPE
    });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");

    link.href = url;
    link.download = buildExportFileName(taxiPartner);
    document.body.appendChild(link);
    link.click();
    link.remove();
    URL.revokeObjectURL(url);
    setNotice({ type: "success", text: "Excel exported." });
  }

  function resetAnalysisState() {
    setMapping(null);
    setAnalysis(null);
    setSubmitResult(null);
    setActiveStep("mapping");
  }

  return (
    <main className="appShell">
      <header className="topbar">
        <div>
          <span className="eyebrow">TOSHIBA</span>
          <h1>Excel AI Mapper</h1>
        </div>
        <div className="topbarMeta">
          <span>{selectedSheet ? `${selectedSheet.rowCount} rows` : "No file"}</span>
          <span>{mapping ? "Mapping ready" : "Waiting"}</span>
        </div>
      </header>

      <section className="workspace">
        <aside className="controlPanel">
          <div className="ticketFields firstGroup">
            <div className="fieldGroup">
              <label htmlFor="openAiApiKey">OpenAI API key</label>
              <input
                id="openAiApiKey"
                type="password"
                value={openAiApiKey}
                onChange={(event) => {
                  setOpenAiApiKey(event.target.value);
                  resetAnalysisState();
                }}
                placeholder="Nhập OpenAI key để AI Mapping"
                autoComplete="off"
              />
              <p className="fieldHint">Tạm thời nhập OpenAI key tại đây, không đọc từ .env.</p>
            </div>
            <div className="fieldGroup">
              <label htmlFor="openAiModel">OpenAI model</label>
              <select
                id="openAiModel"
                value={openAiModel}
                onChange={(event) => {
                  setOpenAiModel(event.target.value);
                  resetAnalysisState();
                }}
              >
                {OPENAI_MODEL_OPTIONS.map((option) => (
                  <option key={option.value} value={option.value}>
                    {option.label}
                  </option>
                ))}
              </select>
            </div>
            {openAiModel === CUSTOM_MODEL_OPTION ? (
              <div className="fieldGroup">
                <label htmlFor="customOpenAiModel">Custom OpenAI model</label>
                <input
                  id="customOpenAiModel"
                  value={customOpenAiModel}
                  onChange={(event) => {
                    setCustomOpenAiModel(event.target.value);
                    resetAnalysisState();
                  }}
                  placeholder="Ví dụ: gpt-4o-mini"
                  autoComplete="off"
                />
              </div>
            ) : null}
          </div>

          <div className="fieldGroup">
            <label htmlFor="taxiPartner">Taxi Partner</label>
            <input
              id="taxiPartner"
              value={taxiPartner}
              onChange={(event) => {
                setTaxiPartner(event.target.value);
                resetAnalysisState();
              }}
              placeholder="XanhSM"
            />
          </div>

          <div className="fieldGroup">
            <label htmlFor="excelFile">Excel file</label>
            <input
              ref={fileInputRef}
              id="excelFile"
              className="srOnly"
              type="file"
              accept=".xlsx,.xls,.csv"
              onChange={handleFileChange}
            />
            <button
              className="secondaryButton"
              type="button"
              title="Import Excel"
              onClick={() => fileInputRef.current?.click()}
              disabled={isParsing}
            >
              <Upload size={18} />
              {isParsing ? "Reading..." : "Import Excel"}
            </button>
            {file ? (
              <div className="fileChip" title={file.name}>
                <FileSpreadsheet size={16} />
                <span>{file.name}</span>
              </div>
            ) : null}
          </div>

          {workbook ? (
            <div className="fieldGroup">
              <label htmlFor="sheetName">Sheet</label>
              <select
                id="sheetName"
                value={sheetName}
                onChange={(event) => handleSheetChange(event.target.value)}
              >
                {workbook.sheets.map((sheet) => (
                  <option key={sheet.name} value={sheet.name}>
                    {sheet.name}
                  </option>
                ))}
              </select>
            </div>
          ) : null}

          <div className="ticketFields">
            <div className="fieldGroup">
              <label htmlFor="ticketName">Ticket name</label>
              <input
                id="ticketName"
                value={ticketName}
                onChange={(event) => {
                  setTicketName(event.target.value);
                  setSubmitResult(null);
                }}
                placeholder="Nhập tên ticket trước khi bắn"
              />
            </div>
            <div className="fieldGroup">
              <label htmlFor="ticketUsername">Username</label>
              <input
                id="ticketUsername"
                value={ticketUsername}
                onChange={(event) => {
                  setTicketUsername(event.target.value);
                  setSubmitResult(null);
                }}
                placeholder="Nhập username trước khi bắn"
              />
            </div>
          </div>

          <div className="buttonRow">
            <button
              className="primaryButton"
              type="button"
              title="Analyze mapping"
              disabled={!canAnalyze}
              onClick={handleAnalyze}
            >
              <Wand2 size={18} />
              {isAnalyzing ? "Analyzing..." : "AI Mapping"}
            </button>
            <button
              className="iconButton"
              type="button"
              title="Reset"
              disabled={!file && !mapping && !submitResult}
              onClick={() => {
                setFile(null);
                setWorkbook(null);
                setSheetName("");
                resetAnalysisState();
                setOpenAiApiKey("");
                setOpenAiModel("gpt-3.5-turbo");
                setCustomOpenAiModel("");
                setTicketName("");
                setTicketUsername("");
                if (fileInputRef.current) {
                  fileInputRef.current.value = "";
                }
                setNotice(null);
              }}
            >
              <RefreshCcw size={18} />
            </button>
          </div>

          {notice ? <div className={`notice ${notice.type}`}>{notice.text}</div> : null}

          {analysis?.warnings.length ? (
            <div className="warningList">
              {analysis.warnings.map((warning) => (
                <p key={warning}>{warning}</p>
              ))}
            </div>
          ) : null}

          {selectedSheet ? (
            <div className="metrics">
              <div>
                <strong>{selectedSheet.headers.length}</strong>
                <span>Excel columns</span>
              </div>
              <div>
                <strong>{selectedSheet.rowCount}</strong>
                <span>Input rows</span>
              </div>
              <div>
                <strong>{transformResult?.rows.length ?? 0}</strong>
                <span>Output rows</span>
              </div>
            </div>
          ) : null}
        </aside>

        <section className="workPanel">
          <div className="stepTabs" role="tablist" aria-label="Mapping workflow">
            <button
              className={`stepTab ${activeStep === "mapping" ? "active" : ""}`}
              type="button"
              role="tab"
              aria-selected={activeStep === "mapping"}
              disabled
            >
              <ListChecks size={18} />
              <span>Step 1</span>
              <strong>Mapping</strong>
            </button>
            <button
              className={`stepTab ${activeStep === "preview" ? "active" : ""}`}
              type="button"
              role="tab"
              aria-selected={activeStep === "preview"}
              disabled
            >
              <TableProperties size={18} />
              <span>Step 2</span>
              <strong>Preview</strong>
            </button>
          </div>

          {activeStep === "mapping" ? (
            <section className="stepPanel" role="tabpanel">
              <div className="panelHeader stepHeader">
                <div>
                  <span className="eyebrow">Step 1</span>
                  <h2>Column rules</h2>
                </div>
                {mapping ? <span className="countPill">9 standard columns</span> : null}
              </div>

              {mapping && selectedSheet ? (
                <div className="mappingGrid">
                  {STANDARD_COLUMNS.map((column) => {
                    const entry = mapping[column];
                    const selectValue =
                      entry.sourceType === "column"
                        ? entry.sourceColumn ?? ""
                        : entry.sourceType === "constant"
                          ? CONSTANT_OPTION
                          : BLANK_OPTION;

                    return (
                      <div className="mappingRow" key={column}>
                        <div className="standardColumn">
                          <span>{column}</span>
                          <small>{formatConfidence(entry.confidence)}</small>
                        </div>
                        <select
                          aria-label={`${column} source`}
                          value={selectValue}
                          onChange={(event) => handleSourceChange(column, event.target.value)}
                        >
                          <option value={BLANK_OPTION}>Blank</option>
                          <option value={CONSTANT_OPTION}>Constant</option>
                          {selectedSheet.headers.map((header) => (
                            <option key={header} value={header}>
                              {header}
                            </option>
                          ))}
                        </select>
                        {entry.sourceType === "constant" ? (
                          <input
                            aria-label={`${column} constant`}
                            value={entry.constantValue ?? ""}
                            onChange={(event) =>
                              updateMapping(column, {
                                constantValue: event.target.value
                              })
                            }
                          />
                        ) : (
                          <div className="reasonText" title={entry.reason}>
                            {entry.reason || "Manual mapping"}
                          </div>
                        )}
                      </div>
                    );
                  })}
                </div>
              ) : (
                <div className="emptyState">
                  <FileSpreadsheet size={34} />
                  <span>Import Excel and run AI Mapping.</span>
                </div>
              )}

              <div className="stepFooter">
                <button
                  className="primaryButton compact"
                  type="button"
                  title="Go to preview"
                  disabled={!canOpenPreview}
                  onClick={() => setActiveStep("preview")}
                >
                  Next: Preview
                  <ArrowRight size={17} />
                </button>
              </div>
            </section>
          ) : (
            <section className="stepPanel previewStep" role="tabpanel">
              <div className="panelHeader stepHeader">
                <div>
                  <span className="eyebrow">Step 2</span>
                  <h2>Output preview</h2>
                </div>
                {transformResult ? (
                  <span className="countPill" title={`Showing first ${PREVIEW_ROW_LIMIT} rows`}>
                    {previewRows.length}/{transformResult.rows.length} rows
                  </span>
                ) : null}
              </div>

              <div className="previewContent">
                <PreviewTable rows={previewRows} />
              </div>

              <div className="stepFooter splitFooter">
                <button
                  className="secondaryButton compact"
                  type="button"
                  title="Back to mapping"
                  onClick={() => setActiveStep("mapping")}
                >
                  <ArrowLeft size={17} />
                  Back
                </button>
                <div className="footerActionGroup">
                  <button
                    className="secondaryButton compact"
                    type="button"
                    title="Export mapped Excel"
                    disabled={!canExport}
                    onClick={handleExportExcel}
                  >
                    <Download size={17} />
                    Export Excel
                  </button>
                  <button
                    className="primaryButton compact"
                    type="button"
                    title="Submit ticket to Base"
                    disabled={!canSubmit}
                    onClick={handleSubmitTicket}
                  >
                    <Send size={17} />
                    {isSubmitting ? "Submitting..." : "Submit"}
                  </button>
                </div>
              </div>

              {submitResult ? (
                <div className="resultOverlay" role="dialog" aria-modal="true" aria-labelledby="submitResultTitle">
                  <section className="resultModal">
                    <button
                      className="closeButton"
                      type="button"
                      title="Close"
                      onClick={() => setSubmitResult(null)}
                    >
                      <X size={18} />
                    </button>
                    <span className="eyebrow">Base ticket</span>
                    <h2 id="submitResultTitle">Submit result</h2>
                    {!submitResult.ok ? (
                      <div className="tableEmpty compactEmpty">
                        {submitResult.error ?? "Submit failed."}
                      </div>
                    ) : submitResult.ticketUrl ? (
                      <a
                        className="ticketLink"
                        href={submitResult.ticketUrl}
                        target="_blank"
                        rel="noreferrer"
                      >
                        <ExternalLink size={18} />
                        {submitResult.ticketUrl}
                      </a>
                    ) : (
                      <div className="tableEmpty compactEmpty">
                        Ticket was created, but Base API did not return a ticket link.
                      </div>
                    )}
                    <div className="debugGrid">
                      <DebugPanel
                        title="Excel file sent to Base edit"
                        value={getUploadDebugValue(submitResult)}
                        onCopy={copyDebugValue}
                      />
                    </div>
                  </section>
                </div>
              ) : null}
            </section>
          )}
        </section>
      </section>
    </main>
  );
}

function DebugPanel({
  title,
  value,
  onCopy
}: {
  title: string;
  value: string;
  onCopy: (value: string) => void | Promise<void>;
}) {
  return (
    <section className="debugPanel">
      <div className="debugPanelHeader">
        <h3>{title}</h3>
        <button
          className="copyButton"
          type="button"
          title="Copy value"
          disabled={!value}
          onClick={() => onCopy(value)}
        >
          <Copy size={15} />
          Copy
        </button>
      </div>
      <pre className="debugPre">{value || "No value."}</pre>
    </section>
  );
}

function PreviewTable({ rows }: { rows: Array<Record<StandardColumn, string | number>> }) {
  if (!rows.length) {
    return <div className="tableEmpty">No preview rows.</div>;
  }

  return (
    <div className="tableWrap">
      <table>
        <thead>
          <tr>
            {STANDARD_COLUMNS.map((column) => (
              <th key={column}>{column}</th>
            ))}
          </tr>
        </thead>
        <tbody>
          {rows.map((row, rowIndex) => (
            <tr key={`${row["Taxi Code"]}-${rowIndex}`}>
              {STANDARD_COLUMNS.map((column) => (
                <td key={column}>{row[column]}</td>
              ))}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}

function formatConfidence(confidence: number | undefined): string {
  if (confidence === undefined) {
    return "manual";
  }

  return `${Math.round(confidence * 100)}%`;
}

function getErrorMessage(error: unknown): string {
  return error instanceof Error ? error.message : "Unexpected error";
}

function getUploadDebugValue(result: SubmitResult): string {
  const debug = result.debug;
  if (!debug || typeof debug !== "object") {
    return "";
  }

  const payload = {
    request: debug.request ?? null,
    responseSummary: (debug as { responseSummary?: unknown }).responseSummary ?? null,
    fileReceived: (result as { fileReceived?: unknown }).fileReceived ?? null
  };

  return JSON.stringify(payload, null, 2);
}
