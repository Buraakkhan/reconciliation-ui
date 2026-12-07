import React, { useMemo, useRef, useState } from 'react';
import {
  AlertCircle,
  Download,
  FileSpreadsheet,
  Play,
  RotateCcw,
  Search,
  Upload,
} from 'lucide-react';
import {
  DailyPsfNpsResult,
  ParsedDailyFile,
  downloadDailyPsfFinal,
  parseDailyFile,
  runDailyPsfNps,
} from './dailyPsfNps';

type FalseFilter = 'any_false' | 'psf_false' | 'nps_false' | 'both_false' | 'not_found';
const PAGE_SIZE = 50;

export default function DailyPsfNpsView() {
  const [tableFile, setTableFile] = useState<ParsedDailyFile | null>(null);
  const [leadFile, setLeadFile] = useState<ParsedDailyFile | null>(null);
  const [result, setResult] = useState<DailyPsfNpsResult | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [dragTarget, setDragTarget] = useState<'table' | 'lead' | null>(null);

  const [falseFilter, setFalseFilter] = useState<FalseFilter>('any_false');
  const [searchQuery, setSearchQuery] = useState('');
  const [page, setPage] = useState(1);

  const tableInputRef = useRef<HTMLInputElement>(null);
  const leadInputRef = useRef<HTMLInputElement>(null);

  async function handleFileSelect(kind: 'table' | 'lead', file: File) {
    setError(null);
    setResult(null);
    try {
      const buffer = await file.arrayBuffer();
      const parsed = parseDailyFile(file.name, buffer);
      if (kind === 'table') {
        setTableFile(parsed);
      } else {
        setLeadFile(parsed);
      }
    } catch (err) {
      setError(err instanceof Error ? err.message : 'File read karne mein error aaya.');
    }
  }

  function executeRun(tOverride?: ParsedDailyFile, lOverride?: ParsedDailyFile) {
    const t = tOverride ?? tableFile;
    const l = lOverride ?? leadFile;
    if (!t || !l) return;

    setError(null);
    try {
      const res = runDailyPsfNps(t, l);
      setResult(res);
      setPage(1);
      setFalseFilter('any_false');
    } catch (err) {
      setResult(null);
      setError(err instanceof Error ? err.message : 'DailyPsfNps run failed.');
    }
  }

  function handleReset() {
    setTableFile(null);
    setLeadFile(null);
    setResult(null);
    setError(null);
    setSearchQuery('');
    setPage(1);
    if (tableInputRef.current) tableInputRef.current.value = '';
    if (leadInputRef.current) leadInputRef.current.value = '';
  }

  const filteredRows = useMemo(() => {
    if (!result) return [];
    const q = searchQuery.trim().toLowerCase();
    const baseList =
      falseFilter === 'not_found'
        ? result.allFinalRows.filter((r) => !r.foundInLead)
        : result.falseRows.filter((r) => {
            if (falseFilter === 'psf_false') return r.psfMatch === false;
            if (falseFilter === 'nps_false') return r.npsMatch === false;
            if (falseFilter === 'both_false') return r.bothMatch === false;
            return r.hasAnyFalse;
          });

    if (!q) return baseList;
    return baseList.filter((r) => {
      const hay = `${r.key} ${r.remark} ${r.psfFinal} ${r.npsFinal} ${r.psfLead} ${r.npsLead}`.toLowerCase();
      return hay.includes(q);
    });
  }, [result, falseFilter, searchQuery]);

  const totalPages = Math.max(1, Math.ceil(filteredRows.length / PAGE_SIZE));
  const pagedRows = useMemo(() => {
    const start = (page - 1) * PAGE_SIZE;
    return filteredRows.slice(start, start + PAGE_SIZE);
  }, [filteredRows, page]);

  const categoryTotals = useMemo(() => {
    if (!result) return [];
    const buckets = {
      Complete: { category: 'Complete', count: 0, falseCount: 0, notFoundCount: 0 },
      Partial: { category: 'Partial', count: 0, falseCount: 0, notFoundCount: 0 },
      'No Response': { category: 'No Response', count: 0, falseCount: 0, notFoundCount: 0 },
    };
    for (const item of result.remarkCounts) {
      const lower = item.remark.toLowerCase();
      const target = lower.startsWith('complete')
        ? buckets.Complete
        : lower.startsWith('partial')
        ? buckets.Partial
        : buckets['No Response'];
      target.count += item.count;
      target.falseCount += item.falseCount;
      target.notFoundCount += item.notFoundCount;
    }
    return [buckets.Complete, buckets.Partial, buckets['No Response']];
  }, [result]);

  const renderDropzone = (
    kind: 'table' | 'lead',
    info: ParsedDailyFile | null,
    inputRef: React.RefObject<HTMLInputElement | null>
  ) => {
    const isTable = kind === 'table';
    return (
      <div
        className={`dropzone ${dragTarget === kind ? 'dragging' : ''} ${info ? 'loaded' : ''}`}
        onClick={() => inputRef.current?.click()}
        onDragOver={(e) => {
          e.preventDefault();
          setDragTarget(kind);
        }}
        onDragLeave={() => setDragTarget(null)}
        onDrop={(e) => {
          e.preventDefault();
          setDragTarget(null);
          const f = e.dataTransfer.files?.[0];
          if (f) handleFileSelect(kind, f);
        }}
      >
        <input
          ref={inputRef}
          type="file"
          accept=".csv,.xlsx,.xlsm,.xls"
          style={{ display: 'none' }}
          onChange={(e) => {
            const f = e.target.files?.[0];
            if (f) handleFileSelect(kind, f);
          }}
        />
        <div className="dropzone-header">
          <div>
            <div className="dropzone-title-row">
              <span className={`file-badge ${isTable ? 'sqs' : 'rezo'}`}>
                {isTable ? 'TODAY TABLE' : 'YESTERDAY LEAD'}
              </span>
              <h3>
                {info
                  ? info.fileName
                  : isTable
                  ? 'PsfKaraBlasterFinalTable_....csv'
                  : 'YesterdayUPdatedPsfLead_....csv'}
              </h3>
            </div>
            <p className="dropzone-sub">
              {isTable
                ? 'Aaj ki Table CSV / Excel file upload karein'
                : 'Kal ki Lead CSV / Excel file upload karein'}
            </p>
          </div>
          <div style={{ color: info ? 'var(--primary)' : 'var(--text-muted)' }}>
            {info ? <FileSpreadsheet size={24} /> : <Upload size={22} />}
          </div>
        </div>

        {info && (
          <div className="file-meta">
            <span className="chip ok">Loaded</span>
            <span className="chip">Total Rows: {info.rowCount.toLocaleString()}</span>
          </div>
        )}
      </div>
    );
  };

  return (
    <>
      <div className="upload-grid">
        {renderDropzone('table', tableFile, tableInputRef)}
        {renderDropzone('lead', leadFile, leadInputRef)}
      </div>

      <div className="config-bar">
        <div className="config-group">
          {(tableFile || leadFile) && (
            <button type="button" className="btn btn-ghost" onClick={handleReset}>
              <RotateCcw size={16} />
              Reset
            </button>
          )}
        </div>

        <div className="config-group">
          {result && (
            <button
              type="button"
              className="btn btn-success"
              onClick={() => downloadDailyPsfFinal(result)}
            >
              <Download size={16} />
              Download _Final.xlsx
            </button>
          )}
          <button
            type="button"
            className="btn btn-primary"
            disabled={!tableFile || !leadFile}
            onClick={() => executeRun()}
          >
            <Play size={16} />
            Run DailyPsfNps
          </button>
        </div>
      </div>

      {error && (
        <div className="alert alert-error">
          <AlertCircle size={18} style={{ flexShrink: 0, marginTop: 2 }} />
          <div>
            <strong>Error:</strong> {error}
          </div>
        </div>
      )}

      {!result && !error && (
        <div className="card">
          <div className="empty-state">
            <FileSpreadsheet size={40} style={{ opacity: 0.35, marginBottom: 10 }} />
            <h3 style={{ margin: '0 0 6px', color: 'var(--text)' }}>
              PsfKaraBlasterFinalTable aur YesterdayUPdatedPsfLead upload karein
            </h3>
            <p style={{ margin: 0, fontSize: '0.88rem' }}>
              Run karne ke baad yahan <strong>Remark Count</strong> aur{' '}
              <strong>FALSE Cases</strong> dikhenge.
            </p>
          </div>
        </div>
      )}

      {result && (
        <>
          <div className="kpi-grid">
            <div className="kpi-card">
              <div className="kpi-label">Final Rows</div>
              <div className="kpi-value" style={{ color: 'var(--primary)' }}>
                {result.finalRowsCount.toLocaleString()}
              </div>
              <div className="kpi-sub">
                Original: {result.totalOriginalRows.toLocaleString()}
              </div>
            </div>

            <div className="kpi-card">
              <div className="kpi-label">Nudge Rows Moved</div>
              <div className="kpi-value" style={{ color: 'var(--indigo)' }}>
                {result.nudgeRowsCount.toLocaleString()}
              </div>
              <div className="kpi-sub">Separate &quot;Nudge Rows&quot; sheet</div>
            </div>

            <div className="kpi-card">
              <div className="kpi-label">Total FALSE Cases</div>
              <div
                className="kpi-value"
                style={{
                  color: result.anyFalseRowsCount > 0 ? 'var(--danger)' : 'var(--success)',
                }}
              >
                {result.anyFalseRowsCount.toLocaleString()}
              </div>
              <div className="kpi-sub">Rows with any FALSE match</div>
            </div>

            <div className="kpi-card">
              <div className="kpi-label">PSF / NPS FALSE</div>
              <div
                className="kpi-value"
                style={{
                  color:
                    result.psfFalseCount + result.npsFalseCount > 0
                      ? 'var(--warning)'
                      : 'var(--success)',
                }}
              >
                {result.psfFalseCount.toLocaleString()} / {result.npsFalseCount.toLocaleString()}
              </div>
              <div className="kpi-sub">
                Both Match FALSE: {result.bothMatchFalseCount.toLocaleString()}
              </div>
            </div>

            <div className="kpi-card">
              <div className="kpi-label">Not Found (#N/A)</div>
              <div
                className="kpi-value"
                style={{
                  color: result.notFoundLeadCount > 0 ? 'var(--danger)' : 'var(--success)',
                }}
              >
                {result.notFoundLeadCount.toLocaleString()}
              </div>
              <div className="kpi-sub">Missing in Yesterday Lead</div>
            </div>
          </div>

          {/* Category Summary: Complete / Partial / No Response */}
          <div className="card">
            <div className="card-header">
              <div>
                <h2>Response Category Total (Complete / Partial / No Response)</h2>
                <p>Grouped summary of all {result.finalRowsCount.toLocaleString()} final rows</p>
              </div>
            </div>
            <div className="table-wrap">
              <table>
                <thead>
                  <tr>
                    <th>Category</th>
                    <th className="num">Total Count</th>
                    <th className="num">Share %</th>
                    <th className="num">FALSE Cases</th>
                    <th className="num">Not Found (#N/A)</th>
                  </tr>
                </thead>
                <tbody>
                  {categoryTotals.map((cat) => {
                    const pct =
                      result.finalRowsCount > 0
                        ? ((cat.count / result.finalRowsCount) * 100).toFixed(1)
                        : '0.0';
                    const pillClass =
                      cat.category === 'Complete'
                        ? 'matched'
                        : cat.category === 'Partial'
                        ? 'mismatch'
                        : 'not_found';
                    return (
                      <tr key={cat.category}>
                        <td>
                          <span className={`pill ${pillClass}`}>{cat.category}</span>
                        </td>
                        <td className="num" style={{ fontWeight: 700 }}>
                          {cat.count.toLocaleString()}
                        </td>
                        <td className="num" style={{ color: 'var(--text-muted)' }}>
                          {pct}%
                        </td>
                        <td
                          className="num"
                          style={{
                            color: cat.falseCount > 0 ? 'var(--danger)' : 'var(--text-muted)',
                            fontWeight: cat.falseCount > 0 ? 700 : 400,
                          }}
                        >
                          {cat.falseCount.toLocaleString()}
                        </td>
                        <td
                          className="num"
                          style={{
                            color: cat.notFoundCount > 0 ? 'var(--warning)' : 'var(--text-muted)',
                          }}
                        >
                          {cat.notFoundCount.toLocaleString()}
                        </td>
                      </tr>
                    );
                  })}
                  <tr className="total-row">
                    <td>TOTAL</td>
                    <td className="num">{result.finalRowsCount.toLocaleString()}</td>
                    <td className="num">100.0%</td>
                    <td className="num">{result.anyFalseRowsCount.toLocaleString()}</td>
                    <td className="num">{result.notFoundLeadCount.toLocaleString()}</td>
                  </tr>
                </tbody>
              </table>
            </div>
          </div>

          {/* Remark Count Table */}
          <div className="card">
            <div className="card-header">
              <div>
                <h2>Remark Count Summary</h2>
                <p>Col M (Remark) wise count across {result.finalRowsCount.toLocaleString()} final rows</p>
              </div>
            </div>
            <div className="table-wrap">
              <table>
                <thead>
                  <tr>
                    <th>Remark (Col M)</th>
                    <th className="num">Total Count</th>
                    <th className="num">Share %</th>
                    <th className="num">FALSE Cases</th>
                    <th className="num">Not Found (#N/A)</th>
                  </tr>
                </thead>
                <tbody>
                  {result.remarkCounts.map((item) => {
                    const pct =
                      result.finalRowsCount > 0
                        ? ((item.count / result.finalRowsCount) * 100).toFixed(1)
                        : '0.0';
                    return (
                      <tr key={item.remark}>
                        <td style={{ fontWeight: 600 }}>{item.remark}</td>
                        <td className="num" style={{ fontWeight: 700 }}>
                          {item.count.toLocaleString()}
                        </td>
                        <td className="num" style={{ color: 'var(--text-muted)' }}>
                          {pct}%
                        </td>
                        <td
                          className="num"
                          style={{
                            color: item.falseCount > 0 ? 'var(--danger)' : 'var(--text-muted)',
                            fontWeight: item.falseCount > 0 ? 700 : 400,
                          }}
                        >
                          {item.falseCount.toLocaleString()}
                        </td>
                        <td
                          className="num"
                          style={{
                            color: item.notFoundCount > 0 ? 'var(--warning)' : 'var(--text-muted)',
                          }}
                        >
                          {item.notFoundCount.toLocaleString()}
                        </td>
                      </tr>
                    );
                  })}
                  <tr className="total-row">
                    <td>TOTAL</td>
                    <td className="num">{result.finalRowsCount.toLocaleString()}</td>
                    <td className="num">100.0%</td>
                    <td className="num">{result.anyFalseRowsCount.toLocaleString()}</td>
                    <td className="num">{result.notFoundLeadCount.toLocaleString()}</td>
                  </tr>
                </tbody>
              </table>
            </div>
          </div>

          {/* FALSE Cases Only */}
          <div className="card">
            <div className="card-header">
              <div>
                <h2>FALSE Cases</h2>
                <p>
                  Showing {filteredRows.length.toLocaleString()} rows
                </p>
              </div>
              <div className="config-group">
                <div className="field">
                  <Search size={15} />
                  <input
                    type="text"
                    className="input"
                    placeholder="Search ID or Remark..."
                    value={searchQuery}
                    onChange={(e) => {
                      setSearchQuery(e.target.value);
                      setPage(1);
                    }}
                  />
                </div>
                <div className="tabs">
                  {(
                    [
                      { id: 'any_false', label: `All FALSE (${result.anyFalseRowsCount})` },
                      { id: 'psf_false', label: `PSF FALSE (${result.psfFalseCount})` },
                      { id: 'nps_false', label: `NPS FALSE (${result.npsFalseCount})` },
                      { id: 'both_false', label: `Both FALSE (${result.bothMatchFalseCount})` },
                      { id: 'not_found', label: `#N/A (${result.notFoundLeadCount})` },
                    ] as const
                  ).map((tab) => (
                    <button
                      key={tab.id}
                      type="button"
                      className={`tab-btn ${falseFilter === tab.id ? 'active' : ''}`}
                      onClick={() => {
                        setFalseFilter(tab.id);
                        setPage(1);
                      }}
                    >
                      {tab.label}
                    </button>
                  ))}
                </div>
              </div>
            </div>

            <div className="table-wrap">
              <table>
                <thead>
                  <tr>
                    <th>Row</th>
                    <th>ID (Col B)</th>
                    <th>Remark (Col M)</th>
                    <th>PSF Final (N)</th>
                    <th>PSF Lead (P)</th>
                    <th>PSF Match (R)</th>
                    <th>NPS Final (O)</th>
                    <th>NPS Lead (Q)</th>
                    <th>NPS Match (S)</th>
                    <th>Both Match (T)</th>
                  </tr>
                </thead>
                <tbody>
                  {pagedRows.length === 0 ? (
                    <tr>
                      <td colSpan={10} style={{ textAlign: 'center', padding: 32, color: 'var(--text-muted)' }}>
                        Koi FALSE case nahi mila.
                      </td>
                    </tr>
                  ) : (
                    pagedRows.map((row) => (
                      <tr key={row.rowNumber}>
                        <td className="mono">{row.rowNumber}</td>
                        <td className="mono" style={{ fontWeight: 600 }}>
                          {row.key}
                        </td>
                        <td>{row.remark}</td>
                        <td className="mono">{row.psfFinal}</td>
                        <td className="mono">{row.psfLead}</td>
                        <td>
                          {row.psfMatch === null ? (
                            <span className="pill not_found">#N/A</span>
                          ) : row.psfMatch ? (
                            <span className="pill matched">TRUE</span>
                          ) : (
                            <span className="pill mismatch">FALSE</span>
                          )}
                        </td>
                        <td className="mono">{row.npsFinal}</td>
                        <td className="mono">{row.npsLead}</td>
                        <td>
                          {row.npsMatch === null ? (
                            <span className="pill not_found">#N/A</span>
                          ) : row.npsMatch ? (
                            <span className="pill matched">TRUE</span>
                          ) : (
                            <span className="pill mismatch">FALSE</span>
                          )}
                        </td>
                        <td>
                          {row.bothMatch === null ? (
                            <span className="pill not_found">#N/A</span>
                          ) : row.bothMatch ? (
                            <span className="pill matched">TRUE</span>
                          ) : (
                            <span className="pill mismatch">FALSE</span>
                          )}
                        </td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>

            {filteredRows.length > PAGE_SIZE && (
              <div className="pagination">
                <span>
                  Page {page} of {totalPages} ({filteredRows.length.toLocaleString()} rows)
                </span>
                <div style={{ display: 'flex', gap: 8 }}>
                  <button
                    type="button"
                    className="btn btn-secondary"
                    disabled={page <= 1}
                    onClick={() => setPage((p) => Math.max(1, p - 1))}
                  >
                    Previous
                  </button>
                  <button
                    type="button"
                    className="btn btn-secondary"
                    disabled={page >= totalPages}
                    onClick={() => setPage((p) => Math.min(totalPages, p + 1))}
                  >
                    Next
                  </button>
                </div>
              </div>
            )}
          </div>
        </>
      )}
    </>
  );
}
