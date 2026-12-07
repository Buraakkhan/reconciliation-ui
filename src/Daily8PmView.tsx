import React, { useMemo, useRef, useState } from 'react';
import {
  AlertCircle,
  Download,
  FileSpreadsheet,
  Loader2,
  Play,
  RotateCcw,
  Search,
  Upload,
} from 'lucide-react';
import {
  Daily8PmResult,
  Parsed8PmFile,
  download8PmReconciledLead,
  parse8PmFile,
  runDaily8PmReco,
} from './daily8PmReco';

type MismatchFilter = 'all' | 'u_false' | 'v_false' | 'w_false';
const PAGE_SIZE = 50;

export default function Daily8PmView() {
  const [leadFile, setLeadFile] = useState<Parsed8PmFile | null>(null);
  const [salesFile, setSalesFile] = useState<Parsed8PmFile | null>(null);
  const [result, setResult] = useState<Daily8PmResult | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [isProcessing, setIsProcessing] = useState(false);
  const [dragTarget, setDragTarget] = useState<'lead' | 'sales' | null>(null);

  const [filter, setFilter] = useState<MismatchFilter>('all');
  const [searchQuery, setSearchQuery] = useState('');
  const [page, setPage] = useState(1);

  const leadRef = useRef<HTMLInputElement>(null);
  const salesRef = useRef<HTMLInputElement>(null);

  async function handleFileSelect(kind: 'lead' | 'sales', file: File) {
    setError(null);
    setResult(null);
    try {
      const buffer = await file.arrayBuffer();
      const parsed = parse8PmFile(file.name, buffer);
      if (kind === 'lead') setLeadFile(parsed);
      else setSalesFile(parsed);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'File read karne mein error aaya.');
    }
  }

  function handleRun() {
    if (!leadFile || !salesFile) return;
    setError(null);
    setIsProcessing(true);
    setTimeout(() => {
      try {
        const res = runDaily8PmReco(leadFile, salesFile);
        setResult(res);
        setFilter('all');
        setPage(1);
      } catch (err) {
        setResult(null);
        setError(err instanceof Error ? err.message : 'Daily 8 PM Reco failed.');
      } finally {
        setIsProcessing(false);
      }
    }, 30);
  }

  function handleReset() {
    setLeadFile(null);
    setSalesFile(null);
    setResult(null);
    setError(null);
    setSearchQuery('');
    setPage(1);
    if (leadRef.current) leadRef.current.value = '';
    if (salesRef.current) salesRef.current.value = '';
  }

  const filteredRows = useMemo(() => {
    if (!result) return [];
    const q = searchQuery.trim().toLowerCase();
    return result.mismatchRows.filter((r) => {
      if (filter === 'u_false' && r.matchU) return false;
      if (filter === 'v_false' && r.matchV) return false;
      if (filter === 'w_false' && r.matchW) return false;
      if (q) {
        const hay = `${r.key} ${r.leadP} ${r.salesR} ${r.leadQ} ${r.salesS} ${r.leadO} ${r.salesT}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }, [result, filter, searchQuery]);

  const totalPages = Math.max(1, Math.ceil(filteredRows.length / PAGE_SIZE));
  const pagedRows = useMemo(() => {
    const start = (page - 1) * PAGE_SIZE;
    return filteredRows.slice(start, start + PAGE_SIZE);
  }, [filteredRows, page]);

  const renderSlot = (
    kind: 'lead' | 'sales',
    badge: string,
    title: string,
    subtitle: string,
    info: Parsed8PmFile | null,
    inputRef: React.RefObject<HTMLInputElement | null>
  ) => (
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
            <span className={`file-badge ${kind === 'lead' ? 'sqs' : 'rezo'}`}>{badge}</span>
            <h3>{info ? info.fileName : title}</h3>
          </div>
          <p className="dropzone-sub">{subtitle}</p>
        </div>
        <div style={{ color: info ? 'var(--primary)' : 'var(--text-muted)' }}>
          {info ? <FileSpreadsheet size={24} /> : <Upload size={22} />}
        </div>
      </div>

      {info && (
        <div className="file-meta">
          <span className="chip ok">Loaded</span>
          <span className="chip">Rows: {info.rowCount.toLocaleString()}</span>
          {info.a1Value.toLowerCase() === 'u' && (
            <span className="chip warn">A1 = u (Already processed)</span>
          )}
        </div>
      )}
    </div>
  );

  return (
    <>
      <div className="upload-grid">
        {renderSlot(
          'lead',
          'LEAD',
          'YesterdayUPdatedPsfLead*.csv',
          'Lead CSV / Excel file upload karein (Key: B & D)',
          leadFile,
          leadRef
        )}
        {renderSlot(
          'sales',
          'SALES',
          'report-Sales_Data*.csv',
          'Autovyn Sales report CSV / Excel upload karein (Key: Q & H)',
          salesFile,
          salesRef
        )}
      </div>

      <div className="config-bar">
        <div className="config-group">
          {(leadFile || salesFile) && (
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
              onClick={() => download8PmReconciledLead(result)}
            >
              <Download size={16} />
              Download Reconciled Lead (.xlsx)
            </button>
          )}
          <button
            type="button"
            className="btn btn-primary"
            disabled={!leadFile || !salesFile || isProcessing}
            onClick={handleRun}
          >
            {isProcessing ? <Loader2 size={16} className="spin" /> : <Play size={16} />}
            {isProcessing ? 'Running...' : 'Run Daily 8 PM Reco'}
          </button>
        </div>
      </div>

      {isProcessing && (
        <div className="loader-banner">
          <Loader2 size={20} className="spin" />
          <span>Running 8 PM Reco (Lead vs Autovyn Sales)...</span>
        </div>
      )}

      {error && (
        <div className="alert alert-error">
          <AlertCircle size={18} style={{ flexShrink: 0, marginTop: 2 }} />
          <div>
            <strong>Error:</strong> {error}
          </div>
        </div>
      )}

      {!result && !error && !isProcessing && (
        <div className="card">
          <div className="empty-state">
            <FileSpreadsheet size={40} style={{ opacity: 0.35, marginBottom: 10 }} />
            <h3 style={{ margin: '0 0 6px', color: 'var(--text)' }}>
              Lead aur Sales dono files upload karein
            </h3>
            <p style={{ margin: 0, fontSize: '0.88rem' }}>
              Upload karne ke baad <strong>Run Daily 8 PM Reco</strong> par click karein.
            </p>
          </div>
        </div>
      )}

      {result && (
        <>
          <div className="kpi-grid">
            <div className="kpi-card">
              <div className="kpi-label">Lead Rows</div>
              <div className="kpi-value" style={{ color: 'var(--primary)' }}>
                {result.leadRowsCount.toLocaleString()}
              </div>
              <div className="kpi-sub">
                Found in Sales: {result.foundInSalesCount.toLocaleString()}
              </div>
            </div>

            <div className="kpi-card">
              <div className="kpi-label">Sales Rows</div>
              <div className="kpi-value" style={{ color: 'var(--indigo)' }}>
                {result.salesRowsCount.toLocaleString()}
              </div>
              <div className="kpi-sub">
                Not in Sales: {result.notFoundInSalesCount.toLocaleString()}
              </div>
            </div>

            <div className="kpi-card">
              <div className="kpi-label">FALSE Cells (U:W)</div>
              <div
                className="kpi-value"
                style={{
                  color: result.totalFalseCells > 0 ? 'var(--danger)' : 'var(--success)',
                }}
              >
                {result.totalFalseCells.toLocaleString()}
              </div>
              <div className="kpi-sub">
                Mismatch Rows: {result.mismatchRowsCount.toLocaleString()}
              </div>
            </div>

            <div className="kpi-card">
              <div className="kpi-label">U / V FALSE</div>
              <div className="kpi-value" style={{ color: 'var(--warning)' }}>
                {result.uFalseCount.toLocaleString()} / {result.vFalseCount.toLocaleString()}
              </div>
              <div className="kpi-sub">
                {result.pHeader} (U) &amp; {result.qHeader} (V)
              </div>
            </div>

            <div className="kpi-card">
              <div className="kpi-label">W FALSE</div>
              <div className="kpi-value" style={{ color: 'var(--warning)' }}>
                {result.wFalseCount.toLocaleString()}
              </div>
              <div className="kpi-sub">{result.oHeader} (W)</div>
            </div>
          </div>

          <div className="card">
            <div className="card-header">
              <div>
                <h2>Mismatch (FALSE) Rows in U:W</h2>
                <p>Showing {filteredRows.length.toLocaleString()} rows with FALSE matches</p>
              </div>
              <div className="config-group">
                <div className="field">
                  <Search size={15} />
                  <input
                    type="text"
                    className="input"
                    placeholder="Search key or value..."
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
                      { id: 'all', label: `All (${result.mismatchRowsCount})` },
                      { id: 'u_false', label: `U FALSE (${result.uFalseCount})` },
                      { id: 'v_false', label: `V FALSE (${result.vFalseCount})` },
                      { id: 'w_false', label: `W FALSE (${result.wFalseCount})` },
                    ] as const
                  ).map((t) => (
                    <button
                      key={t.id}
                      type="button"
                      className={`tab-btn ${filter === t.id ? 'active' : ''}`}
                      onClick={() => {
                        setFilter(t.id);
                        setPage(1);
                      }}
                    >
                      {t.label}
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
                    <th>Key (Col A)</th>
                    <th>{result.pHeader} (P)</th>
                    <th>Sales AY (R)</th>
                    <th>U (R=P)</th>
                    <th>NPS (Q)</th>
                    <th>Sales BB (S)</th>
                    <th>V (S=Q)</th>
                    <th>{result.oHeader} (O)</th>
                    <th>Sales BG (T)</th>
                    <th>W (T=O)</th>
                  </tr>
                </thead>
                <tbody>
                  {pagedRows.length === 0 ? (
                    <tr>
                      <td colSpan={11} style={{ textAlign: 'center', padding: 28, color: 'var(--text-muted)' }}>
                        Koi FALSE row nahi mili.
                      </td>
                    </tr>
                  ) : (
                    pagedRows.map((r) => (
                      <tr key={r.rowNumber}>
                        <td className="mono">{r.rowNumber}</td>
                        <td className="mono" style={{ fontWeight: 600 }}>
                          {r.key}
                        </td>
                        <td className="mono">{r.leadP}</td>
                        <td className="mono">{r.salesR}</td>
                        <td>
                          <span className={`pill ${r.matchU ? 'matched' : 'mismatch'}`}>
                            {r.matchU ? 'TRUE' : 'FALSE'}
                          </span>
                        </td>
                        <td className="mono">{r.leadQ}</td>
                        <td className="mono">{r.salesS}</td>
                        <td>
                          <span className={`pill ${r.matchV ? 'matched' : 'mismatch'}`}>
                            {r.matchV ? 'TRUE' : 'FALSE'}
                          </span>
                        </td>
                        <td className="mono">{r.leadO}</td>
                        <td className="mono">{r.salesT}</td>
                        <td>
                          <span className={`pill ${r.matchW ? 'matched' : 'mismatch'}`}>
                            {r.matchW ? 'TRUE' : 'FALSE'}
                          </span>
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
