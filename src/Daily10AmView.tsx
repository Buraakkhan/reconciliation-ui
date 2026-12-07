import React, { useMemo, useRef, useState } from 'react';
import {
  AlertCircle,
  Download,
  FileSpreadsheet,
  Loader2,
  Play,
  RotateCcw,
  Upload,
} from 'lucide-react';
import {
  Daily10AmResult,
  Parsed10AmFile,
  download10AmRecoWorkbook,
  parse10AmFile,
  runDaily10AmReco,
} from './daily10AmReco';

const PAGE_SIZE = 50;

export default function Daily10AmView() {
  const [todayFile, setTodayFile] = useState<Parsed10AmFile | null>(null);
  const [dupFile, setDupFile] = useState<Parsed10AmFile | null>(null);
  const [karaFile, setKaraFile] = useState<Parsed10AmFile | null>(null);

  const [result, setResult] = useState<Daily10AmResult | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [isProcessing, setIsProcessing] = useState(false);
  const [dragTarget, setDragTarget] = useState<'today' | 'dup' | 'kara' | null>(null);

  const [activeMatchTab, setActiveMatchTab] = useState<'today' | 'kara'>('today');
  const [page, setPage] = useState(1);

  const todayRef = useRef<HTMLInputElement>(null);
  const dupRef = useRef<HTMLInputElement>(null);
  const karaRef = useRef<HTMLInputElement>(null);

  async function handleFileSelect(kind: 'today' | 'dup' | 'kara', file: File) {
    setError(null);
    setResult(null);
    try {
      const buffer = await file.arrayBuffer();
      const parsed = parse10AmFile(file.name, buffer);
      if (kind === 'today') setTodayFile(parsed);
      else if (kind === 'dup') setDupFile(parsed);
      else setKaraFile(parsed);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'File read karne mein error aaya.');
    }
  }

  function handleRun() {
    if (!todayFile || !dupFile || !karaFile) return;
    setError(null);
    setIsProcessing(true);
    // Defer slightly so loader paints smoothly
    setTimeout(() => {
      try {
        const res = runDaily10AmReco(todayFile, dupFile, karaFile);
        setResult(res);
        setPage(1);
      } catch (err) {
        setResult(null);
        setError(err instanceof Error ? err.message : 'Daily 10 AM Reco failed.');
      } finally {
        setIsProcessing(false);
      }
    }, 30);
  }

  function handleReset() {
    setTodayFile(null);
    setDupFile(null);
    setKaraFile(null);
    setResult(null);
    setError(null);
    setPage(1);
    if (todayRef.current) todayRef.current.value = '';
    if (dupRef.current) dupRef.current.value = '';
    if (karaRef.current) karaRef.current.value = '';
  }

  const activeMatches = useMemo(() => {
    if (!result) return [];
    return activeMatchTab === 'today' ? result.todayMatches : result.karaMatches;
  }, [result, activeMatchTab]);

  const totalPages = Math.max(1, Math.ceil(activeMatches.length / PAGE_SIZE));
  const pagedMatches = useMemo(() => {
    const start = (page - 1) * PAGE_SIZE;
    return activeMatches.slice(start, start + PAGE_SIZE);
  }, [activeMatches, page]);

  const renderSlot = (
    kind: 'today' | 'dup' | 'kara',
    badge: string,
    title: string,
    subtitle: string,
    info: Parsed10AmFile | null,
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
            <span className={`file-badge ${kind === 'dup' ? 'rezo' : 'sqs'}`}>{badge}</span>
            <h3 style={{ fontSize: '0.94rem' }}>{info ? info.fileName : title}</h3>
          </div>
          <p className="dropzone-sub">{subtitle}</p>
        </div>
        <div style={{ color: info ? 'var(--primary)' : 'var(--text-muted)' }}>
          {info ? <FileSpreadsheet size={22} /> : <Upload size={20} />}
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
      <div
        style={{
          display: 'grid',
          gridTemplateColumns: 'repeat(auto-fit, minmax(280px, 1fr))',
          gap: 16,
          marginBottom: 18,
        }}
      >
        {renderSlot(
          'today',
          'FILE 1',
          'TodayPSFLeadTable_*.csv',
          'Today PSF Lead file (Key: B & G)',
          todayFile,
          todayRef
        )}
        {renderSlot(
          'dup',
          'FILE 2',
          'DuplicateVinMobileReport_*.csv',
          'Duplicate VIN Mobile Report (Key: B & C)',
          dupFile,
          dupRef
        )}
        {renderSlot(
          'kara',
          'FILE 3',
          'PsfKaraBlasterTable_*.csv',
          'PSF Kara Blaster Table (Key: B & E)',
          karaFile,
          karaRef
        )}
      </div>

      <div className="config-bar">
        <div className="config-group">
          {(todayFile || dupFile || karaFile) && (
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
              onClick={() => download10AmRecoWorkbook(result)}
            >
              <Download size={16} />
              Download Result (.xlsx — 3 Sheets)
            </button>
          )}
          <button
            type="button"
            className="btn btn-primary"
            disabled={!todayFile || !dupFile || !karaFile || isProcessing}
            onClick={handleRun}
          >
            {isProcessing ? <Loader2 size={16} className="spin" /> : <Play size={16} />}
            {isProcessing ? 'Running...' : 'Run Daily 10 AM Reco'}
          </button>
        </div>
      </div>

      {isProcessing && (
        <div className="loader-banner">
          <Loader2 size={20} className="spin" />
          <span>Running 10 AM Reco and building 3-sheet Excel workbook...</span>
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
              Teeno CSV / Excel files upload karein
            </h3>
            <p style={{ margin: 0, fontSize: '0.88rem' }}>
              Result mein ek hi Excel file download hogi jisme 3 alag-alag sheets hongi:{' '}
              <strong>Today Lead</strong>, <strong>Duplicate VIN</strong>, aur{' '}
              <strong>Kara Blaster</strong>.
            </p>
          </div>
        </div>
      )}

      {result && (
        <>
          <div className="kpi-grid">
            <div className="kpi-card">
              <div className="kpi-label">Today Lead Rows</div>
              <div className="kpi-value" style={{ color: 'var(--primary)' }}>
                {result.todayTotalRows.toLocaleString()}
              </div>
              <div className="kpi-sub">Sheet 1: Today Lead</div>
            </div>

            <div className="kpi-card">
              <div className="kpi-label">Today Duplicate Mile</div>
              <div
                className="kpi-value"
                style={{
                  color: result.todayDuplicateFound > 0 ? 'var(--warning)' : 'var(--success)',
                }}
              >
                {result.todayDuplicateFound.toLocaleString()}
              </div>
              <div className="kpi-sub">
                Clean (#N/A): {result.todayCleanRows.toLocaleString()}
              </div>
            </div>

            <div className="kpi-card">
              <div className="kpi-label">Duplicate VIN Rows</div>
              <div className="kpi-value" style={{ color: 'var(--indigo)' }}>
                {result.dupTotalRows.toLocaleString()}
              </div>
              <div className="kpi-sub">Sheet 2: Duplicate VIN</div>
            </div>

            <div className="kpi-card">
              <div className="kpi-label">Kara Blaster Rows</div>
              <div className="kpi-value" style={{ color: 'var(--primary)' }}>
                {result.karaTotalRows.toLocaleString()}
              </div>
              <div className="kpi-sub">Sheet 3: Kara Blaster</div>
            </div>

            <div className="kpi-card">
              <div className="kpi-label">Kara Duplicate Mile</div>
              <div
                className="kpi-value"
                style={{
                  color: result.karaDuplicateFound > 0 ? 'var(--warning)' : 'var(--success)',
                }}
              >
                {result.karaDuplicateFound.toLocaleString()}
              </div>
              <div className="kpi-sub">
                Clean (#N/A): {result.karaCleanRows.toLocaleString()}
              </div>
            </div>
          </div>

          <div className="card">
            <div className="card-header">
              <div>
                <h2>10 AM Reco Summary</h2>
                <p>Ek hi Excel (.xlsx) mein 3 alag sheets export karne ke liye ready</p>
              </div>
            </div>
            <div className="table-wrap">
              <table>
                <thead>
                  <tr>
                    <th>Output Sheet Name</th>
                    <th>Source File</th>
                    <th className="num">Total Rows</th>
                    <th className="num">Duplicate Found (Matched)</th>
                    <th className="num">Not Duplicate (#N/A)</th>
                  </tr>
                </thead>
                <tbody>
                  <tr>
                    <td>
                      <span className="pill arena">Today Lead</span>
                    </td>
                    <td>{result.todayFileName}</td>
                    <td className="num">{result.todayTotalRows.toLocaleString()}</td>
                    <td className="num" style={{ color: 'var(--warning)', fontWeight: 700 }}>
                      {result.todayDuplicateFound.toLocaleString()}
                    </td>
                    <td className="num" style={{ color: 'var(--success)' }}>
                      {result.todayCleanRows.toLocaleString()}
                    </td>
                  </tr>
                  <tr>
                    <td>
                      <span className="pill nexa">Duplicate VIN</span>
                    </td>
                    <td>{result.dupFileName}</td>
                    <td className="num">{result.dupTotalRows.toLocaleString()}</td>
                    <td className="num" style={{ color: 'var(--text-muted)' }}>
                      —
                    </td>
                    <td className="num" style={{ color: 'var(--text-muted)' }}>
                      —
                    </td>
                  </tr>
                  <tr>
                    <td>
                      <span className="pill tv">Kara Blaster</span>
                    </td>
                    <td>{result.karaFileName}</td>
                    <td className="num">{result.karaTotalRows.toLocaleString()}</td>
                    <td className="num" style={{ color: 'var(--warning)', fontWeight: 700 }}>
                      {result.karaDuplicateFound.toLocaleString()}
                    </td>
                    <td className="num" style={{ color: 'var(--success)' }}>
                      {result.karaCleanRows.toLocaleString()}
                    </td>
                  </tr>
                </tbody>
              </table>
            </div>
          </div>

          <div className="card">
            <div className="card-header">
              <div>
                <h2>Duplicate Found Keys</h2>
                <p>
                  {activeMatchTab === 'today' ? 'Today Lead' : 'Kara Blaster'} mein jo keys
                  Duplicate VIN report se match hui ({activeMatches.length.toLocaleString()})
                </p>
              </div>
              <div className="tabs">
                <button
                  type="button"
                  className={`tab-btn ${activeMatchTab === 'today' ? 'active' : ''}`}
                  onClick={() => {
                    setActiveMatchTab('today');
                    setPage(1);
                  }}
                >
                  Today Lead ({result.todayDuplicateFound})
                </button>
                <button
                  type="button"
                  className={`tab-btn ${activeMatchTab === 'kara' ? 'active' : ''}`}
                  onClick={() => {
                    setActiveMatchTab('kara');
                    setPage(1);
                  }}
                >
                  Kara Blaster ({result.karaDuplicateFound})
                </button>
              </div>
            </div>
            <div className="table-wrap">
              <table>
                <thead>
                  <tr>
                    <th>Row</th>
                    <th>Key (Col A: u)</th>
                    <th>Duplicate Match (Col B: s)</th>
                  </tr>
                </thead>
                <tbody>
                  {pagedMatches.length === 0 ? (
                    <tr>
                      <td colSpan={3} style={{ textAlign: 'center', padding: 28, color: 'var(--text-muted)' }}>
                        Koi duplicate key nahi mili.
                      </td>
                    </tr>
                  ) : (
                    pagedMatches.map((m) => (
                      <tr key={`${activeMatchTab}-${m.rowNumber}`}>
                        <td className="mono">{m.rowNumber}</td>
                        <td className="mono" style={{ fontWeight: 600 }}>
                          {m.key}
                        </td>
                        <td>
                          <span className="pill mismatch">Duplicate Found</span>
                        </td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
            {activeMatches.length > PAGE_SIZE && (
              <div className="pagination">
                <span>
                  Page {page} of {totalPages} ({activeMatches.length.toLocaleString()} rows)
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
