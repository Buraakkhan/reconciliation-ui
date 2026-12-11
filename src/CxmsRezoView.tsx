import { useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  CheckCircle2,
  Download,
  FileSpreadsheet,
  Loader2,
  Play,
  RotateCcw,
  Search,
  Upload,
} from 'lucide-react';
import {
  CxmsRezoFileMeta,
  CxmsRezoResult,
  cxmsWorkerClear,
  cxmsWorkerExportWorkbook,
  cxmsWorkerParseFile,
  cxmsWorkerRunReco,
} from './cxmsRezoClient';

type IssueFilter = string;

const PAGE_SIZE = 50;

export default function CxmsRezoView() {
  const cxmsInputRef = useRef<HTMLInputElement | null>(null);
  const rezoInputRef = useRef<HTMLInputElement | null>(null);

  const [cxmsMeta, setCxmsMeta] = useState<CxmsRezoFileMeta | null>(null);
  const [rezoMeta, setRezoMeta] = useState<CxmsRezoFileMeta | null>(null);
  const [result, setResult] = useState<CxmsRezoResult | null>(null);
  const [dragTarget, setDragTarget] = useState<'cxms' | 'rezo' | null>(null);
  const [loadingText, setLoadingText] = useState<string | null>(null);
  const [error, setError] = useState<string | null>(null);

  const [issueFilter, setIssueFilter] = useState<IssueFilter>('all');
  const [searchQuery, setSearchQuery] = useState('');
  const [page, setPage] = useState(1);

  const handleFile = async (kind: 'cxms' | 'rezo', file: File) => {
    setError(null);
    setResult(null);
    setLoadingText(`Reading ${file.name}...`);
    try {
      const buffer = await file.arrayBuffer();
      const id = `${kind}_${Date.now()}`;
      const meta = await cxmsWorkerParseFile(id, file.name, buffer);
      if (kind === 'cxms') setCxmsMeta(meta);
      else setRezoMeta(meta);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'File parse karne mein error aaya.');
    } finally {
      setLoadingText(null);
    }
  };

  const handleRun = async () => {
    if (!cxmsMeta || !rezoMeta) return;
    setError(null);
    setLoadingText('CXMS vs Rezo reconcile ho raha hai...');
    try {
      const res = await cxmsWorkerRunReco(
        {
          cxmsId: cxmsMeta.id,
          rezoId: rezoMeta.id,
          cxmsFileName: cxmsMeta.fileName,
          rezoFileName: rezoMeta.fileName,
        },
        (msg) => setLoadingText(msg)
      );
      setResult(res);
      setIssueFilter('all');
      setSearchQuery('');
      setPage(1);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Reconciliation failed.');
      setResult(null);
    } finally {
      setLoadingText(null);
    }
  };

  const handleExport = async () => {
    if (!cxmsMeta || !rezoMeta) return;
    setError(null);
    setLoadingText('Generating Main reco & Duplicate case Excel...');
    try {
      const bytes = await cxmsWorkerExportWorkbook(
        { cxmsId: cxmsMeta.id, rezoId: rezoMeta.id },
        (msg) => setLoadingText(msg)
      );
      const blob = new Blob([bytes], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      const now = new Date();
      const dd = String(now.getDate()).padStart(2, '0');
      const mm = String(now.getMonth() + 1).padStart(2, '0');
      const yyyy = now.getFullYear();
      a.href = url;
      a.download = `CXMS_vs_Rezo_Reco_${dd}-${mm}-${yyyy}.xlsx`;
      a.click();
      setTimeout(() => URL.revokeObjectURL(url), 5000);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Export failed.');
    } finally {
      setLoadingText(null);
    }
  };

  const handleReset = () => {
    setCxmsMeta(null);
    setRezoMeta(null);
    setResult(null);
    setError(null);
    setIssueFilter('all');
    setSearchQuery('');
    setPage(1);
    void cxmsWorkerClear();
  };

  const filteredIssues = useMemo(() => {
    if (!result) return [];
    const q = searchQuery.trim().toLowerCase();
    return result.issueRows.filter((row) => {
      if (issueFilter !== 'all' && row.allDiff !== issueFilter) return false;
      if (!q) return true;
      return (
        row.uniqueKey.toLowerCase().includes(q) ||
        row.vin.toLowerCase().includes(q) ||
        row.psfLeadId.toLowerCase().includes(q) ||
        row.customerName.toLowerCase().includes(q) ||
        row.status.toLowerCase().includes(q) ||
        row.duplicateStatus.toLowerCase().includes(q) ||
        row.allDiff.toLowerCase().includes(q)
      );
    });
  }, [result, issueFilter, searchQuery]);

  const totalPages = Math.max(1, Math.ceil(filteredIssues.length / PAGE_SIZE));
  const safePage = Math.min(page, totalPages);
  const pagedIssues = useMemo(() => {
    const start = (safePage - 1) * PAGE_SIZE;
    return filteredIssues.slice(start, start + PAGE_SIZE);
  }, [filteredIssues, safePage]);

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: '20px' }}>
      <div className="upload-grid">
        <div
          className={`dropzone ${dragTarget === 'cxms' ? 'drag-over' : ''} ${cxmsMeta ? 'uploaded' : ''}`}
          onClick={() => cxmsInputRef.current?.click()}
          onDragOver={(e) => {
            e.preventDefault();
            setDragTarget('cxms');
          }}
          onDragLeave={() => setDragTarget(null)}
          onDrop={(e) => {
            e.preventDefault();
            setDragTarget(null);
            const dropped = e.dataTransfer.files?.[0];
            if (dropped) void handleFile('cxms', dropped);
          }}
        >
          <input
            ref={cxmsInputRef}
            type="file"
            accept=".xlsx,.xlsm,.xls,.csv"
            style={{ display: 'none' }}
            onChange={(e) => {
              const selected = e.target.files?.[0];
              e.target.value = '';
              if (selected) void handleFile('cxms', selected);
            }}
          />
          <div className="dropzone-icon">
            {cxmsMeta ? <FileSpreadsheet size={24} /> : <Upload size={24} />}
          </div>
          <div className="dropzone-title">
            {cxmsMeta ? cxmsMeta.fileName : 'CXMS File Upload Karein'}
          </div>
          <div className="dropzone-sub">
            {cxmsMeta
              ? `${cxmsMeta.rowCount.toLocaleString()} rows • ${cxmsMeta.colCount} columns`
              : 'CXMS before reco*.xlsx / CSV file select karein'}
          </div>
          {cxmsMeta && (
            <div className="dropzone-badge">
              <CheckCircle2 size={14} /> CXMS Ready
            </div>
          )}
        </div>

        <div
          className={`dropzone ${dragTarget === 'rezo' ? 'drag-over' : ''} ${rezoMeta ? 'uploaded' : ''}`}
          onClick={() => rezoInputRef.current?.click()}
          onDragOver={(e) => {
            e.preventDefault();
            setDragTarget('rezo');
          }}
          onDragLeave={() => setDragTarget(null)}
          onDrop={(e) => {
            e.preventDefault();
            setDragTarget(null);
            const dropped = e.dataTransfer.files?.[0];
            if (dropped) void handleFile('rezo', dropped);
          }}
        >
          <input
            ref={rezoInputRef}
            type="file"
            accept=".xlsx,.xlsm,.xls,.csv"
            style={{ display: 'none' }}
            onChange={(e) => {
              const selected = e.target.files?.[0];
              e.target.value = '';
              if (selected) void handleFile('rezo', selected);
            }}
          />
          <div className="dropzone-icon">
            {rezoMeta ? <FileSpreadsheet size={24} /> : <Upload size={24} />}
          </div>
          <div className="dropzone-title">
            {rezoMeta ? rezoMeta.fileName : 'Rezo File Upload Karein'}
          </div>
          <div className="dropzone-sub">
            {rezoMeta
              ? `${rezoMeta.rowCount.toLocaleString()} rows • ${rezoMeta.colCount} columns`
              : 'Rezo before reco*.xlsx / CSV file select karein'}
          </div>
          {rezoMeta && (
            <div className="dropzone-badge">
              <CheckCircle2 size={14} /> Rezo Ready
            </div>
          )}
        </div>
      </div>

      <div className="config-bar" style={{ justifyContent: 'flex-end' }}>
        <div className="config-group">
          {(cxmsMeta || rezoMeta) && (
            <button type="button" className="btn btn-ghost" onClick={handleReset} disabled={Boolean(loadingText)}>
              <RotateCcw size={15} /> Reset
            </button>
          )}
          {result && (
            <button
              type="button"
              className="btn btn-success"
              disabled={Boolean(loadingText)}
              onClick={() => void handleExport()}
            >
              <Download size={15} /> Download CXMS vs Rezo (.xlsx)
            </button>
          )}
          <button
            type="button"
            className="btn btn-primary"
            disabled={!cxmsMeta || !rezoMeta || Boolean(loadingText)}
            onClick={() => void handleRun()}
          >
            {loadingText ? <Loader2 size={15} className="spin" /> : <Play size={15} />}
            Run CXMS vs Rezo
          </button>
        </div>
      </div>

      {loadingText && (
        <div className="loader-banner">
          <Loader2 size={18} className="spin" />
          <span>{loadingText}</span>
        </div>
      )}

      {error && (
        <div className="alert-error">
          <AlertTriangle size={18} />
          <span>{error}</span>
        </div>
      )}

      {!result && !loadingText && !error && (
        <div className="card">
          <div className="empty-state">
            <h3>CXMS aur Rezo dono files upload karein</h3>
            <p>
              Upload karne ke baad <strong>Run CXMS vs Rezo</strong> par click karein — <strong>Main reco</strong> aur <strong>Duplicate case</strong> summary + Excel export mil jayega.
            </p>
          </div>
        </div>
      )}

      {result && (
        <>
          <div className="kpi-grid">
            <div className="kpi-card">
              <div className="kpi-label">CXMS / Rezo Total</div>
              <div className="kpi-value">{result.totalCxmsRows.toLocaleString()}</div>
              <div className="kpi-sub">Rezo rows: {result.totalRezoRows.toLocaleString()}</div>
            </div>
            <div className="kpi-card">
              <div className="kpi-label">In Rezo / Not In Rezo</div>
              <div className="kpi-value" style={{ color: '#15803d' }}>
                {result.inRezoCount.toLocaleString()}
              </div>
              <div className="kpi-sub">Not In Rezo: {result.notInRezoCount.toLocaleString()}</div>
            </div>
            <div className="kpi-card">
              <div className="kpi-label">Duplicate In CXMS</div>
              <div className="kpi-value" style={{ color: '#b45309' }}>
                {result.duplicateInCxmsCount.toLocaleString()}
              </div>
              <div className="kpi-sub">
                {result.duplicateUniqueKeysCount} keys ({result.duplicateTrueCount} True / {result.duplicateFalseCount} False)
              </div>
            </div>
            <div className="kpi-card">
              <div className="kpi-label">All Match / Mismatch</div>
              <div
                className="kpi-value"
                style={{ color: result.mismatchRowsCount > 0 ? '#b91c1c' : '#15803d' }}
              >
                {result.mismatchRowsCount.toLocaleString()}
              </div>
              <div className="kpi-sub">
                All TRUE: {result.allTrueCount.toLocaleString()} • Rezo (excl. Dup):{' '}
                {result.rezoAfterRemovingDup.toLocaleString()} ({result.totalRezoRows.toLocaleString()} -{' '}
                {result.rezoDuplicateMatches}) • CXMS (Filtered): {result.filteredTotalCount.toLocaleString()}
              </div>
            </div>
          </div>

          <div className="upload-grid">
            <div className="card" style={{ marginBottom: 0 }}>
              <div className="card-header">
                <div>
                  <h2>Status &amp; Duplicate Pivot Summary</h2>
                  <p>Main reco Status aur Duplicate Status count</p>
                </div>
              </div>
              <div className="table-wrap">
                <table>
                  <thead>
                    <tr>
                      <th>Status / Duplicate Status</th>
                      <th className="num">Count</th>
                    </tr>
                  </thead>
                  <tbody>
                    <tr>
                      <td style={{ fontWeight: 600 }}>In Rezo</td>
                      <td className="num">{result.inRezoCount.toLocaleString()}</td>
                    </tr>
                    <tr>
                      <td style={{ fontWeight: 600 }}>Duplicate In CXMS</td>
                      <td className="num">{result.duplicateInCxmsCount.toLocaleString()}</td>
                    </tr>
                    <tr>
                      <td style={{ paddingLeft: 28, color: '#15803d' }}>↳ Duplicate True Cases</td>
                      <td className="num">{result.duplicateTrueCount.toLocaleString()}</td>
                    </tr>
                    <tr>
                      <td style={{ paddingLeft: 28, color: '#b91c1c' }}>↳ Duplicate False Cases</td>
                      <td className="num">{result.duplicateFalseCount.toLocaleString()}</td>
                    </tr>
                    <tr>
                      <td style={{ fontWeight: 600, color: '#b91c1c' }}>Not In Rezo</td>
                      <td className="num">{result.notInRezoCount.toLocaleString()}</td>
                    </tr>
                  </tbody>
                </table>
              </div>
            </div>

            <div className="card" style={{ marginBottom: 0 }}>
              <div className="card-header">
                <div>
                  <h2>Column Difference (FALSE) Summary</h2>
                  <p>CXMS vs Rezo comparison across AF, AG, AH, AI</p>
                </div>
              </div>
              <div className="table-wrap">
                <table>
                  <thead>
                    <tr>
                      <th>Comparison Column</th>
                      <th className="num">FALSE Count</th>
                    </tr>
                  </thead>
                  <tbody>
                    <tr>
                      <td>psf_rating (AF)</td>
                      <td className="num" style={{ fontWeight: 600 }}>{result.psfFalseCount.toLocaleString()}</td>
                    </tr>
                    <tr>
                      <td>NPS (AG)</td>
                      <td className="num" style={{ fontWeight: 600 }}>{result.npsFalseCount.toLocaleString()}</td>
                    </tr>
                    <tr>
                      <td>psf_rating_source (AH)</td>
                      <td className="num" style={{ fontWeight: 600 }}>{result.psfSrcFalseCount.toLocaleString()}</td>
                    </tr>
                    <tr>
                      <td>nps_rating_source (AI)</td>
                      <td className="num" style={{ fontWeight: 600 }}>{result.npsSrcFalseCount.toLocaleString()}</td>
                    </tr>
                    <tr>
                      <td style={{ fontWeight: 600 }}>Duplicate Unique Keys (Sheet 2)</td>
                      <td className="num" style={{ fontWeight: 700 }}>{result.duplicateUniqueKeysCount.toLocaleString()}</td>
                    </tr>
                  </tbody>
                </table>
              </div>
            </div>
          </div>

          <div className="card">
            <div className="card-header">
              <div>
                <h2>All Difference Summary (Filtered)</h2>
                <p>Status ≠ Not In Rezo aur Duplicate Status ≠ Duplicate False Cases hatane ke baad TRUE/FALSE counts</p>
              </div>
            </div>
            <div className="table-wrap">
              <table>
                <thead>
                  <tr>
                    <th>All Difference</th>
                    <th className="num">Count</th>
                  </tr>
                </thead>
                <tbody>
                  {result.allDiffSummary.map((item) => (
                    <tr key={item.allDiff}>
                      <td className="mono" style={{ fontWeight: 600 }}>
                        <span
                          className={`pill ${
                            item.allDiff === 'TRUETRUETRUETRUE' ? 'pass' : 'fail'
                          }`}
                        >
                          {item.allDiff}
                        </span>
                      </td>
                      <td className="num" style={{ fontWeight: 600 }}>
                        {item.count.toLocaleString()}
                      </td>
                    </tr>
                  ))}
                  <tr style={{ background: '#f8fafc', fontWeight: 700 }}>
                    <td>Grand Total (Filtered)</td>
                    <td className="num">{result.filteredTotalCount.toLocaleString()}</td>
                  </tr>
                </tbody>
              </table>
            </div>
          </div>

          <div className="card">
            <div className="card-header">
              <div>
                <h2>Filtered All Difference Details ({filteredIssues.length.toLocaleString()})</h2>
                <p>Status ≠ Not In Rezo &amp; Duplicate Status ≠ Duplicate False Cases ke FALSE mismatch rows</p>
              </div>
              <div className="config-group">
                <div style={{ position: 'relative' }}>
                  <Search
                    size={14}
                    style={{
                      position: 'absolute',
                      left: 10,
                      top: '50%',
                      transform: 'translateY(-50%)',
                      color: '#64748b',
                    }}
                  />
                  <input
                    type="text"
                    className="input"
                    placeholder="Search key, VIN, Lead ID..."
                    value={searchQuery}
                    onChange={(e) => {
                      setSearchQuery(e.target.value);
                      setPage(1);
                    }}
                    style={{ paddingLeft: 30, width: 220 }}
                  />
                </div>
              </div>
            </div>

            <div style={{ padding: '12px 20px', borderBottom: '1px solid #e2e8f0', display: 'flex', gap: 8, flexWrap: 'wrap' }}>
              {[
                { id: 'all', label: `All Mismatches (${result.issueRows.length})` },
                ...result.allDiffSummary
                  .filter((item) => item.allDiff !== 'TRUETRUETRUETRUE')
                  .map((item) => ({
                    id: item.allDiff,
                    label: `${item.allDiff} (${item.count})`,
                  })),
              ].map((chip) => (
                <button
                  key={chip.id}
                  type="button"
                  className={`chip ${issueFilter === chip.id ? 'active' : ''}`}
                  onClick={() => {
                    setIssueFilter(chip.id);
                    setPage(1);
                  }}
                >
                  {chip.label}
                </button>
              ))}
            </div>

            {filteredIssues.length === 0 ? (
              <div className="empty-state">
                <CheckCircle2 size={32} color="#16a34a" style={{ marginBottom: 8 }} />
                <h3>Koi Issue Row Nahi Mili</h3>
                <p>Selected filter mein koi mismatch ya duplicate row nahi hai.</p>
              </div>
            ) : (
              <>
                <div className="table-wrap">
                  <table>
                    <thead>
                      <tr>
                        <th>Row</th>
                        <th>Unique Key</th>
                        <th>Status</th>
                        <th>Duplicate Status</th>
                        <th>PSF (CXMS / Rezo)</th>
                        <th>NPS (CXMS / Rezo)</th>
                        <th>PSF Src (CXMS / Rezo)</th>
                        <th>NPS Src (CXMS / Rezo)</th>
                        <th>All Difference</th>
                      </tr>
                    </thead>
                    <tbody>
                      {pagedIssues.map((row) => (
                        <tr key={`${row.rowNumber}-${row.uniqueKey}`}>
                          <td className="num">{row.rowNumber}</td>
                          <td className="mono">{row.uniqueKey}</td>
                          <td>
                            <span className={`pill ${row.status === 'In Rezo' ? 'pass' : 'fail'}`}>
                              {row.status}
                            </span>
                          </td>
                          <td>{row.duplicateStatus}</td>
                          <td className="mono">
                            {row.cxmsPsf} / {row.rezoPsf}
                          </td>
                          <td className="mono">
                            {row.cxmsNps} / {row.rezoNps}
                          </td>
                          <td className="mono">
                            {row.cxmsPsfSrc} / {row.rezoPsfSrc}
                          </td>
                          <td className="mono">
                            {row.cxmsNpsSrc} / {row.rezoNpsSrc}
                          </td>
                          <td className="mono">{row.allDiff}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>

                {totalPages > 1 && (
                  <div className="pagination">
                    <span>
                      Page {safePage} of {totalPages} ({filteredIssues.length.toLocaleString()} rows)
                    </span>
                    <div style={{ display: 'flex', gap: 8 }}>
                      <button
                        type="button"
                        className="btn btn-secondary"
                        disabled={safePage <= 1}
                        onClick={() => setPage((p) => Math.max(1, p - 1))}
                      >
                        Prev
                      </button>
                      <button
                        type="button"
                        className="btn btn-secondary"
                        disabled={safePage >= totalPages}
                        onClick={() => setPage((p) => Math.min(totalPages, p + 1))}
                      >
                        Next
                      </button>
                    </div>
                  </div>
                )}
              </>
            )}
          </div>
        </>
      )}
    </div>
  );
}
