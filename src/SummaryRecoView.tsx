import { useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  AlertTriangle,
  CheckCircle2,
  Download,
  FileSpreadsheet,
  Loader2,
  Play,
  RotateCcw,
  Upload,
} from 'lucide-react';
import {
  SummaryFileMeta,
  SummaryRecoResult,
  summaryWorkerClear,
  summaryWorkerParseFile,
  summaryWorkerRun,
} from './summaryRecoClient';

export default function SummaryRecoView() {
  const inputRef = useRef<HTMLInputElement | null>(null);

  const [fileMeta, setFileMeta] = useState<SummaryFileMeta | null>(null);
  const [result, setResult] = useState<SummaryRecoResult | null>(null);
  const [isDragging, setIsDragging] = useState(false);
  const [loadingText, setLoadingText] = useState<string | null>(null);
  const [error, setError] = useState<string | null>(null);

  const handleFile = async (file: File) => {
    setError(null);
    setResult(null);
    setLoadingText(`Reading ${file.name}...`);
    try {
      const buffer = await file.arrayBuffer();
      const id = `summary_${Date.now()}`;
      const meta = await summaryWorkerParseFile(id, file.name, buffer);
      setFileMeta(meta);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'File read karne mein error aaya.');
      setFileMeta(null);
    } finally {
      setLoadingText(null);
    }
  };

  const handleRun = async () => {
    if (!fileMeta) return;
    setError(null);
    setLoadingText('Pivot Status summary calculate ho rahi hai...');
    try {
      const res = await summaryWorkerRun(fileMeta.id, fileMeta.fileName);
      setResult(res);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Summary calculate karne mein error aaya.');
      setResult(null);
    } finally {
      setLoadingText(null);
    }
  };

  const handleDownload = () => {
    if (!result) return;
    const wb = XLSX.utils.book_new();
    const rows = [
      ...result.pivotRows.map((r) => ({
        'Row Labels': r.label,
        'Count of Pivot Status': r.count,
      })),
      {
        'Row Labels': 'Grand Total',
        'Count of Pivot Status': result.grandTotal,
      },
    ];
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), 'Pivot Status');

    if (result.notMatchedDetails.length > 0) {
      const nmRows = result.notMatchedDetails.map((d) => ({
        Row: d.rowNumber,
        Unique: d.uniqueKey,
        Status: d.status,
        'Duplicate Status': d.duplicateStatus,
        'All Difference': d.allDifference,
        'Pivot Status': d.pivotStatus,
      }));
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(nmRows), 'Not Matched');
    }

    const now = new Date();
    const dd = String(now.getDate()).padStart(2, '0');
    const mm = String(now.getMonth() + 1).padStart(2, '0');
    const yyyy = now.getFullYear();
    XLSX.writeFile(wb, `Pivot_Status_Summary_${dd}-${mm}-${yyyy}.xlsx`);
  };

  const handleReset = () => {
    setFileMeta(null);
    setResult(null);
    setError(null);
    void summaryWorkerClear();
  };

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: '20px' }}>
      <div className="upload-grid" style={{ gridTemplateColumns: '1fr' }}>
        <div
          className={`dropzone ${isDragging ? 'drag-over' : ''} ${fileMeta ? 'uploaded' : ''}`}
          onClick={() => inputRef.current?.click()}
          onDragOver={(e) => {
            e.preventDefault();
            setIsDragging(true);
          }}
          onDragLeave={() => setIsDragging(false)}
          onDrop={(e) => {
            e.preventDefault();
            setIsDragging(false);
            const dropped = e.dataTransfer.files?.[0];
            if (dropped) void handleFile(dropped);
          }}
        >
          <input
            ref={inputRef}
            type="file"
            accept=".xlsx,.xlsm,.xls,.csv"
            style={{ display: 'none' }}
            onChange={(e) => {
              const selected = e.target.files?.[0];
              e.target.value = '';
              if (selected) void handleFile(selected);
            }}
          />
          <div className="dropzone-icon">
            {fileMeta ? <FileSpreadsheet size={24} /> : <Upload size={24} />}
          </div>
          <div className="dropzone-title">
            {fileMeta ? fileMeta.fileName : 'After Reco File Upload Karein (.xlsx / .csv)'}
          </div>
          <div className="dropzone-sub">
            {fileMeta
              ? `Sheet: ${fileMeta.sheetName} • ${fileMeta.rowCount.toLocaleString()} rows loaded`
              : 'after reco CXMS vs Rezo.xlsx ya CXMS_vs_Rezo_Reco*.xlsx upload karein'}
          </div>
          {fileMeta && (
            <div className="dropzone-badge">
              <CheckCircle2 size={14} /> Ready for Summary
            </div>
          )}
        </div>
      </div>

      <div className="config-bar" style={{ justifyContent: 'flex-end' }}>
        <div className="config-group">
          {fileMeta && (
            <button
              type="button"
              className="btn btn-ghost"
              onClick={handleReset}
              disabled={Boolean(loadingText)}
            >
              <RotateCcw size={15} /> Reset
            </button>
          )}
          {result && (
            <button type="button" className="btn btn-success" onClick={handleDownload}>
              <Download size={15} /> Download Summary (.xlsx)
            </button>
          )}
          <button
            type="button"
            className="btn btn-primary"
            disabled={!fileMeta || Boolean(loadingText)}
            onClick={() => void handleRun()}
          >
            {loadingText ? <Loader2 size={15} className="spin" /> : <Play size={15} />}
            Run Summary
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
            <h3>After Reco File Upload Karein</h3>
            <p>
              Upload karne ke baad <strong>Run Summary</strong> par click karein — <strong>Pivot Status</strong> summary table turant show ho jayegi.
            </p>
          </div>
        </div>
      )}

      {result && (
        <>
          <div className="card">
            <div className="card-header">
              <div>
                <h2>Pivot Status Summary</h2>
                <p>
                  File: {result.fileName} (Sheet: {result.sheetName})
                </p>
              </div>
            </div>
            <div className="table-wrap">
              <table>
                <thead>
                  <tr>
                    <th>Row Labels</th>
                    <th className="num">Count of Pivot Status</th>
                    <th className="num">% Share</th>
                  </tr>
                </thead>
                <tbody>
                  {result.pivotRows.map((row) => {
                    const pct =
                      result.grandTotal > 0
                        ? ((row.count / result.grandTotal) * 100).toFixed(2)
                        : '0.00';
                    const isMatched = row.label.toLowerCase() === 'matched';
                    return (
                      <tr key={row.label}>
                        <td style={{ fontWeight: 600 }}>
                          <span className={`pill ${isMatched ? 'pass' : 'fail'}`}>
                            {row.label}
                          </span>
                        </td>
                        <td className="num" style={{ fontWeight: 600 }}>
                          {row.count.toLocaleString()}
                        </td>
                        <td className="num" style={{ color: '#64748b' }}>
                          {pct}%
                        </td>
                      </tr>
                    );
                  })}
                  <tr style={{ background: '#f8fafc', fontWeight: 700 }}>
                    <td>Grand Total</td>
                    <td className="num">{result.grandTotal.toLocaleString()}</td>
                    <td className="num">100.00%</td>
                  </tr>
                </tbody>
              </table>
            </div>
          </div>

          {result.notMatchedDetails.length > 0 && (
            <div className="card">
              <div className="card-header">
                <div>
                  <h2>Not Matched Cases ({result.notMatchedDetails.length.toLocaleString()})</h2>
                  <p>Pivot Status = Not Matched wali rows ki details</p>
                </div>
              </div>
              <div className="table-wrap">
                <table>
                  <thead>
                    <tr>
                      <th>Row</th>
                      <th>Unique</th>
                      <th>Status</th>
                      <th>Duplicate Status</th>
                      <th>All Difference</th>
                      <th>Pivot Status</th>
                    </tr>
                  </thead>
                  <tbody>
                    {result.notMatchedDetails.slice(0, 100).map((d) => (
                      <tr key={`${d.rowNumber}-${d.uniqueKey}`}>
                        <td className="num">{d.rowNumber}</td>
                        <td className="mono">{d.uniqueKey}</td>
                        <td>{d.status}</td>
                        <td>{d.duplicateStatus}</td>
                        <td className="mono">{d.allDifference}</td>
                        <td>
                          <span className="pill fail">{d.pivotStatus}</span>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}
        </>
      )}
    </div>
  );
}
