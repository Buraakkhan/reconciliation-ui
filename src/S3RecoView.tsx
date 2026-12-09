import { useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  Calendar,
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
  downloadS3RecoReport,
  getTodayIso,
  ParsedS3File,
  parseS3File,
  runS3Reco,
  S3RecoResult,
  subtractDaysIso,
} from './s3Reco';

type IssueFilter =
  | 'all'
  | 'Not sent to Rezo'
  | 'Pending with Rezo'
  | 'Open / In Progress'
  | 'Re-Open / In-progress Re-Open';

const PAGE_SIZE = 50;

export default function S3RecoView() {
  const inputRef = useRef<HTMLInputElement | null>(null);

  const [fileData, setFileData] = useState<ParsedS3File | null>(null);
  const [referenceDate, setReferenceDate] = useState<string>(() => getTodayIso());
  const [dateColumn, setDateColumn] = useState<string>('date_of_resolution');
  const [result, setResult] = useState<S3RecoResult | null>(null);
  const [isDragging, setIsDragging] = useState(false);
  const [loadingText, setLoadingText] = useState<string | null>(null);
  const [error, setError] = useState<string | null>(null);

  const [issueFilter, setIssueFilter] = useState<IssueFilter>('all');
  const [searchQuery, setSearchQuery] = useState('');
  const [page, setPage] = useState(1);

  const cutoffPreview = useMemo(() => subtractDaysIso(referenceDate, 7), [referenceDate]);

  const dateColumnOptions = useMemo(() => {
    if (!fileData) return ['date_of_resolution'];
    const preferred = ['date_of_resolution', 'created_on', 'concern_date', 'concerndate', 'created_date', 'date'];
    const matching = fileData.headers.filter(
      (h) =>
        preferred.includes(h.toLowerCase()) ||
        h.toLowerCase().includes('date') ||
        h.toLowerCase().includes('created')
    );
    return matching.length > 0 ? matching : fileData.headers;
  }, [fileData]);

  const handleFile = async (file: File) => {
    setError(null);
    setResult(null);
    setLoadingText(`Reading ${file.name}...`);
    try {
      const buffer = await file.arrayBuffer();
      await new Promise((r) => setTimeout(r, 20));
      const parsed = parseS3File(file.name, buffer);
      setFileData(parsed);

      const defaultCol =
        parsed.headers.find((h) => h.toLowerCase() === 'date_of_resolution') ??
        parsed.headers.find((h) => h.toLowerCase() === 'created_on') ??
        parsed.headers.find((h) => h.toLowerCase().includes('date')) ??
        parsed.headers[0] ??
        'date_of_resolution';
      setDateColumn(defaultCol);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'File parse karne mein error aaya.');
      setFileData(null);
    } finally {
      setLoadingText(null);
    }
  };

  const handleRun = async () => {
    if (!fileData) return;
    setError(null);
    setLoadingText('S3 Reco rules check ho rahe hain...');
    try {
      await new Promise((r) => setTimeout(r, 30));
      const recoResult = runS3Reco(fileData, referenceDate, dateColumn);
      setResult(recoResult);
      setIssueFilter('all');
      setSearchQuery('');
      setPage(1);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'S3 Reco run karne mein error aaya.');
      setResult(null);
    } finally {
      setLoadingText(null);
    }
  };

  const handleReset = () => {
    setFileData(null);
    setResult(null);
    setError(null);
    setIssueFilter('all');
    setSearchQuery('');
    setPage(1);
  };

  const filteredIssues = useMemo(() => {
    if (!result) return [];
    const q = searchQuery.trim().toLowerCase();
    return result.issueRows.filter((row) => {
      if (issueFilter === 'Not sent to Rezo' && row.status.toLowerCase() !== 'not sent to rezo') {
        return false;
      }
      if (issueFilter === 'Pending with Rezo' && row.status.toLowerCase() !== 'pending with rezo') {
        return false;
      }
      if (
        issueFilter === 'Open / In Progress' &&
        row.status.toLowerCase() !== 'open' &&
        row.status.toLowerCase() !== 'in progress'
      ) {
        return false;
      }
      if (
        issueFilter === 'Re-Open / In-progress Re-Open' &&
        row.status.toLowerCase() !== 're-open' &&
        row.status.toLowerCase() !== 'in-progress re-open'
      ) {
        return false;
      }
      if (!q) return true;
      return (
        row.compositeKey.toLowerCase().includes(q) ||
        row.vin.toLowerCase().includes(q) ||
        row.channel.toLowerCase().includes(q) ||
        row.status.toLowerCase().includes(q) ||
        row.reason.toLowerCase().includes(q)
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
      <div className="upload-grid" style={{ gridTemplateColumns: '1fr' }}>
        <div
          className={`dropzone ${isDragging ? 'drag-over' : ''} ${fileData ? 'uploaded' : ''}`}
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
            accept=".csv,.xlsx,.xlsm,.xls"
            style={{ display: 'none' }}
            onChange={(e) => {
              const selected = e.target.files?.[0];
              e.target.value = '';
              if (selected) void handleFile(selected);
            }}
          />
          <div className="dropzone-icon">
            {fileData ? <FileSpreadsheet size={24} /> : <Upload size={24} />}
          </div>
          <div className="dropzone-title">
            {fileData ? fileData.fileName : 'S3 Reco File Upload Karein (CSV / Excel)'}
          </div>
          <div className="dropzone-sub">
            {fileData
              ? `${fileData.rowCount.toLocaleString()} rows loaded • ${fileData.headers.length} columns detected`
              : 'updated_concerndate_*.csv ya Excel file drag & drop karein ya click karke select karein'}
          </div>
          {fileData && (
            <div className="dropzone-badge">
              <CheckCircle2 size={14} /> Ready for S3 Reco
            </div>
          )}
        </div>
      </div>

      <div className="config-bar">
        <div className="config-group">
          <div className="field">
            <label htmlFor="s3-ref-date">
              <Calendar size={12} style={{ verticalAlign: 'middle', marginRight: 4 }} />
              Reference Date (Current Date)
            </label>
            <input
              id="s3-ref-date"
              type="date"
              className="input"
              value={referenceDate}
              onChange={(e) => setReferenceDate(e.target.value)}
            />
          </div>

          <div className="field">
            <label htmlFor="s3-cutoff-preview">Cutoff Date (Current - 7 Days)</label>
            <input
              id="s3-cutoff-preview"
              type="text"
              className="input mono"
              value={cutoffPreview}
              readOnly
              style={{ width: 135, background: '#f8fafc', color: '#475569' }}
            />
          </div>

          <div className="field">
            <label htmlFor="s3-date-col">Date Column</label>
            <select
              id="s3-date-col"
              className="select"
              value={dateColumn}
              onChange={(e) => setDateColumn(e.target.value)}
              disabled={!fileData}
            >
              {dateColumnOptions.map((col) => (
                <option key={col} value={col}>
                  {col}
                </option>
              ))}
            </select>
          </div>
        </div>

        <div className="config-group">
          {fileData && (
            <button type="button" className="btn btn-ghost" onClick={handleReset}>
              <RotateCcw size={15} /> Reset
            </button>
          )}
          {result && (
            <button
              type="button"
              className="btn btn-success"
              onClick={() => downloadS3RecoReport(result)}
            >
              <Download size={15} /> Download S3 Reco Excel
            </button>
          )}
          <button
            type="button"
            className="btn btn-primary"
            disabled={!fileData || Boolean(loadingText)}
            onClick={() => void handleRun()}
          >
            {loadingText ? <Loader2 size={15} className="spin" /> : <Play size={15} />}
            Run S3 Reco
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
            <h3>S3 Reco Validation Rules</h3>
            <p style={{ maxWidth: 680, margin: '8px auto 0', lineHeight: 1.6 }}>
              1. <strong>Not sent to Rezo</strong>: Date &le; <code>{cutoffPreview}</code> (Current Date - 7 tak aur usse pehle ki date).
              <br />
              2. <strong>Pending with Rezo</strong>: Date &gt; <code>{cutoffPreview}</code> (Current Date - 7 se aage ki date).
              <br />
              3. <strong>Open</strong> &amp; <strong>In Progress</strong>: <code>reopencount</code>, <code>iteration</code>, <code>resolved</code>, <code>date_of_resolution</code> sab null/blank hone chahiye.
              <br />
              4. <strong>Re-Open</strong> &amp; <strong>In-progress Re-Open</strong>: ye chaaro columns null nahi hone chahiye.
            </p>
          </div>
        </div>
      )}

      {result && (
        <>
          <div className="kpi-grid">
            <div className="kpi-card">
              <div className="kpi-label">Total Records</div>
              <div className="kpi-value">{result.totalRows.toLocaleString()}</div>
              <div className="kpi-sub">Cutoff: {result.cutoffDate}</div>
            </div>
            <div className="kpi-card">
              <div className="kpi-label">Valid / Passed</div>
              <div className="kpi-value" style={{ color: '#15803d' }}>
                {result.totalPassed.toLocaleString()}
              </div>
              <div className="kpi-sub">Rules ke hisaab se OK</div>
            </div>
            <div className="kpi-card">
              <div className="kpi-label">Total Failed / Issues</div>
              <div
                className="kpi-value"
                style={{ color: result.totalFailed > 0 ? '#b91c1c' : '#15803d' }}
              >
                {result.totalFailed.toLocaleString()}
              </div>
              <div className="kpi-sub">
                NotSent: {result.notSentFailed} • Pending: {result.pendingFailed}
              </div>
            </div>
            <div className="kpi-card">
              <div className="kpi-label">Open / Re-Open Issues</div>
              <div
                className="kpi-value"
                style={{
                  color:
                    result.openInProgressFailed + result.reOpenFailed > 0 ? '#b45309' : '#15803d',
                }}
              >
                {(result.openInProgressFailed + result.reOpenFailed).toLocaleString()}
              </div>
              <div className="kpi-sub">
                Open/InProg: {result.openInProgressFailed} • ReOpen: {result.reOpenFailed}
              </div>
            </div>
          </div>

          <div className="card">
            <div className="card-header">
              <div>
                <h2>autovynremarks Status Summary</h2>
                <p>Har status ka Total, Valid (Pass) aur Issue (Fail) count</p>
              </div>
            </div>
            <div className="table-wrap">
              <table>
                <thead>
                  <tr>
                    <th>autovynremarks</th>
                    <th className="num">Total</th>
                    <th className="num">Valid (Pass)</th>
                    <th className="num">Issue (Fail)</th>
                  </tr>
                </thead>
                <tbody>
                  {result.statusSummary.map((row) => (
                    <tr key={row.status}>
                      <td style={{ fontWeight: 600 }}>{row.status}</td>
                      <td className="num">{row.totalCount.toLocaleString()}</td>
                      <td className="num" style={{ color: '#15803d', fontWeight: 600 }}>
                        {row.passedCount.toLocaleString()}
                      </td>
                      <td
                        className="num"
                        style={{
                          color: row.failedCount > 0 ? '#b91c1c' : '#64748b',
                          fontWeight: row.failedCount > 0 ? 700 : 400,
                        }}
                      >
                        {row.failedCount.toLocaleString()}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>

          <div className="card">
            <div className="card-header">
              <div>
                <h2>Failed / Issue Rows ({filteredIssues.length.toLocaleString()})</h2>
                <p>Sirf wahi rows jahan S3 Reco rule fail hua hai</p>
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
                    placeholder="Search VIN, key, reason..."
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
              {(
                [
                  { id: 'all', label: `All (${result.totalFailed})` },
                  { id: 'Not sent to Rezo', label: `Not sent to Rezo (${result.notSentFailed})` },
                  { id: 'Pending with Rezo', label: `Pending with Rezo (${result.pendingFailed})` },
                  {
                    id: 'Open / In Progress',
                    label: `Open / In Progress (${result.openInProgressFailed})`,
                  },
                  {
                    id: 'Re-Open / In-progress Re-Open',
                    label: `Re-Open / In-progress Re-Open (${result.reOpenFailed})`,
                  },
                ] as { id: IssueFilter; label: string }[]
              ).map((chip) => (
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
                <h3>Koi Failed Case Nahi Mila</h3>
                <p>Selected filter mein saari rows S3 Reco rules ke according valid hain.</p>
              </div>
            ) : (
              <>
                <div className="table-wrap">
                  <table>
                    <thead>
                      <tr>
                        <th>Row</th>
                        <th>composite_key</th>
                        <th>VIN</th>
                        <th>Channel</th>
                        <th>autovynremarks</th>
                        <th>{result.dateColumn}</th>
                        <th>reopencount</th>
                        <th>iteration</th>
                        <th>resolved</th>
                        <th>date_of_resolution</th>
                        <th>Failure Reason</th>
                      </tr>
                    </thead>
                    <tbody>
                      {pagedIssues.map((row) => (
                        <tr key={`${row.rowNumber}-${row.compositeKey}`}>
                          <td className="num">{row.rowNumber}</td>
                          <td className="mono">{row.compositeKey}</td>
                          <td className="mono">{row.vin}</td>
                          <td>{row.channel}</td>
                          <td>
                            <span className="pill fail">{row.status}</span>
                          </td>
                          <td className="mono">{row.dateValue || 'null'}</td>
                          <td className="mono">{row.reopencount || 'null'}</td>
                          <td className="mono">{row.iteration || 'null'}</td>
                          <td className="mono">{row.resolved || 'null'}</td>
                          <td className="mono">{row.dateOfResolution || 'null'}</td>
                          <td style={{ color: '#b91c1c', fontWeight: 500 }}>{row.reason}</td>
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
