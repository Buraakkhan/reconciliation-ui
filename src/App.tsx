import { useEffect, useMemo, useState } from 'react';
import * as XLSX from 'xlsx';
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
  CHANNELS,
  ChannelName,
  detectSampleMonthColumn,
} from './reconcile';
import {
  WorkerChannelFileMeta,
  WorkerReconciliationResult,
  workerClearFiles,
  workerExportFilteredRezo,
  workerExportReconciledSqs,
  workerGetAvailableMonths,
  workerParseChannelFile,
  workerRunReconciliation,
} from './workerClient';
import DailyPsfNpsView from './DailyPsfNpsView';
import Daily10AmView from './Daily10AmView';
import Daily8PmView from './Daily8PmView';
import S3RecoView from './S3RecoView';
import CxmsRezoView from './CxmsRezoView';
import SummaryRecoView from './SummaryRecoView';

type ActiveMenu = 'sqs_rezo' | 'daily_psf_nps' | 'daily_10am' | 'daily_8pm' | 's3_reco' | 'cxms_rezo' | 'summary_reco';

function getTodayDateStamp(): string {
  const now = new Date();
  const dd = String(now.getDate()).padStart(2, '0');
  const mm = String(now.getMonth() + 1).padStart(2, '0');
  const yyyy = now.getFullYear();
  return `${dd}-${mm}-${yyyy}`;
}

export default function App() {
  const [activeMenu, setActiveMenu] = useState<ActiveMenu>('daily_8pm');

  // Separate 6-file mode state (3 SQS + 3 Rezo)
  const [sqsChannelFiles, setSqsChannelFiles] = useState<
    Partial<Record<ChannelName, WorkerChannelFileMeta>>
  >({});
  const [rezoChannelFiles, setRezoChannelFiles] = useState<
    Partial<Record<ChannelName, WorkerChannelFileMeta>>
  >({});

  const [sqsMonthCol, setSqsMonthCol] = useState<string>('');
  const [rezoMonthCol, setRezoMonthCol] = useState<string>('');
  const [availableMonths, setAvailableMonths] = useState<string[]>([]);
  const [result, setResult] = useState<WorkerReconciliationResult | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [isProcessing, setIsProcessing] = useState(false);
  const [progressMsg, setProgressMsg] = useState<string>('');
  const [loadingSlots, setLoadingSlots] = useState<Record<string, boolean>>({});

  // Drag states
  const [dragTarget, setDragTarget] = useState<string | null>(null);

  // Filter for Sample Month
  const [monthChannelFilter, setMonthChannelFilter] = useState<'ALL' | ChannelName>('ALL');
  const [selectedMonths, setSelectedMonths] = useState<string[]>([]);

  const activeChannels = useMemo<ChannelName[]>(() => {
    return CHANNELS.filter((ch) => Boolean(sqsChannelFiles[ch] && rezoChannelFiles[ch]));
  }, [sqsChannelFiles, rezoChannelFiles]);

  const sqsReady = Object.keys(sqsChannelFiles).length > 0;
  const rezoReady = Object.keys(rezoChannelFiles).length > 0;

  const sqsAvailableHeaders = useMemo(() => {
    const set = new Set<string>();
    for (const ch of CHANNELS) {
      const f = sqsChannelFiles[ch];
      if (f) for (const h of f.headers) set.add(h);
    }
    return Array.from(set);
  }, [sqsChannelFiles]);

  const rezoAvailableHeaders = useMemo(() => {
    const set = new Set<string>();
    for (const ch of CHANNELS) {
      const f = rezoChannelFiles[ch];
      if (f) for (const h of f.headers) set.add(h);
    }
    return Array.from(set);
  }, [rezoChannelFiles]);

  function buildWorkerIds(kind: 'sqs' | 'rezo'): Record<string, string> {
    const map = kind === 'sqs' ? sqsChannelFiles : rezoChannelFiles;
    const out: Record<string, string> = {};
    for (const ch of CHANNELS) {
      if (map[ch]) out[ch] = map[ch]!.id;
    }
    return out;
  }

  useEffect(() => {
    let cancelled = false;
    async function refreshMonths() {
      if (!sqsReady || !rezoReady || activeChannels.length === 0) {
        setAvailableMonths([]);
        setSelectedMonths([]);
        return;
      }
      try {
        const months = await workerGetAvailableMonths({
          mode: 'separate',
          sqsIds: buildWorkerIds('sqs'),
          rezoIds: buildWorkerIds('rezo'),
          sqsMonthCol,
          rezoMonthCol,
          activeChannels,
        });
        if (!cancelled) {
          setAvailableMonths(months);
          setSelectedMonths(months);
        }
      } catch {
        if (!cancelled) {
          setAvailableMonths([]);
          setSelectedMonths([]);
        }
      }
    }
    refreshMonths();
    return () => {
      cancelled = true;
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [
    sqsChannelFiles,
    rezoChannelFiles,
    sqsMonthCol,
    rezoMonthCol,
    activeChannels,
  ]);

  async function handleChannelFileSelect(
    kind: 'sqs' | 'rezo',
    channel: ChannelName,
    file: File
  ) {
    setError(null);
    setResult(null);
    const slotKey = `${kind}-${channel}`;
    setLoadingSlots((prev) => ({ ...prev, [slotKey]: true }));
    try {
      const buffer = await file.arrayBuffer();
      const id = slotKey;
      const parsed = await workerParseChannelFile(id, channel, file.name, buffer);
      if (kind === 'sqs') {
        setSqsChannelFiles((prev) => ({ ...prev, [channel]: parsed }));
        if (!sqsMonthCol) {
          setSqsMonthCol(detectSampleMonthColumn(parsed.headers));
        }
      } else {
        setRezoChannelFiles((prev) => ({ ...prev, [channel]: parsed }));
        if (!rezoMonthCol) {
          setRezoMonthCol(detectSampleMonthColumn(parsed.headers));
        }
      }
    } catch (err) {
      setError(err instanceof Error ? err.message : 'File read karne mein error aaya.');
    } finally {
      setLoadingSlots((prev) => ({ ...prev, [slotKey]: false }));
    }
  }

  async function executeReconcile(
    sqsColOverride?: string,
    rezoColOverride?: string,
    monthsOverride?: string[]
  ) {
    if (!sqsReady || !rezoReady || activeChannels.length === 0) return;

    setError(null);
    setIsProcessing(true);
    setProgressMsg('Starting reconciliation...');
    try {
      const sCol = sqsColOverride ?? sqsMonthCol;
      const rCol = rezoColOverride ?? rezoMonthCol;
      const monthsToUse = monthsOverride ?? selectedMonths;

      const sqsFileName = 'SQS_Channels.xlsx';
      const rezoFileName = 'Rezo_Channels.xlsx';

      const res = await workerRunReconciliation(
        {
          mode: 'separate',
          sqsIds: buildWorkerIds('sqs'),
          rezoIds: buildWorkerIds('rezo'),
          sqsFileName,
          rezoFileName,
          sqsMonthCol: sCol,
          rezoMonthCol: rCol,
          selectedMonths: availableMonths.length > 0 ? monthsToUse : undefined,
          activeChannels,
        },
        (msg) => setProgressMsg(msg)
      );
      setResult(res);
    } catch (err) {
      setResult(null);
      setError(err instanceof Error ? err.message : 'Reconciliation failed.');
    } finally {
      setIsProcessing(false);
      setProgressMsg('');
    }
  }

  async function handleExportReconciledSqs() {
    if (!result) return;
    setIsProcessing(true);
    setProgressMsg('Generating Reconciled SQS (.xlsx)...');
    try {
      const bytes = await workerExportReconciledSqs(
        {
          mode: 'separate',
          sqsIds: buildWorkerIds('sqs'),
          rezoIds: buildWorkerIds('rezo'),
          sqsMonthCol,
          rezoMonthCol,
          selectedMonths: availableMonths.length > 0 ? selectedMonths : undefined,
          activeChannels,
        },
        (msg) => setProgressMsg(msg)
      );
      const blob = new Blob([bytes], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      const baseName = result.sqsFileName.replace(/\.(xlsx|xlsm|xls|csv)$/i, '');
      a.href = url;
      a.download = `${baseName}_Reconciled_${getTodayDateStamp()}.xlsx`;
      a.click();
      setTimeout(() => URL.revokeObjectURL(url), 5000);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Export failed.');
    } finally {
      setIsProcessing(false);
      setProgressMsg('');
    }
  }

  async function handleExportFilteredRezo() {
    if (!result || !rezoReady) return;
    setIsProcessing(true);
    setProgressMsg('Preparing Rezo Excel (selected Sample Month only)...');
    try {
      const rezoIds: Record<string, string> = {};
      for (const ch of activeChannels) {
        rezoIds[ch] = rezoChannelFiles[ch]!.id;
      }
      const bytes = await workerExportFilteredRezo(
        {
          mode: 'separate',
          rezoIds,
          rezoMonthCol,
          selectedMonths: availableMonths.length > 0 ? selectedMonths : undefined,
          activeChannels,
        },
        (msg) => setProgressMsg(msg)
      );
      const blob = new Blob([bytes], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      const baseName = result.rezoFileName.replace(/\.(xlsx|xlsm|xls|csv)$/i, '');
      a.href = url;
      a.download = `${baseName}_Filtered_${getTodayDateStamp()}.xlsx`;
      a.click();
      setTimeout(() => URL.revokeObjectURL(url), 5000);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Rezo export failed.');
    } finally {
      setIsProcessing(false);
      setProgressMsg('');
    }
  }

  function handleExportSummaryReport() {
    if (!result) return;
    const wb = XLSX.utils.book_new();
    const summaryRows = CHANNELS.map((ch) => {
      const s = result.channels[ch];
      return {
        Channel: ch,
        'SQS Total Count': s.sqsTotalRows,
        'Rezo Total Count': s.rezoTotalRows,
        'Count Diff (SQS - Rezo)': s.sqsTotalRows - s.rezoTotalRows,
        'Found in Rezo': s.foundCount,
        'Not Found in Rezo (#N/A)': s.notFoundCount,
        'Matched Rows (Both TRUE)': s.matchedRowsCount,
        'Mismatch Rows': s.mismatchRowsCount,
        'FALSE Cells (Z:AA)': s.falseCellsCount,
        [`${s.col1Header} (Z) FALSE`]: s.col1FalseCount,
        [`${s.col2Header} (AA) FALSE`]: s.col2FalseCount,
      };
    });
    summaryRows.push({
      Channel: 'TOTAL' as ChannelName,
      'SQS Total Count': result.totalSqsRows,
      'Rezo Total Count': result.totalRezoRows,
      'Count Diff (SQS - Rezo)': result.totalSqsRows - result.totalRezoRows,
      'Found in Rezo': result.totalFound,
      'Not Found in Rezo (#N/A)': result.totalNotFound,
      'Matched Rows (Both TRUE)': result.totalMatchedRows,
      'Mismatch Rows': result.totalMismatchRows,
      'FALSE Cells (Z:AA)': result.totalFalseCells,
      'Col 1 (Z) FALSE': CHANNELS.reduce((a, c) => a + result.channels[c].col1FalseCount, 0),
      'Col 2 (AA) FALSE': CHANNELS.reduce((a, c) => a + result.channels[c].col2FalseCount, 0),
    } as (typeof summaryRows)[number]);
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(summaryRows), 'Channel Summary');

    const monthRows: Record<string, string | number>[] = [];
    for (const ch of CHANNELS) {
      for (const m of result.channels[ch].sampleMonthStats) {
        monthRows.push({
          Channel: ch,
          'Sample Month': m.sampleMonth,
          'SQS Count': m.sqsCount,
          'Rezo Count': m.rezoCount,
          'Difference (SQS - Rezo)': m.difference,
          'Matched Rows': m.matchedCount,
          'Not Found in Rezo': m.notFoundCount,
          'Mismatch Rows': m.mismatchRowsCount,
          'FALSE Cells': m.falseCellsCount,
        });
      }
    }
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(monthRows), 'Sample Month Wise');
    XLSX.writeFile(wb, `SQS_vs_Rezo_Summary_Report_${getTodayDateStamp()}.xlsx`);
  }

  function handleToggleMonth(month: string) {
    setSelectedMonths((prev) =>
      prev.includes(month) ? prev.filter((m) => m !== month) : [...prev, month]
    );
  }

  function handleReset() {
    setSqsChannelFiles({});
    setRezoChannelFiles({});
    setSqsMonthCol('');
    setRezoMonthCol('');
    setAvailableMonths([]);
    setSelectedMonths([]);
    setResult(null);
    setError(null);
    setLoadingSlots({});
    void workerClearFiles();
  }

  // Flattened Sample Month wise rows
  const sampleMonthRows = useMemo(() => {
    if (!result) return [];
    const targetChannels =
      monthChannelFilter === 'ALL' ? CHANNELS : [monthChannelFilter];
    const rows: Array<{
      channel: ChannelName;
      sampleMonth: string;
      sqsCount: number;
      rezoCount: number;
      difference: number;
      matchedCount: number;
      notFoundCount: number;
      mismatchRowsCount: number;
      falseCellsCount: number;
    }> = [];
    for (const ch of targetChannels) {
      for (const st of result.channels[ch].sampleMonthStats) {
        rows.push({ channel: ch, ...st });
      }
    }
    return rows;
  }, [result, monthChannelFilter]);

  const sampleMonthTotals = useMemo(() => {
    return sampleMonthRows.reduce(
      (acc, r) => ({
        sqsCount: acc.sqsCount + r.sqsCount,
        rezoCount: acc.rezoCount + r.rezoCount,
        difference: acc.difference + r.difference,
        matchedCount: acc.matchedCount + r.matchedCount,
        notFoundCount: acc.notFoundCount + r.notFoundCount,
        mismatchRowsCount: acc.mismatchRowsCount + r.mismatchRowsCount,
        falseCellsCount: acc.falseCellsCount + r.falseCellsCount,
      }),
      {
        sqsCount: 0,
        rezoCount: 0,
        difference: 0,
        matchedCount: 0,
        notFoundCount: 0,
        mismatchRowsCount: 0,
        falseCellsCount: 0,
      }
    );
  }, [sampleMonthRows]);

  return (
    <div className="app-shell">
      <header className="topbar">
        <div className="brand">
          <div className="brand-icon">
            <FileSpreadsheet size={22} />
          </div>
          <div>
            <h1>
              {activeMenu === 'sqs_rezo'
                ? 'SQS vs Rezo Reconciliation'
                : activeMenu === 'daily_psf_nps'
                ? 'Daily 2 PM Reco'
                : activeMenu === 'daily_10am'
                ? 'Daily 10 Am Reco'
                : activeMenu === 's3_reco'
                ? 'S3 Reco'
                : activeMenu === 'cxms_rezo'
                ? 'CXMS vs Rezo'
                : activeMenu === 'summary_reco'
                ? 'Summary'
                : 'Daily 8 PM Reco'}
            </h1>
            <p>
              {activeMenu === 'sqs_rezo'
                ? 'Arena, Nexa & TV channel reconciliation with Sample Month wise count breakdown'
                : activeMenu === 'daily_psf_nps'
                ? 'Remark counts & FALSE cases from PsfKaraBlasterFinalTable vs YesterdayUPdatedPsfLead'
                : activeMenu === 'daily_10am'
                ? 'TodayPSFLeadTable, DuplicateVinMobileReport & PsfKaraBlasterTable 3-sheet reco'
                : activeMenu === 's3_reco'
                ? 'autovynremarks date & Re-Open column validation (Not sent to Rezo, Pending with Rezo, Open / In Progress, Re-Open)'
                : activeMenu === 'cxms_rezo'
                ? 'CXMS vs Rezo full comparison (PSF, NPS, Rating Sources, Duplicates & Main reco export)'
                : activeMenu === 'summary_reco'
                ? 'After Reco file upload karke Pivot Status summary table dekhein'
                : 'YesterdayUPdatedPsfLead vs report-Sales_Data (U:W comparison & Reconciled Lead)'}
            </p>
            <div style={{ fontSize: '0.74rem', color: '#64748b', marginTop: 4, display: 'flex', alignItems: 'center', gap: 6 }}>
              <span style={{ display: 'inline-block', width: 7, height: 7, borderRadius: '50%', background: '#16a34a' }} />
              <span>Last Production Build: <strong>{__BUILD_TIME__}</strong></span>
            </div>
          </div>
        </div>
        <div className="topbar-actions">
          <div className="tabs" role="tablist" aria-label="Reconciliation Menu">
            <button
              type="button"
              role="tab"
              aria-selected={activeMenu === 'daily_8pm'}
              className={`tab-btn ${activeMenu === 'daily_8pm' ? 'active' : ''}`}
              onClick={() => setActiveMenu('daily_8pm')}
            >
              1. Daily 8 PM Reco
            </button>
            <button
              type="button"
              role="tab"
              aria-selected={activeMenu === 'daily_10am'}
              className={`tab-btn ${activeMenu === 'daily_10am' ? 'active' : ''}`}
              onClick={() => setActiveMenu('daily_10am')}
            >
              2. Daily 10 Am Reco
            </button>
            <button
              type="button"
              role="tab"
              aria-selected={activeMenu === 'sqs_rezo'}
              className={`tab-btn ${activeMenu === 'sqs_rezo' ? 'active' : ''}`}
              onClick={() => setActiveMenu('sqs_rezo')}
            >
              3. SQS vs Rezo
            </button>
            <button
              type="button"
              role="tab"
              aria-selected={activeMenu === 'daily_psf_nps'}
              className={`tab-btn ${activeMenu === 'daily_psf_nps' ? 'active' : ''}`}
              onClick={() => setActiveMenu('daily_psf_nps')}
            >
              4. Daily 2 PM Reco
            </button>
            <button
              type="button"
              role="tab"
              aria-selected={activeMenu === 's3_reco'}
              className={`tab-btn ${activeMenu === 's3_reco' ? 'active' : ''}`}
              onClick={() => setActiveMenu('s3_reco')}
            >
              5. S3 Reco
            </button>
            <button
              type="button"
              role="tab"
              aria-selected={activeMenu === 'cxms_rezo'}
              className={`tab-btn ${activeMenu === 'cxms_rezo' ? 'active' : ''}`}
              onClick={() => setActiveMenu('cxms_rezo')}
            >
              6. CXMS vs Rezo
            </button>
            <button
              type="button"
              role="tab"
              aria-selected={activeMenu === 'summary_reco'}
              className={`tab-btn ${activeMenu === 'summary_reco' ? 'active' : ''}`}
              onClick={() => setActiveMenu('summary_reco')}
            >
              7. Summary
            </button>
          </div>
          {activeMenu === 'sqs_rezo' && (sqsReady || rezoReady) && (
            <button type="button" className="btn btn-ghost" onClick={handleReset}>
              <RotateCcw size={16} />
              Reset
            </button>
          )}
        </div>
      </header>

      {activeMenu === 'daily_psf_nps' ? (
        <DailyPsfNpsView />
      ) : activeMenu === 'daily_10am' ? (
        <Daily10AmView />
      ) : activeMenu === 'daily_8pm' ? (
        <Daily8PmView />
      ) : activeMenu === 's3_reco' ? (
        <S3RecoView />
      ) : activeMenu === 'cxms_rezo' ? (
        <CxmsRezoView />
      ) : activeMenu === 'summary_reco' ? (
        <SummaryRecoView />
      ) : (
        <>

      {/* Upload Cards (3 SQS + 3 Rezo) */}
      <div className="upload-grid" style={{ alignItems: 'start' }}>
          {/* SQS 3 Channel Files */}
          <div className="card" style={{ marginBottom: 0 }}>
            <div className="card-header">
              <div>
                <h2>SQS Channel Files (Arena, Nexa, TV)</h2>
                <p>Teeno channel ki alag-alag SQS files upload karein</p>
              </div>
              <span className="file-badge sqs">SQS</span>
            </div>
            <div style={{ padding: 14, display: 'grid', gap: 10 }}>
              {CHANNELS.map((ch) => {
                const f = sqsChannelFiles[ch];
                const dKey = `sqs-${ch}`;
                return (
                  <label
                    key={dKey}
                    className={`dropzone ${dragTarget === dKey ? 'dragging' : ''} ${f ? 'loaded' : ''}`}
                    style={{ padding: 12, display: 'block' }}
                    onDragOver={(e) => {
                      e.preventDefault();
                      setDragTarget(dKey);
                    }}
                    onDragLeave={() => setDragTarget(null)}
                    onDrop={(e) => {
                      e.preventDefault();
                      setDragTarget(null);
                      const file = e.dataTransfer.files?.[0];
                      if (file) handleChannelFileSelect('sqs', ch, file);
                    }}
                  >
                    <input
                      type="file"
                      accept=".xlsx,.xlsm,.xls,.csv"
                      style={{ display: 'none' }}
                      onChange={(e) => {
                        const file = e.target.files?.[0];
                        if (file) handleChannelFileSelect('sqs', ch, file);
                        e.target.value = '';
                      }}
                    />
                    <div className="dropzone-header" style={{ alignItems: 'center' }}>
                      <div className="dropzone-title-row">
                        <span className={`pill ${ch.toLowerCase()}`}>{ch}</span>
                        <span style={{ fontSize: '0.86rem', fontWeight: 600 }}>
                          {loadingSlots[dKey]
                            ? `Reading ${ch} file...`
                            : f
                            ? f.fileName
                            : `Upload SQS ${ch} file`}
                        </span>
                      </div>
                      <div style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
                        {loadingSlots[dKey] ? (
                          <Loader2 size={16} className="spin" style={{ color: 'var(--primary)' }} />
                        ) : f ? (
                          <span className="chip ok">{f.rowCount.toLocaleString()} rows</span>
                        ) : (
                          <Upload size={16} style={{ color: 'var(--text-muted)' }} />
                        )}
                      </div>
                    </div>
                  </label>
                );
              })}
            </div>
          </div>

          {/* Rezo 3 Channel Files */}
          <div className="card" style={{ marginBottom: 0 }}>
            <div className="card-header">
              <div>
                <h2>Rezo Channel Files (Arena, Nexa, TV)</h2>
                <p>Teeno channel ki alag-alag Rezo files upload karein</p>
              </div>
              <span className="file-badge rezo">REZO</span>
            </div>
            <div style={{ padding: 14, display: 'grid', gap: 10 }}>
              {CHANNELS.map((ch) => {
                const f = rezoChannelFiles[ch];
                const dKey = `rezo-${ch}`;
                return (
                  <label
                    key={dKey}
                    className={`dropzone ${dragTarget === dKey ? 'dragging' : ''} ${f ? 'loaded' : ''}`}
                    style={{ padding: 12, display: 'block' }}
                    onDragOver={(e) => {
                      e.preventDefault();
                      setDragTarget(dKey);
                    }}
                    onDragLeave={() => setDragTarget(null)}
                    onDrop={(e) => {
                      e.preventDefault();
                      setDragTarget(null);
                      const file = e.dataTransfer.files?.[0];
                      if (file) handleChannelFileSelect('rezo', ch, file);
                    }}
                  >
                    <input
                      type="file"
                      accept=".xlsx,.xlsm,.xls,.csv"
                      style={{ display: 'none' }}
                      onChange={(e) => {
                        const file = e.target.files?.[0];
                        if (file) handleChannelFileSelect('rezo', ch, file);
                        e.target.value = '';
                      }}
                    />
                    <div className="dropzone-header" style={{ alignItems: 'center' }}>
                      <div className="dropzone-title-row">
                        <span className={`pill ${ch.toLowerCase()}`}>{ch}</span>
                        <span style={{ fontSize: '0.86rem', fontWeight: 600 }}>
                          {loadingSlots[dKey]
                            ? `Reading ${ch} file...`
                            : f
                            ? f.fileName
                            : `Upload Rezo ${ch} file`}
                        </span>
                      </div>
                      <div style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
                        {loadingSlots[dKey] ? (
                          <Loader2 size={16} className="spin" style={{ color: 'var(--primary)' }} />
                        ) : f ? (
                          <span className="chip ok">{f.rowCount.toLocaleString()} rows</span>
                        ) : (
                          <Upload size={16} style={{ color: 'var(--text-muted)' }} />
                        )}
                      </div>
                    </div>
                  </label>
                );
              })}
            </div>
          </div>
        </div>

      {/* Config & Run Bar */}
      <div className="config-bar">
        <div className="config-group">
          <div className="field">
            <label htmlFor="sqs-month-col">SQS Sample Month Col:</label>
            <select
              id="sqs-month-col"
              className="select"
              value={sqsMonthCol}
              disabled={!sqsReady}
              onChange={(e) => {
                setSqsMonthCol(e.target.value);
                if (sqsReady && rezoReady && result) {
                  executeReconcile(e.target.value, rezoMonthCol);
                }
              }}
            >
              <option value="">(None / All)</option>
              {sqsAvailableHeaders.map((h) => (
                <option key={h} value={h}>
                  {h}
                </option>
              ))}
            </select>
          </div>

          <div className="field">
            <label htmlFor="rezo-month-col">Rezo Sample Month Col:</label>
            <select
              id="rezo-month-col"
              className="select"
              value={rezoMonthCol}
              disabled={!rezoReady}
              onChange={(e) => {
                setRezoMonthCol(e.target.value);
                if (sqsReady && rezoReady && result) {
                  executeReconcile(sqsMonthCol, e.target.value);
                }
              }}
            >
              <option value="">(None / All)</option>
              {rezoAvailableHeaders.map((h) => (
                <option key={h} value={h}>
                  {h}
                </option>
              ))}
            </select>
          </div>
        </div>

        <div className="config-group">
          {result && (
            <>
              <button
                type="button"
                className="btn btn-secondary"
                disabled={isProcessing}
                onClick={handleExportSummaryReport}
              >
                <Download size={16} />
                Summary Report (.xlsx)
              </button>
              <button
                type="button"
                className="btn btn-success"
                disabled={isProcessing}
                onClick={handleExportReconciledSqs}
              >
                <Download size={16} />
                Reconciled SQS (.xlsx)
              </button>
              <button
                type="button"
                className="btn btn-secondary"
                disabled={isProcessing}
                onClick={handleExportFilteredRezo}
              >
                <Download size={16} />
                Rezo Filtered (.xlsx)
              </button>
            </>
          )}
          <button
            type="button"
            className="btn btn-primary"
            disabled={
              !sqsReady ||
              !rezoReady ||
              activeChannels.length === 0 ||
              isProcessing ||
              (availableMonths.length > 0 && selectedMonths.length === 0)
            }
            onClick={() => executeReconcile()}
          >
            {isProcessing ? <Loader2 size={16} className="spin" /> : <Play size={16} />}
            {isProcessing ? 'Reconciling...' : 'Run Reconciliation'}
          </button>
        </div>
      </div>

      {/* Loader Banner */}
      {isProcessing && (
        <div className="loader-banner">
          <Loader2 size={20} className="spin" />
          <span>{progressMsg || 'Processing reconciliation...'}</span>
        </div>
      )}

      {/* Sample Month Selector (appears once both files are uploaded) */}
      {sqsReady && rezoReady && availableMonths.length > 0 && (
        <div className="config-bar" style={{ marginTop: -8 }}>
          <div style={{ width: '100%' }}>
            <div
              style={{
                display: 'flex',
                flexWrap: 'wrap',
                alignItems: 'center',
                justifyContent: 'space-between',
                gap: 10,
                marginBottom: 10,
              }}
            >
              <div style={{ fontSize: '0.85rem', fontWeight: 600, color: 'var(--text)' }}>
                Sample Month Choose Karein ({selectedMonths.length} / {availableMonths.length}{' '}
                selected):
              </div>
              <div style={{ display: 'flex', gap: 8 }}>
                <button
                  type="button"
                  className="btn btn-secondary"
                  style={{ padding: '4px 10px', fontSize: '0.78rem' }}
                  onClick={() => setSelectedMonths(availableMonths)}
                >
                  Select All
                </button>
                <button
                  type="button"
                  className="btn btn-ghost"
                  style={{ padding: '4px 10px', fontSize: '0.78rem' }}
                  onClick={() => setSelectedMonths([])}
                >
                  Clear All
                </button>
              </div>
            </div>
            <div style={{ display: 'flex', flexWrap: 'wrap', gap: 8 }}>
              {availableMonths.map((month) => {
                const checked = selectedMonths.includes(month);
                return (
                  <label
                    key={month}
                    style={{
                      display: 'inline-flex',
                      alignItems: 'center',
                      gap: 6,
                      padding: '6px 12px',
                      borderRadius: 999,
                      fontSize: '0.82rem',
                      fontWeight: 600,
                      cursor: 'pointer',
                      border: `1px solid ${checked ? 'var(--primary)' : 'var(--border-strong)'}`,
                      background: checked ? 'var(--primary-soft)' : 'var(--surface)',
                      color: checked ? 'var(--primary)' : 'var(--text-secondary)',
                      userSelect: 'none',
                    }}
                  >
                    <input
                      type="checkbox"
                      checked={checked}
                      onChange={() => handleToggleMonth(month)}
                      style={{ accentColor: 'var(--primary)', cursor: 'pointer' }}
                    />
                    {month}
                  </label>
                );
              })}
            </div>
          </div>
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

      {!result && !error && (
        <div className="card">
          <div className="empty-state">
            <FileSpreadsheet size={40} style={{ opacity: 0.35, marginBottom: 10 }} />
            <h3 style={{ margin: '0 0 6px', color: 'var(--text)' }}>
              Dono Excel files upload karein (SQS aur Rezo)
            </h3>
            <p style={{ margin: 0, fontSize: '0.88rem' }}>
              Upload karne ke baad <strong>Run Reconciliation</strong> par click karein.
            </p>
          </div>
        </div>
      )}

      {result && (
        <>
          {/* KPI Summary */}
          <div className="kpi-grid">
            <div className="kpi-card">
              <div className="kpi-label">SQS Total Count</div>
              <div className="kpi-value" style={{ color: 'var(--primary)' }}>
                {result.totalSqsRows.toLocaleString()}
              </div>
              <div className="kpi-sub">
                A: {result.channels.Arena.sqsTotalRows} · N: {result.channels.Nexa.sqsTotalRows} ·
                TV: {result.channels.TV.sqsTotalRows}
              </div>
            </div>

            <div className="kpi-card">
              <div className="kpi-label">Rezo Total Count</div>
              <div className="kpi-value" style={{ color: 'var(--indigo)' }}>
                {result.totalRezoRows.toLocaleString()}
              </div>
              <div className="kpi-sub">
                A: {result.channels.Arena.rezoTotalRows} · N: {result.channels.Nexa.rezoTotalRows} ·
                TV: {result.channels.TV.rezoTotalRows}
              </div>
            </div>

            <div className="kpi-card">
              <div className="kpi-label">Matched Rows (TRUE)</div>
              <div className="kpi-value" style={{ color: 'var(--success)' }}>
                {result.totalMatchedRows.toLocaleString()}
              </div>
              <div className="kpi-sub">
                Found in Rezo: {result.totalFound.toLocaleString()}
              </div>
            </div>

            <div className="kpi-card">
              <div className="kpi-label">Not Found in Rezo (#N/A)</div>
              <div
                className="kpi-value"
                style={{ color: result.totalNotFound > 0 ? 'var(--danger)' : 'var(--success)' }}
              >
                {result.totalNotFound.toLocaleString()}
              </div>
              <div className="kpi-sub">ISERROR(X2:X{result.totalSqsRows + 1})</div>
            </div>

            <div className="kpi-card">
              <div className="kpi-label">FALSE Cells (Z:AA)</div>
              <div
                className="kpi-value"
                style={{ color: result.totalFalseCells > 0 ? 'var(--warning)' : 'var(--success)' }}
              >
                {result.totalFalseCells.toLocaleString()}
              </div>
              <div className="kpi-sub">
                Mismatch Rows: {result.totalMismatchRows.toLocaleString()}
              </div>
            </div>
          </div>

          {/* Channel-wise Summary */}
          <div className="card">
            <div className="card-header">
              <div>
                <h2>Channel-Wise Reconciliation &amp; Total Count</h2>
                <p>SQS vs Rezo summary across Arena, Nexa, and TV</p>
              </div>
            </div>
            <div className="table-wrap">
              <table>
                <thead>
                  <tr>
                    <th>Channel</th>
                    <th className="num">SQS Count</th>
                    <th className="num">Rezo Count</th>
                    <th className="num">Diff (SQS - Rezo)</th>
                    <th className="num">Found in Rezo</th>
                    <th className="num">Not Found (#N/A)</th>
                    <th className="num">Matched Rows</th>
                    <th className="num">Mismatch Rows</th>
                    <th className="num">Col 1 (Z) FALSE</th>
                    <th className="num">Col 2 (AA) FALSE</th>
                    <th className="num">Total FALSE Cells</th>
                  </tr>
                </thead>
                <tbody>
                  {CHANNELS.map((ch) => {
                    const s = result.channels[ch];
                    const diff = s.sqsTotalRows - s.rezoTotalRows;
                    return (
                      <tr key={ch}>
                        <td>
                          <span className={`pill ${ch.toLowerCase()}`}>{ch}</span>
                        </td>
                        <td className="num">{s.sqsTotalRows.toLocaleString()}</td>
                        <td className="num">{s.rezoTotalRows.toLocaleString()}</td>
                        <td
                          className="num"
                          style={{
                            color: diff === 0 ? 'var(--text-muted)' : 'var(--indigo)',
                            fontWeight: 600,
                          }}
                        >
                          {diff > 0 ? `+${diff}` : diff}
                        </td>
                        <td className="num">{s.foundCount.toLocaleString()}</td>
                        <td
                          className="num"
                          style={{
                            color: s.notFoundCount > 0 ? 'var(--danger)' : 'var(--success)',
                            fontWeight: 600,
                          }}
                        >
                          {s.notFoundCount.toLocaleString()}
                        </td>
                        <td className="num" style={{ color: 'var(--success)', fontWeight: 600 }}>
                          {s.matchedRowsCount.toLocaleString()}
                        </td>
                        <td
                          className="num"
                          style={{
                            color: s.mismatchRowsCount > 0 ? 'var(--warning)' : 'var(--text-muted)',
                            fontWeight: 600,
                          }}
                        >
                          {s.mismatchRowsCount.toLocaleString()}
                        </td>
                        <td className="num">{s.col1FalseCount.toLocaleString()}</td>
                        <td className="num">{s.col2FalseCount.toLocaleString()}</td>
                        <td
                          className="num"
                          style={{
                            color: s.falseCellsCount > 0 ? 'var(--warning)' : 'var(--success)',
                            fontWeight: 700,
                          }}
                        >
                          {s.falseCellsCount.toLocaleString()}
                        </td>
                      </tr>
                    );
                  })}
                  <tr className="total-row">
                    <td>TOTAL</td>
                    <td className="num">{result.totalSqsRows.toLocaleString()}</td>
                    <td className="num">{result.totalRezoRows.toLocaleString()}</td>
                    <td className="num">
                      {result.totalSqsRows - result.totalRezoRows > 0
                        ? `+${result.totalSqsRows - result.totalRezoRows}`
                        : result.totalSqsRows - result.totalRezoRows}
                    </td>
                    <td className="num">{result.totalFound.toLocaleString()}</td>
                    <td className="num">{result.totalNotFound.toLocaleString()}</td>
                    <td className="num">{result.totalMatchedRows.toLocaleString()}</td>
                    <td className="num">{result.totalMismatchRows.toLocaleString()}</td>
                    <td className="num">
                      {CHANNELS.reduce((a, c) => a + result.channels[c].col1FalseCount, 0).toLocaleString()}
                    </td>
                    <td className="num">
                      {CHANNELS.reduce((a, c) => a + result.channels[c].col2FalseCount, 0).toLocaleString()}
                    </td>
                    <td className="num">{result.totalFalseCells.toLocaleString()}</td>
                  </tr>
                </tbody>
              </table>
            </div>
          </div>

          {/* Sample Month Wise According to Channel */}
          <div className="card">
            <div className="card-header">
              <div>
                <h2>Sample Month Wise Count (According to Channel)</h2>
                <p>
                  SQS &amp; Rezo total counts and reconciliation breakdown by Sample Month for each
                  channel
                </p>
              </div>
              <div className="tabs">
                {(['ALL', ...CHANNELS] as const).map((ch) => (
                  <button
                    key={ch}
                    type="button"
                    className={`tab-btn ${monthChannelFilter === ch ? 'active' : ''}`}
                    onClick={() => setMonthChannelFilter(ch)}
                  >
                    {ch === 'ALL' ? 'All Channels' : ch}
                  </button>
                ))}
              </div>
            </div>
            <div className="table-wrap">
              <table>
                <thead>
                  <tr>
                    <th>Channel</th>
                    <th>Sample Month</th>
                    <th className="num">SQS Count</th>
                    <th className="num">Rezo Count</th>
                    <th className="num">Diff (SQS - Rezo)</th>
                    <th className="num">Matched Rows</th>
                    <th className="num">Not Found (#N/A)</th>
                    <th className="num">Mismatch Rows</th>
                    <th className="num">FALSE Cells</th>
                  </tr>
                </thead>
                <tbody>
                  {sampleMonthRows.map((row) => (
                    <tr key={`${row.channel}-${row.sampleMonth}`}>
                      <td>
                        <span className={`pill ${row.channel.toLowerCase()}`}>{row.channel}</span>
                      </td>
                      <td style={{ fontWeight: 600 }}>{row.sampleMonth}</td>
                      <td className="num">{row.sqsCount.toLocaleString()}</td>
                      <td className="num">{row.rezoCount.toLocaleString()}</td>
                      <td
                        className="num"
                        style={{
                          color: row.difference === 0 ? 'var(--text-muted)' : 'var(--indigo)',
                          fontWeight: 600,
                        }}
                      >
                        {row.difference > 0 ? `+${row.difference}` : row.difference}
                      </td>
                      <td className="num" style={{ color: 'var(--success)' }}>
                        {row.matchedCount.toLocaleString()}
                      </td>
                      <td
                        className="num"
                        style={{
                          color: row.notFoundCount > 0 ? 'var(--danger)' : 'var(--text-muted)',
                        }}
                      >
                        {row.notFoundCount.toLocaleString()}
                      </td>
                      <td
                        className="num"
                        style={{
                          color: row.mismatchRowsCount > 0 ? 'var(--warning)' : 'var(--text-muted)',
                        }}
                      >
                        {row.mismatchRowsCount.toLocaleString()}
                      </td>
                      <td className="num">{row.falseCellsCount.toLocaleString()}</td>
                    </tr>
                  ))}
                  <tr className="total-row">
                    <td colSpan={2}>
                      TOTAL ({monthChannelFilter === 'ALL' ? 'All Channels' : monthChannelFilter})
                    </td>
                    <td className="num">{sampleMonthTotals.sqsCount.toLocaleString()}</td>
                    <td className="num">{sampleMonthTotals.rezoCount.toLocaleString()}</td>
                    <td className="num">
                      {sampleMonthTotals.difference > 0
                        ? `+${sampleMonthTotals.difference}`
                        : sampleMonthTotals.difference}
                    </td>
                    <td className="num">{sampleMonthTotals.matchedCount.toLocaleString()}</td>
                    <td className="num">{sampleMonthTotals.notFoundCount.toLocaleString()}</td>
                    <td className="num">{sampleMonthTotals.mismatchRowsCount.toLocaleString()}</td>
                    <td className="num">{sampleMonthTotals.falseCellsCount.toLocaleString()}</td>
                  </tr>
                </tbody>
              </table>
            </div>
          </div>
        </>
      )}
        </>
      )}
    </div>
  );
}
