import { useEffect, useState } from "react";
import { getWorkbookInfo, getSelectedRange, extractWorkbookSnapshot } from "./excel";
import { checkBackendHealth, sendSelectionToBackend, profileWorkbook } from "./api";

export default function App() {
  const [backendStatus, setBackendStatus] = useState("checking");
  const [workbookInfo, setWorkbookInfo] = useState(null);
  const [profile, setProfile] = useState(null);
  const [loadingProfile, setLoadingProfile] = useState(false);
  const [selection, setSelection] = useState(null);
  const [backendReply, setBackendReply] = useState(null);
  const [error, setError] = useState("");

  async function refreshConnection() {
    try {
      setBackendStatus("checking");
      await checkBackendHealth();
      setBackendStatus("connected");
    } catch {
      setBackendStatus("disconnected");
    }
  }

  async function refreshWorkbook() {
    try {
      setError("");
      const info = await getWorkbookInfo();
      setWorkbookInfo(info);
    } catch (err) {
      setError(`Excel error: ${err.message}`);
    }
  }

  async function handleProfileWorkbook() {
    try {
      setError("");
      setLoadingProfile(true);
      const snapshot = await extractWorkbookSnapshot();
      const result = await profileWorkbook(snapshot);
      setProfile(result);
    } catch (err) {
      setError(`Profile error: ${err.message}`);
    } finally {
      setLoadingProfile(false);
    }
  }

  async function handleReadSelection() {
    try {
      setError("");
      const range = await getSelectedRange();
      setSelection(range);
      setBackendReply(null);
    } catch (err) {
      setError(`Selection error: ${err.message}`);
    }
  }

  async function handleSendToBackend() {
    if (!workbookInfo || !selection) return;
    try {
      setError("");
      const reply = await sendSelectionToBackend({
        workbook_name: workbookInfo.workbookName,
        active_sheet: workbookInfo.activeSheet,
        sheet_names: workbookInfo.sheetNames,
        address: selection.address,
        values: selection.values,
      });
      setBackendReply(reply);
    } catch (err) {
      setError(`API error: ${err.message}`);
    }
  }

  useEffect(() => {
    refreshConnection();
    refreshWorkbook();
  }, []);

  return (
    <div className="pane">
      <header className="header">
        <div>
          <h1>Tessera</h1>
          <span className="subtitle">Phase 2 · Workbook Intelligence</span>
        </div>
        <button className={`badge ${backendStatus}`} onClick={refreshConnection}>
          {backendStatus}
        </button>
      </header>

      {error && <div className="error">{error}</div>}

      <section className="card">
        <div className="card-header">
          <h2>Workbook</h2>
          <button onClick={refreshWorkbook}>Refresh</button>
        </div>
        {workbookInfo ? (
          <div className="info">
            <p><strong>File:</strong> {workbookInfo.workbookName}</p>
            <p><strong>Sheets ({workbookInfo.sheetNames.length}):</strong> {workbookInfo.sheetNames.join(", ")}</p>
          </div>
        ) : (
          <p className="muted">Open inside Excel to inspect workbook.</p>
        )}
        <button
          className="primary"
          onClick={handleProfileWorkbook}
          disabled={backendStatus !== "connected" || loadingProfile}
        >
          {loadingProfile ? "Profiling Workbook..." : "Inspect Entire Workbook"}
        </button>
      </section>

      {profile && (
        <section className="card">
          <div className="card-header">
            <h2>Workbook Insights</h2>
            <span className="muted">{profile.sheet_count} sheets</span>
          </div>

          {profile.relationships.length > 0 && (
            <div className="rel-box">
              <strong>Potential Relationships:</strong>
              {profile.relationships.map((r, i) => (
                <div key={i} className="rel-item">
                  {r.left} ↔ {r.right} ({r.matching_values} matches · {r.confidence})
                </div>
              ))}
            </div>
          )}

          {profile.sheets.map((sheet) => (
            <div key={sheet.name} className="sheet-block">
              <div className="sheet-title">
                <strong>{sheet.name}</strong>
                <span>{sheet.is_empty ? "Empty" : `${sheet.rows} rows × ${sheet.columns} cols`}</span>
              </div>

              {!sheet.is_empty && (
                <>
                  <div className="quality-row">
                    <span>Missing: {sheet.quality.missing_values}</span>
                    <span>Duplicates: {sheet.quality.duplicate_rows}</span>
                    <span>Formulas: {sheet.quality.formula_cells}</span>
                  </div>
                  <div className="col-list">
                    {sheet.column_profiles.map((col) => (
                      <div key={col.name} className="col-item">
                        <span>{col.name}</span>
                        <span className={`pill ${col.type}`}>{col.type}</span>
                      </div>
                    ))}
                  </div>
                </>
              )}
            </div>
          ))}
        </section>
      )}

      <section className="card">
        <div className="card-header">
          <h2>Selected Range</h2>
          <button onClick={handleReadSelection}>Read Selection</button>
        </div>
        {selection ? (
          <>
            <p className="info">
              <strong>{selection.address}</strong> ({selection.rowCount} × {selection.columnCount})
            </p>
            <pre className="preview">{JSON.stringify(selection.values, null, 2)}</pre>
            <button
              className="primary"
              onClick={handleSendToBackend}
              disabled={backendStatus !== "connected"}
            >
              Send Selection to Backend
            </button>
          </>
        ) : (
          <p className="muted">Select cells in Excel, then click Read Selection.</p>
        )}
        {backendReply && (
          <div className="reply">
            <strong>FastAPI Response:</strong>
            <pre className="preview">{JSON.stringify(backendReply, null, 2)}</pre>
          </div>
        )}
      </section>

      <footer className="chat-box">
        <input type="text" disabled placeholder="AI instructions unlock in Phase 4..." />
      </footer>
    </div>
  );
}