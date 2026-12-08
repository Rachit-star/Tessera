import { useEffect, useState } from "react";
import { getWorkbookInfo, getSelectedRange } from "./excel";
import { checkBackendHealth, sendSelectionToBackend } from "./api";

export default function App() {
  const [backendStatus, setBackendStatus] = useState("checking");
  const [workbookInfo, setWorkbookInfo] = useState(null);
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
          <h1>GridPilot</h1>
          <span className="subtitle">Phase 1 · Foundation</span>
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
            <p><strong>Active Sheet:</strong> {workbookInfo.activeSheet}</p>
            <p><strong>Sheets ({workbookInfo.sheetNames.length}):</strong> {workbookInfo.sheetNames.join(", ")}</p>
          </div>
        ) : (
          <p className="muted">Open inside Excel to inspect workbook.</p>
        )}
      </section>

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
        <input
          type="text"
          disabled
          placeholder="AI instructions unlock in Phase 4..."
        />
      </footer>
    </div>
  );
}