import { useEffect, useState } from "react";
import { getWorkbookInfo, extractWorkbookSnapshot } from "./excel";
import { checkBackendHealth, profileWorkbook, validateOperations } from "./api";
import { runOperations } from "./operations";

const PRESETS = {
  dedupe: [
    {
      operation: "remove_duplicates",
      parameters: { sheet: "Employees" },
    },
  ],
  filterD1: [
    {
      operation: "filter_rows",
      parameters: {
        sheet: "Employees",
        column: "department_id",
        operator: "equals",
        value: "D1",
        target_sheet: "Dept_D1",
      },
    },
  ],
  deptSummary: [
    {
      operation: "group_summary",
      parameters: {
        sheet: "Employees",
        group_by: "department_id",
        value_column: "salary",
        agg: "average",
        target_sheet: "Salary_Summary",
      },
    },
    {
      operation: "sort_range",
      parameters: {
        sheet: "Salary_Summary",
        column: "average_salary",
        ascending: false,
      },
    },
  ],
};

export default function App() {
  const [tab, setTab] = useState("insights");
  const [backendStatus, setBackendStatus] = useState("checking");
  const [workbookInfo, setWorkbookInfo] = useState(null);
  const [profile, setProfile] = useState(null);
  const [loadingProfile, setLoadingProfile] = useState(false);

  const [opsJson, setOpsJson] = useState(JSON.stringify(PRESETS.deptSummary, null, 2));
  const [opResults, setOpResults] = useState(null);
  const [runningOps, setRunningOps] = useState(false);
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

  async function handleValidateAndRun() {
    try {
      setError("");
      setOpResults(null);
      setRunningOps(true);

      const parsed = JSON.parse(opsJson);
      const validation = await validateOperations(parsed, profile);

      if (!validation.valid) {
        setError(`Validation failed:\n${validation.errors.join("\n")}`);
        return;
      }

      const results = await runOperations(validation.operations);
      setOpResults(results);
      await refreshWorkbook();
    } catch (err) {
      setError(`Operation error: ${err.message}`);
    } finally {
      setRunningOps(false);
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
          <span className="subtitle">Phase 3 · Operation Engine</span>
        </div>
        <button className={`badge ${backendStatus}`} onClick={refreshConnection}>
          {backendStatus}
        </button>
      </header>

      <nav className="tabs">
        <button className={tab === "insights" ? "active" : ""} onClick={() => setTab("insights")}>
          Insights
        </button>
        <button className={tab === "operations" ? "active" : ""} onClick={() => setTab("operations")}>
          Operations
        </button>
      </nav>

      {error && <div className="error">{error}</div>}

      {tab === "insights" && (
        <>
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
        </>
      )}

      {tab === "operations" && (
        <section className="card">
          <div className="card-header">
            <h2>Operation Tester</h2>
          </div>

          <div className="preset-row">
            <button onClick={() => setOpsJson(JSON.stringify(PRESETS.dedupe, null, 2))}>
              Dedupe Employees
            </button>
            <button onClick={() => setOpsJson(JSON.stringify(PRESETS.filterD1, null, 2))}>
              Filter D1
            </button>
            <button onClick={() => setOpsJson(JSON.stringify(PRESETS.deptSummary, null, 2))}>
              Dept Summary + Sort
            </button>
          </div>

          <textarea
            className="json-editor"
            rows={11}
            value={opsJson}
            onChange={(e) => setOpsJson(e.target.value)}
          />

          <button
            className="primary"
            onClick={handleValidateAndRun}
            disabled={backendStatus !== "connected" || runningOps}
          >
            {runningOps ? "Running..." : "Validate & Execute"}
          </button>

          {opResults && (
            <div className="reply">
              <strong>Execution Results:</strong>
              {opResults.map((r) => (
                <div key={r.step} className={`step-result ${r.success ? "ok" : "fail"}`}>
                  <strong>Step {r.step} ({r.operation}):</strong> {r.message}
                </div>
              ))}
            </div>
          )}
        </section>
      )}

      <footer className="chat-box">
        <input type="text" disabled placeholder="AI instructions unlock in Phase 4..." />
      </footer>
    </div>
  );
}