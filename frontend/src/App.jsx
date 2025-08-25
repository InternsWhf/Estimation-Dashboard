import { useEffect, useState } from "react";
import { getOptions, calc } from "./api";
import "./styles.css";

export default function App() {
  const [opts, setOpts] = useState({
    currencies: [],
    forging_units: [],
    job_complexities: [],
    rm_grades: [],
    rm_types: [],
    ht_processes: [],
  });

  const [form, setForm] = useState({
    net_wt: "",
    cut_wt: "",
    section: "",
    currency: "",
    forging_unit: "",
    job_complexity: "",
    rm_grade: "",
    rm_type: "",
    ht_process: "",
  });

  const [busy, setBusy] = useState(false);
  const [err, setErr] = useState("");
  const [logs, setLogs] = useState("");
  const [results, setResults] = useState(null);

  useEffect(() => {
    (async () => {
      try {
        const data = await getOptions();
        setOpts({
          currencies: data.currencies,
          forging_units: data.forging_units,
          job_complexities: data.job_complexities,
          rm_grades: data.rm_grades,
          rm_types: data.rm_types,
          ht_processes: data.ht_processes,
        });
        setForm((f) => ({
          ...f,
          currency: data.currencies?.[0] || "",
          forging_unit: data.forging_units?.[0] || "",
          job_complexity: data.job_complexities?.[0] || "",
          rm_grade: data.rm_grades?.[0] || "",
          rm_type: data.rm_types?.[0] || "",
          ht_process: data.ht_processes?.[0] || "",
        }));
      } catch (e) {
        setErr(String(e.message || e));
      }
    })();
  }, []);

  const onChange = (e) => {
    const { name, value } = e.target;
    setForm((f) => ({ ...f, [name]: value }));
  };

  const onSubmit = async (e) => {
    e.preventDefault();
    setErr("");
    setBusy(true);
    setLogs("");
    setResults(null);
    try {
      ["net_wt", "cut_wt", "section"].forEach((k) => {
        if (!form[k]) throw new Error(`Missing: ${k}`);
      });
      const payload = {
        net_wt: Number(form.net_wt),
        cut_wt: Number(form.cut_wt),
        section: Number(form.section),
        currency: form.currency,
        forging_unit: form.forging_unit,
        job_complexity: form.job_complexity,
        rm_grade: form.rm_grade,
        rm_type: form.rm_type,
        ht_process: form.ht_process,
      };
      const data = await calc(payload);
      setLogs(data.logs || "");
      setResults(data.results || null);
    } catch (e) {
      setErr(String(e.message || e));
    } finally {
      setBusy(false);
    }
  };

  return (
    <div className="container">
      <header>
        <h1>WHF Comprehensive Cost Estimator</h1>
        <p className="subtitle">Enter the key inputs; RM/HT rates are auto-picked from the workbook.</p>
      </header>

      <form className="card" onSubmit={onSubmit}>
        <div className="grid">
          <div className="field">
            <label>Net Weight (kg)</label>
            <input
              name="net_wt"
              type="number"
              step="0.001"
              placeholder="e.g. 10"
              value={form.net_wt}
              onChange={onChange}
              required
            />
          </div>

          <div className="field">
            <label>Cut Weight (kg)</label>
            <input
              name="cut_wt"
              type="number"
              step="0.001"
              placeholder="e.g. 13"
              value={form.cut_wt}
              onChange={onChange}
              required
            />
          </div>

          <div className="field">
            <label>Section</label>
            <input
              name="section"
              type="number"
              step="0.01"
              placeholder="e.g. 100"
              value={form.section}
              onChange={onChange}
              required
            />
          </div>

          <div className="field">
            <label>Currency</label>
            <select name="currency" value={form.currency} onChange={onChange} required>
              {opts.currencies.map((c) => (
                <option key={c} value={c}>{c}</option>
              ))}
            </select>
          </div>

          <div className="field">
            <label>Forging Unit</label>
            <select name="forging_unit" value={form.forging_unit} onChange={onChange} required>
              {opts.forging_units.map((u) => (
                <option key={u} value={u}>{u}</option>
              ))}
            </select>
          </div>

          <div className="field">
            <label>Job Complexity</label>
            <select name="job_complexity" value={form.job_complexity} onChange={onChange} required>
              {opts.job_complexities.map((j) => (
                <option key={j} value={j}>{j}</option>
              ))}
            </select>
          </div>

          <div className="field">
            <label>RM Grade</label>
            <select name="rm_grade" value={form.rm_grade} onChange={onChange} required>
              {opts.rm_grades.map((g) => (
                <option key={g} value={g}>{g}</option>
              ))}
            </select>
          </div>

          <div className="field">
            <label>RM Type</label>
            <select name="rm_type" value={form.rm_type} onChange={onChange} required>
              {opts.rm_types.map((t) => (
                <option key={t} value={t}>{t}</option>
              ))}
            </select>
          </div>

          <div className="field">
            <label>HT Process</label>
            <select name="ht_process" value={form.ht_process} onChange={onChange} required>
              {opts.ht_processes.map((h) => (
                <option key={h} value={h}>{h}</option>
              ))}
            </select>
          </div>
        </div>

        <div className="actions">
          <button type="submit" disabled={busy}>{busy ? "Calculating..." : "Calculate"}</button>
          <button type="button" className="ghost" disabled>Upload (removed)</button>
        </div>
      </form>

      {err && <div className="card"><strong>Error:</strong> {err}</div>}

      <div className="cols">
        <div className="card">
          <h3>Terminal</h3>
          <div className="terminal">{logs || "Output will appear here..."}</div>
        </div>

        <div className="card">
          <h3>Results</h3>
          {results ? (
            <div className="table-scroll">
              <table>
                <thead>
                  <tr><th>Metric</th><th>Value</th></tr>
                </thead>
                <tbody>
                  {Object.entries(results).map(([k, v]) => {
                    if (k === "_inputs") return null;
                    return (
                      <tr key={k}>
                        <th>{k}</th>
                        <td>{typeof v === "object" ? JSON.stringify(v) : String(v)}</td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          ) : (
            <p className="muted">Run a calculation to see results.</p>
          )}
        </div>
      </div>

      <footer className="muted">Rates are auto-picked from <code>master_rates.xlsx</code> (fallback: legacy sheets in input_data.xlsx)</footer>
    </div>
  );
}
