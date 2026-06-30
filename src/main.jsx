import React, { useMemo, useRef, useState } from "react";
import { createRoot } from "react-dom/client";
import "./styles.css";

const stages = [
  { id: "scan", label: "Mailbox scan", detail: "Checking unread inbox mail" },
  { id: "trigger", label: "Workflow trigger", detail: "Starting one run per mail" },
  { id: "poll", label: "Execution polling", detail: "Tracking Zentis workflow status" },
  { id: "complete", label: "Agent output", detail: "Collecting final AI responses" },
];

const finalStatuses = new Set(["completed", "failed", "cancelled", "error"]);

function App() {
  const [phase, setPhase] = useState("idle");
  const [mailCount, setMailCount] = useState(0);
  const [runResponses, setRunResponses] = useState([]);
  const [statusData, setStatusData] = useState({ runs: [] });
  const [activeResultKey, setActiveResultKey] = useState("");
  const [activity, setActivity] = useState([
    { time: "Ready", text: "Mailbox processor is ready to scan unread mail." },
  ]);
  const [errorMessage, setErrorMessage] = useState("");
  const statusTimer = useRef(null);

  const runs = statusData.runs || [];
  const totalRuns = Math.max(runResponses.length, runs.length);
  const completedRuns = runs.filter((run) => finalStatuses.has(run.status)).length;
  const failedRuns = runs.filter((run) => ["failed", "cancelled", "error"].includes(run.status)).length;
  const averageNodeProgress = getAverageNodeProgress(runs);
  const overallProgress = getOverallProgress(phase, mailCount, totalRuns, completedRuns, averageNodeProgress);
  const resultTabs = useMemo(() => collectAgentResults(runs), [runs]);
  const activeResult = resultTabs.find((result) => result.key === activeResultKey) || resultTabs[0];

  function logActivity(text) {
    setActivity((current) => [
      { time: new Date().toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" }), text },
      ...current.slice(0, 8),
    ]);
  }

  async function processUnreadMail() {
    clearInterval(statusTimer.current);
    setErrorMessage("");
    setRunResponses([]);
    setStatusData({ runs: [] });
    setActiveResultKey("");
    setMailCount(0);

    try {
      setPhase("scan");
      logActivity("Scanning inbox for unread mail.");
      const mails = await fetchUnreadMessages();
      setMailCount(mails.length);
      logActivity(`${mails.length} unread email${mails.length === 1 ? "" : "s"} found.`);

      if (mails.length === 0) {
        setPhase("complete");
        logActivity("No unread mail found. Nothing was sent to the workflow.");
        return;
      }

      setPhase("trigger");
      logActivity("Starting workflow runs.");
      const response = await triggerWorkflow(mails);

      setRunResponses([response]);

      const runIds = [getRunId(response)].filter(Boolean);
      logActivity(`${runIds.length} workflow run${runIds.length === 1 ? "" : "s"} queued.`);

      if (runIds.length === 0) {
        throw new Error("Workflow run request succeeded, but no run IDs were returned.");
      }

      setPhase("poll");
      await pollUntilFinished(runIds);
    } catch (error) {
      clearInterval(statusTimer.current);
      setErrorMessage(error.message);
      setPhase("error");
      logActivity(error.message);
    }
  }

  async function fetchUnreadMessages() {
    const response = await fetch("/api/mail/unread");

    if (!response.ok) {
      throw new Error(await getErrorMessage(response, "Unread mail request failed"));
    }

    const data = await response.json();
    return data.value || [];
  }

  // async function triggerWorkflow(mail) {
  //   const response = await fetch("/api/workflow/run", {
  //     method: "POST",
  //     headers: { "Content-Type": "application/json" },
  //     body: JSON.stringify({ mail }),
  //   });

  //   if (!response.ok) {
  //     throw new Error(await getErrorMessage(response, "Workflow run request failed"));
  //   }

  //   return response.json();
  // }

  async function triggerWorkflow(mails) {
    const payload = {
      batch_config: {
        source_type: "manual",
        base_url: "",
        endpoint: "",
        query: "",
        response_path: "results",
        database: "",
        collection: "",
        mongo_filter: "",
        record_limit: 0,
        headers: [],
        manual_data: mails,
      },
      input_data: null,
    };

    const response = await fetch("https://dev-v2.zentis.ai/api/workflows/f3a5cafb-b9dc-4216-adcc-a0c0694a3dd6/run", {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
      },
      body: JSON.stringify(payload),
    });

    if (!response.ok) {
      throw new Error(
        await getErrorMessage(response, "Workflow run request failed")
      );
    }

    return response.json();
  }

  async function pollUntilFinished(runIds) {
    await pollWorkflowStatus(runIds);
    statusTimer.current = setInterval(() => {
      pollWorkflowStatus(runIds).catch((error) => {
        clearInterval(statusTimer.current);
        setErrorMessage(error.message);
        setPhase("error");
        logActivity(error.message);
      });
    }, 4000);
  }

  async function pollWorkflowStatus(runIds) {
    const response = await fetch(`/api/workflow/status?run_ids=${encodeURIComponent(runIds.join(","))}`);

    if (!response.ok) {
      throw new Error(await getErrorMessage(response, "Workflow status request failed"));
    }

    const data = await response.json();
    setStatusData(data);
    const polledRuns = data.runs || [];
    const finished = polledRuns.length > 0 && polledRuns.every((run) => finalStatuses.has(run.status));

    if (finished) {
      clearInterval(statusTimer.current);
      setPhase("complete");
      logActivity("Workflow processing completed.");
    }
  }

  const isBusy = ["scan", "trigger", "poll"].includes(phase);

  return (
    <main className="shell">
      <section className="hero-band">
        <div className="hero-copy-block">
          <p className="eyebrow">Microsoft Graph to Zentis workflow</p>
          <h1>Reactive Work Quotation Generation</h1>
          <p className="hero-copy">
            One click scans the mailbox, starts workflow runs for every unread email, and follows execution through
            final AI-agent output.
          </p>
        </div>
        <FlowAnimation phase={phase} />
      </section>

      <section className="command-panel">
        <div>
          <p className="eyebrow dark">Run control</p>
          <h2>Process unread inbox mail</h2>
          <p className="muted">
            Credentials and mailbox settings are loaded from the app environment. No mail content is shown on this
            screen.
          </p>
        </div>
        <button className="primary-button run-button" disabled={isBusy} onClick={processUnreadMail}>
          {isBusy ? "Processing..." : "Start processing"}
        </button>
      </section>

      <section className="metrics-grid">
        <Metric label="Unread emails found" value={mailCount} />
        <Metric label="Workflow runs" value={totalRuns} />
        <Metric label="Completed runs" value={completedRuns} />
        <Metric label="Exceptions" value={failedRuns} tone={failedRuns ? "danger" : "normal"} />
      </section>

      <section className="stage-panel">
        <div className="section-heading">
          <div>
            <h2>Processing stages</h2>
            <p className="muted">Current status: {statusLabel(phase)}</p>
          </div>
          <strong className="progress-number">{overallProgress}%</strong>
        </div>
        <div className="progress-track">
          <span style={{ width: `${overallProgress}%` }} />
        </div>
        <div className="stage-grid">
          {stages.map((stage, index) => (
            <StageCard key={stage.id} stage={stage} index={index} phase={phase} />
          ))}
        </div>
        {errorMessage && <div className="error-banner">{errorMessage}</div>}
      </section>

      <section className="workspace-grid">
        {/* <section className="runs-panel">
          <div className="section-heading">
            <div>
              <h2>Workflow runs</h2>
              <p className="muted">Run IDs and execution status only.</p>
            </div>
          </div>
          <div className="run-list">
            {(runs.length ? runs : runResponses).map((run, index) => (
              <RunCard key={run.workflow_run_id || run.run_id || index} run={run} index={index} />
            ))}
            {!runs.length && !runResponses.length && <EmptyState text="No workflow runs have started yet." />}
          </div>
        </section> */}

        <section className="results-panel">
          <div className="section-heading">
            <div>
              <h2>AI agent responses</h2>
              <p className="muted">Final outputs appear as soon as each workflow returns them.</p>
            </div>
          </div>
          <div className="agent-tabs">
            {resultTabs.map((result) => (
              <button
                className={result.key === activeResult?.key ? "active" : ""}
                key={result.key}
                onClick={() => setActiveResultKey(result.key)}
              >
                {result.label}
              </button>
            ))}
          </div>
          <div className="agent-output">
            {activeResult ? <JsonView data={activeResult.output} /> : <EmptyState text="Waiting for AI agent output." />}
          </div>
        </section>

        <aside className="activity-panel">
          <div className="section-heading">
            <div>
              <h2>Activity</h2>
              <p className="muted">Live processing events.</p>
            </div>
          </div>
          <div className="activity-list">
            {activity.map((item, index) => (
              <div className="activity-item" key={`${item.time}-${index}`}>
                <span>{item.time}</span>
                <p>{item.text}</p>
              </div>
            ))}
          </div>
        </aside>
      </section>
    </main>
  );
}

function FlowAnimation({ phase }) {
  return (
    <div className={`flow-animation ${phase}`} aria-label="mail workflow animation">
      <div className="flow-line" />
      <span className="flow-node mail">Mail</span>
      <span className="flow-node workflow">Run</span>
      <span className="flow-node ai">AI</span>
      <span className="moving-signal" />
    </div>
  );
}

function StageCard({ stage, index, phase }) {
  const currentIndex = stages.findIndex((item) => item.id === phase);
  const isComplete = phase === "complete" || currentIndex > index;
  const isActive = currentIndex === index;

  return (
    <div className={`stage-card ${isComplete ? "complete" : ""} ${isActive ? "active" : ""}`}>
      <span>{String(index + 1).padStart(2, "0")}</span>
      <strong>{stage.label}</strong>
      <p>{stage.detail}</p>
    </div>
  );
}

function RunCard({ run, index }) {
  const runId = getRunId(run) || "queued";
  const status = run.status || "queued";
  const nodeProgress = getNodeProgress(run.nodes || []);

  return (
    <div className="run-card">
      <div>
        <span>Mail job {index + 1}</span>
        <strong>{runId}</strong>
      </div>
      <div className="run-status">
        <span className={`status-pill ${status}`}>{status}</span>
        {run.nodes && <small>{nodeProgress}% nodes</small>}
      </div>
    </div>
  );
}

function Metric({ label, value, tone = "normal" }) {
  return (
    <div className={`metric ${tone}`}>
      <span>{label}</span>
      <strong>{value}</strong>
    </div>
  );
}

function EmptyState({ text }) {
  return <div className="empty-state">{text}</div>;
}

function JsonView({ data }) {
  return <pre>{JSON.stringify(data, null, 2)}</pre>;
}

function getRunId(run) {
  return run?.first_batch_run_ids || run?.run_id || run?.id || run?.batch_id || "";
}

async function getErrorMessage(response, fallback) {
  const text = await response.text();
  if (!text) return `${fallback}: ${response.status}`;

  try {
    const data = JSON.parse(text);
    const message = data.error?.message || data.message || data.detail || text;
    return `${fallback}: ${response.status} - ${message}`;
  } catch {
    return `${fallback}: ${response.status} - ${text}`;
  }
}

function collectAgentResults(runs) {
  return runs.flatMap((run, runIndex) =>
    (run.nodes || [])
      .filter((node) => node.node_type === "ai_agent")
      .map((node) => ({
        key: `${run.workflow_run_id}-${node.id}`,
        label: `Run ${runIndex + 1} - ${node.label}`,
        output: node.output_data || { status: node.status || "waiting for output" },
      })),
  );
}

function getAverageNodeProgress(runs) {
  if (!runs.length) return 0;
  const total = runs.reduce((sum, run) => sum + getNodeProgress(run.nodes || []), 0);
  return Math.round(total / runs.length);
}

function getNodeProgress(nodes) {
  if (!nodes.length) return 0;
  return Math.round((nodes.filter((node) => node.status === "completed").length / nodes.length) * 100);
}

function getOverallProgress(phase, mailCount, totalRuns, completedRuns, nodeProgress) {
  if (phase === "idle") return 0;
  if (phase === "scan") return 18;
  if (phase === "trigger") return mailCount ? 40 : 32;
  if (phase === "poll") {
    const runCompletion = totalRuns ? (completedRuns / totalRuns) * 30 : 0;
    return Math.min(92, Math.round(52 + runCompletion + nodeProgress * 0.1));
  }
  if (phase === "complete") return 100;
  if (phase === "error") return Math.max(8, Math.min(95, nodeProgress));
  return 0;
}

function statusLabel(phase) {
  const labels = {
    idle: "Ready",
    scan: "Scanning unread mailbox",
    trigger: "Starting workflow runs",
    poll: "Polling workflow execution",
    complete: "Completed",
    error: "Needs attention",
  };
  return labels[phase] || phase;
}

createRoot(document.getElementById("root")).render(<App />);
