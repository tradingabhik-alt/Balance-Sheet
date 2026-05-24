import React, { useState, useEffect, useCallback } from "react";
import "@/App.css";
import axios from "axios";
import { Toaster, toast } from "sonner";
import { Brain, Lightning, ShieldCheck, FileXls, ArrowsLeftRight, ListMagnifyingGlass, Sparkle } from "@phosphor-icons/react";

import FileUploader from "./FileUploader";
import MatchPreview from "./MatchPreview";
import JobResult from "./JobResult";
import { Button } from "./components/ui/button";
import { Badge } from "./components/ui/badge";

const BACKEND_URL = process.env.REACT_APP_BACKEND_URL;
const API = `${BACKEND_URL}/api`;

const ACCEPT = {
  "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": [".xlsx"],
  "application/vnd.ms-excel": [".xls"],
  "application/pdf": [".pdf"],
};

export default function App() {
  const [files, setFiles] = useState({ prev_bs: [], prev_tb: [], curr_tb: [] });
  const [matches, setMatches] = useState([]);
  const [matching, setMatching] = useState(false);
  const [processing, setProcessing] = useState(false);
  const [processingAll, setProcessingAll] = useState(false);
  const [bulkResults, setBulkResults] = useState(null);
  const [activeJob, setActiveJob] = useState(null);
  const [recentJobs, setRecentJobs] = useState([]);

  // Initial load
  useEffect(() => {
    fetchRecentJobs();
  }, []);

  const fetchRecentJobs = async () => {
    try {
      const { data } = await axios.get(`${API}/jobs`);
      setRecentJobs(data.jobs || []);
    } catch (e) {
      console.error(e);
    }
  };

  const handleUpload = useCallback(async (kind, accepted) => {
    const formData = new FormData();
    accepted.forEach((f) => formData.append("files", f));
    try {
      const { data } = await axios.post(`${API}/upload?kind=${kind}`, formData, {
        headers: { "Content-Type": "multipart/form-data" },
      });
      setFiles((prev) => ({ ...prev, [kind]: [...prev[kind], ...data.uploaded] }));
      toast.success(`Uploaded ${data.uploaded.length} file(s)`);
      setMatches([]); // reset matches when new files uploaded
    } catch (e) {
      toast.error("Upload failed: " + (e.response?.data?.detail || e.message));
    }
  }, []);

  const handleRemove = async (fileId) => {
    try {
      await axios.delete(`${API}/files/${fileId}`);
      setFiles((prev) => ({
        prev_bs: prev.prev_bs.filter((f) => f.file_id !== fileId),
        prev_tb: prev.prev_tb.filter((f) => f.file_id !== fileId),
        curr_tb: prev.curr_tb.filter((f) => f.file_id !== fileId),
      }));
      setMatches([]);
    } catch (e) {
      toast.error("Delete failed");
    }
  };

  const handleAutoMatch = async () => {
    if (files.prev_bs.length === 0 || files.curr_tb.length === 0) {
      toast.error("Need at least one Previous BS and one Current TB");
      return;
    }
    setMatching(true);
    try {
      const payload = {
        prev_bs_ids: files.prev_bs.map((f) => f.file_id),
        prev_tb_ids: files.prev_tb.map((f) => f.file_id),
        curr_tb_ids: files.curr_tb.map((f) => f.file_id),
      };
      const { data } = await axios.post(`${API}/match-files`, payload);
      setMatches(data.matches || []);
      toast.success(`Found ${data.matches.length} client matches`);
    } catch (e) {
      toast.error("Matching failed: " + (e.response?.data?.detail || e.message));
    } finally {
      setMatching(false);
    }
  };

  const handleProcess = async (match) => {
    setProcessing(true);
    setActiveJob(null);
    toast.info("Processing workbook — this may take 30-60 seconds...");
    try {
      const payload = {
        prev_bs_id: match.prev_bs.file_id,
        prev_tb_id: match.prev_tb?.file_id || null,
        curr_tb_id: match.curr_tb.file_id,
        entity_name: match.entity_name,
        use_ai: true,
      };
      const { data } = await axios.post(`${API}/process`, payload);
      // Fetch full job details
      const { data: job } = await axios.get(`${API}/job/${data.job_id}`);
      setActiveJob(job);
      fetchRecentJobs();
      if (job.status === "ok") {
        toast.success("Workbook generated successfully — click Download below");
      } else {
        toast.warning("Workbook generated with warnings — please review and download");
      }
      // Auto-scroll to result
      setTimeout(() => {
        const el = document.querySelector('[data-testid="result-section"]');
        if (el) el.scrollIntoView({ behavior: "smooth", block: "start" });
      }, 300);
    } catch (e) {
      toast.error("Processing failed: " + (e.response?.data?.detail || e.message));
    } finally {
      setProcessing(false);
    }
  };

  const handleProcessAll = async () => {
    const readyMatches = matches.filter((m) => m.prev_bs && m.curr_tb);
    if (readyMatches.length === 0) {
      toast.warning("No fully-matched pairs to process");
      return;
    }
    setProcessingAll(true);
    setBulkResults(null);
    setActiveJob(null);
    toast.info(`Processing ${readyMatches.length} workbooks — please wait...`);
    try {
      const payload = {
        pairs: readyMatches.map((m) => ({
          prev_bs_id: m.prev_bs.file_id,
          curr_tb_id: m.curr_tb.file_id,
          prev_tb_id: m.prev_tb?.file_id || null,
          entity_name: m.entity_name,
        })),
        use_ai: false,
      };
      const { data } = await axios.post(`${API}/process-bulk`, payload, { timeout: 600000 });
      setBulkResults(data);
      fetchRecentJobs();
      const { tallied, failed, total } = data.summary;
      if (failed === 0) {
        toast.success(`All ${total} workbooks tallied successfully`);
      } else {
        toast.warning(`${tallied}/${total} tallied · ${failed} failed — see results below`);
      }
      setTimeout(() => {
        const el = document.querySelector('[data-testid="bulk-result-section"]');
        if (el) el.scrollIntoView({ behavior: "smooth", block: "start" });
      }, 300);
    } catch (e) {
      toast.error("Bulk processing failed: " + (e.response?.data?.detail || e.message));
    } finally {
      setProcessingAll(false);
    }
  };

  const handleBulkDownload = async () => {
    if (!bulkResults || !bulkResults.results) return;
    const jobIds = bulkResults.results.filter((r) => r.job_id).map((r) => r.job_id);
    if (jobIds.length === 0) {
      toast.warning("No completed jobs to download");
      return;
    }
    try {
      toast.info(`Building ZIP of ${jobIds.length} workbooks...`);
      const response = await axios.post(`${API}/bulk-download`, { job_ids: jobIds }, { responseType: "blob" });
      const blob = new Blob([response.data], { type: "application/zip" });
      const url = window.URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = `finauto_bulk_${new Date().toISOString().slice(0, 10)}.zip`;
      document.body.appendChild(a);
      a.click();
      a.remove();
      window.URL.revokeObjectURL(url);
      toast.success(`Downloaded ${jobIds.length} workbooks as ZIP`);
    } catch (e) {
      toast.error("Bulk download failed: " + (e.response?.data?.detail || e.message));
    }
  };

  const handleDownload = (jobId) => {
    window.open(`${API}/job/${jobId}/download`, "_blank");
  };

  const totalFiles = files.prev_bs.length + files.prev_tb.length + files.curr_tb.length;

  return (
    <div className="min-h-screen bg-background">
      <Toaster position="bottom-right" richColors />

      {/* Header */}
      <header className="border-b border-border bg-card" data-testid="app-header">
        <div className="max-w-7xl mx-auto px-6 py-4 flex items-center justify-between">
          <div className="flex items-center gap-3">
            <div className="h-9 w-9 rounded-md bg-primary flex items-center justify-center">
              <Sparkle size={20} weight="fill" className="text-primary-foreground" />
            </div>
            <div>
              <h1 className="font-display text-xl tracking-tight font-medium">FinAuto</h1>
              <p className="text-xs text-muted-foreground -mt-0.5">AI Accounting Automation for CA Firms</p>
            </div>
          </div>
          <div className="flex items-center gap-3">
            <Badge variant="outline" className="hidden md:inline-flex font-mono text-[10px] uppercase tracking-widest">
              v1.0 · OpenAI GPT-5.2
            </Badge>
          </div>
        </div>
      </header>

      <main className="max-w-7xl mx-auto px-6 py-8 space-y-8">
        {/* Hero / How it works */}
        <section className="reveal" data-testid="hero-section">
          <h2 className="font-display text-3xl sm:text-4xl tracking-tight font-medium mb-3">
            Generate current year financials,<br />
            <span className="text-primary">preserving every formula and format.</span>
          </h2>
          <p className="text-base text-muted-foreground max-w-2xl leading-relaxed">
            Upload your previous year audited workbook and current year trial balance.
            We clone the workbook, intelligently map ledgers, and update only the values — keeping formatting, formulas, and schedules intact.
          </p>

          <div className="grid grid-cols-1 md:grid-cols-3 gap-4 mt-6">
            <FeatureCard icon={<FileXls />} title="Workbook Preserved" desc="Original formatting, formulas, charts, schedules retained" />
            <FeatureCard icon={<Brain />} title="AI-Powered Mapping" desc="GPT-5.2 + fuzzy matching for ledger classification" />
            <FeatureCard icon={<ShieldCheck />} title="Validated Output" desc="Assets = Liabilities tally checks before export" />
          </div>
        </section>

        {/* Upload Section */}
        <section className="reveal reveal-delay-1" data-testid="upload-section">
          <div className="flex items-baseline justify-between mb-4">
            <h2 className="font-display text-2xl tracking-tight font-medium">1. Upload Files</h2>
            <span className="text-sm text-muted-foreground">{totalFiles} total file(s)</span>
          </div>
          <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
            <FileUploader
              kind="prev_bs"
              label="Previous Year Balance Sheet"
              accept={ACCEPT}
              files={files.prev_bs}
              onUpload={handleUpload}
              onRemove={handleRemove}
            />
            <FileUploader
              kind="prev_tb"
              label="Previous Year Trial Balance"
              accept={ACCEPT}
              files={files.prev_tb}
              onUpload={handleUpload}
              onRemove={handleRemove}
            />
            <FileUploader
              kind="curr_tb"
              label="Current Year Trial Balance"
              accept={ACCEPT}
              files={files.curr_tb}
              onUpload={handleUpload}
              onRemove={handleRemove}
            />
          </div>
        </section>

        {/* Match Section */}
        <section className="reveal reveal-delay-2" data-testid="match-section">
          <div className="flex items-baseline justify-between mb-4 flex-wrap gap-2">
            <h2 className="font-display text-2xl tracking-tight font-medium">2. Match & Process</h2>
            <div className="flex items-center gap-3">
              {(files.prev_bs.length === 0 || files.curr_tb.length === 0) && (
                <span className="text-xs text-amber-700 bg-amber-50 border border-amber-200 px-2 py-1 rounded" data-testid="match-hint">
                  Upload at least 1 Previous BS and 1 Current TB to enable
                </span>
              )}
              <Button
                onClick={handleAutoMatch}
                disabled={matching || files.prev_bs.length === 0 || files.curr_tb.length === 0}
                className="hover:bg-primary/90"
                data-testid="auto-match-btn"
              >
                <ArrowsLeftRight size={16} className="mr-1.5" />
                {matching ? "Matching..." : "Auto-Match Files"}
              </Button>
            </div>
          </div>

          {matches.length === 0 && (
            <div className="bg-muted/30 border border-dashed border-border rounded-md p-10 text-center" data-testid="empty-match">
              <ListMagnifyingGlass size={36} weight="duotone" className="mx-auto text-muted-foreground mb-3" />
              <p className="text-sm text-muted-foreground">
                {totalFiles === 0
                  ? "Upload files above, then click Auto-Match to detect client groupings."
                  : files.prev_bs.length === 0
                    ? "Upload a Previous Year Balance Sheet workbook to continue."
                    : files.curr_tb.length === 0
                      ? "Upload a Current Year Trial Balance to continue."
                      : "Click Auto-Match to detect client groupings based on entity name."}
              </p>
            </div>
          )}

          <MatchPreview
            matches={matches}
            files={files}
            onConfirm={handleProcess}
            onConfirmAll={handleProcessAll}
            processing={processing}
            processingAll={processingAll}
          />
        </section>

        {/* Bulk result section */}
        {bulkResults && (
          <section className="reveal" data-testid="bulk-result-section">
            <h2 className="font-display text-2xl tracking-tight font-medium mb-4">Bulk Processing Results</h2>
            <div className="bg-card border border-border rounded-md overflow-hidden">
              <div className="px-6 py-4 border-b border-border bg-muted/30 flex items-center gap-6">
                <div>
                  <div className="text-2xl font-display font-semibold text-emerald-600 tabular">{bulkResults.summary.tallied}</div>
                  <div className="text-xs text-muted-foreground uppercase tracking-widest">Tallied</div>
                </div>
                <div>
                  <div className="text-2xl font-display font-semibold text-rose-600 tabular">{bulkResults.summary.failed}</div>
                  <div className="text-xs text-muted-foreground uppercase tracking-widest">Failed</div>
                </div>
                <div>
                  <div className="text-2xl font-display font-semibold tabular">{bulkResults.summary.total}</div>
                  <div className="text-xs text-muted-foreground uppercase tracking-widest">Total</div>
                </div>
                <div className="ml-auto flex items-center gap-2">
                  <Button
                    onClick={handleBulkDownload}
                    className="bg-emerald-600 hover:bg-emerald-700 text-white"
                    data-testid="bulk-download-all-btn"
                  >
                    Download All as ZIP
                  </Button>
                  <Button
                    variant="outline"
                    size="sm"
                    onClick={() => setBulkResults(null)}
                    data-testid="bulk-close-btn"
                  >Clear</Button>
                </div>
              </div>
              <table className="w-full text-sm">
                <thead className="border-b border-border bg-muted/30">
                  <tr className="text-left">
                    <th className="px-4 py-2 text-[10px] uppercase tracking-widest text-muted-foreground font-medium">Entity</th>
                    <th className="px-4 py-2 text-[10px] uppercase tracking-widest text-muted-foreground font-medium text-right">Assets</th>
                    <th className="px-4 py-2 text-[10px] uppercase tracking-widest text-muted-foreground font-medium text-right">Liabilities</th>
                    <th className="px-4 py-2 text-[10px] uppercase tracking-widest text-muted-foreground font-medium text-right">Diff</th>
                    <th className="px-4 py-2 text-[10px] uppercase tracking-widest text-muted-foreground font-medium">Status</th>
                    <th className="px-4 py-2 text-[10px] uppercase tracking-widest text-muted-foreground font-medium text-right">Action</th>
                  </tr>
                </thead>
                <tbody>
                  {bulkResults.results.map((r, idx) => {
                    const a = r.validation?.assets_total;
                    const l = r.validation?.liabilities_total;
                    const diff = (a != null && l != null) ? a - l : null;
                    return (
                      <tr key={idx} className="border-b border-border last:border-0" data-testid={`bulk-row-${idx}`}>
                        <td className="px-4 py-3 font-medium">{r.entity_name}</td>
                        <td className="px-4 py-3 text-right tabular">{a != null ? a.toLocaleString("en-IN", { maximumFractionDigits: 2 }) : "—"}</td>
                        <td className="px-4 py-3 text-right tabular">{l != null ? l.toLocaleString("en-IN", { maximumFractionDigits: 2 }) : "—"}</td>
                        <td className={`px-4 py-3 text-right tabular ${diff != null && Math.abs(diff) > 2 ? "text-rose-600 font-medium" : "text-muted-foreground"}`}>
                          {diff != null ? diff.toLocaleString("en-IN", { maximumFractionDigits: 2 }) : "—"}
                        </td>
                        <td className="px-4 py-3">
                          {r.tally_ok ? (
                            <Badge className="bg-emerald-100 text-emerald-800 border-emerald-200">Tallied</Badge>
                          ) : r.error ? (
                            <Badge variant="destructive">Error</Badge>
                          ) : (
                            <Badge className="bg-amber-100 text-amber-800 border-amber-200">Mismatch</Badge>
                          )}
                        </td>
                        <td className="px-4 py-3 text-right">
                          {r.job_id && (
                            <Button size="sm" variant="outline" onClick={() => handleDownload(r.job_id)} data-testid={`bulk-download-${idx}`}>
                              Download
                            </Button>
                          )}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </section>
        )}

        {/* Result section */}
        {activeJob && (
          <section className="reveal" data-testid="result-section">
            <h2 className="font-display text-2xl tracking-tight font-medium mb-4">3. Results</h2>
            <JobResult job={activeJob} onDownload={handleDownload} onClose={() => setActiveJob(null)} />
          </section>
        )}

        {/* Recent jobs */}
        {recentJobs.length > 0 && (
          <section className="reveal reveal-delay-3" data-testid="recent-jobs-section">
            <h2 className="font-display text-2xl tracking-tight font-medium mb-4">Recent Jobs</h2>
            <div className="bg-card border border-border rounded-md overflow-hidden">
              <table className="w-full text-sm">
                <thead className="border-b border-border bg-muted/30">
                  <tr className="text-left">
                    <th className="px-4 py-2 text-[10px] uppercase tracking-widest text-muted-foreground font-medium">Entity</th>
                    <th className="px-4 py-2 text-[10px] uppercase tracking-widest text-muted-foreground font-medium">Job ID</th>
                    <th className="px-4 py-2 text-[10px] uppercase tracking-widest text-muted-foreground font-medium text-right">Cells</th>
                    <th className="px-4 py-2 text-[10px] uppercase tracking-widest text-muted-foreground font-medium">Status</th>
                    <th className="px-4 py-2 text-[10px] uppercase tracking-widest text-muted-foreground font-medium text-right">Actions</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-border">
                  {recentJobs.slice(0, 10).map((j) => (
                    <tr key={j.job_id} className="hover:bg-muted/40" data-testid={`recent-job-${j.job_id}`}>
                      <td className="px-4 py-2 font-medium">{j.entity_name || "—"}</td>
                      <td className="px-4 py-2 font-mono text-xs text-muted-foreground">{j.job_id}</td>
                      <td className="px-4 py-2 text-right tabular">{j.stats?.mapped_cells || 0}/{j.stats?.input_cells || 0}</td>
                      <td className="px-4 py-2">
                        <Badge variant={j.status === "ok" ? "default" : "secondary"} className={j.status === "ok" ? "bg-emerald-600" : ""}>
                          {j.status}
                        </Badge>
                      </td>
                      <td className="px-4 py-2 text-right">
                        <Button size="sm" variant="outline" onClick={() => handleDownload(j.job_id)} data-testid={`download-recent-${j.job_id}`}>
                          Download
                        </Button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </section>
        )}
      </main>

      <footer className="border-t border-border mt-12 py-6 text-center text-xs text-muted-foreground">
        FinAuto · Intelligent audit assistant · Format-preserving workbook generation
      </footer>
    </div>
  );
}

function FeatureCard({ icon, title, desc }) {
  return (
    <div className="bg-card border border-border rounded-md p-4 transition-all duration-200 hover:-translate-y-[1px]">
      <div className="flex items-center gap-2 mb-2">
        {React.cloneElement(icon, { size: 20, weight: "duotone", className: "text-primary" })}
        <h3 className="font-display font-medium tracking-tight">{title}</h3>
      </div>
      <p className="text-sm text-muted-foreground leading-relaxed">{desc}</p>
    </div>
  );
}
