import React from "react";
import { Button } from "./components/ui/button";
import { Badge } from "./components/ui/badge";
import { Download, CheckCircle, WarningCircle, Brain, ChartLine, Files, FileMagnifyingGlass } from "@phosphor-icons/react";

function fmtNum(n) {
  if (n === null || n === undefined) return "—";
  return Number(n).toLocaleString("en-IN", { maximumFractionDigits: 2, minimumFractionDigits: 2 });
}

function ConfidencePill({ c }) {
  const map = {
    high: "bg-emerald-100 text-emerald-800",
    medium: "bg-amber-100 text-amber-800",
    low: "bg-rose-100 text-rose-800",
    manual: "bg-blue-100 text-blue-800",
    unmapped: "bg-stone-200 text-stone-700",
    new_ledger: "bg-purple-100 text-purple-800",
  };
  return (
    <span className={`text-[10px] uppercase tracking-widest px-2 py-0.5 rounded ${map[c] || map.unmapped}`}>
      {c}
    </span>
  );
}

export default function JobResult({ job, onDownload, onClose }) {
  if (!job) return null;
  const v = job.validation || {};
  const stats = job.stats || {};

  return (
    <div className="bg-card border border-border rounded-md overflow-hidden reveal" data-testid="job-result">
      <div className="px-6 py-4 border-b border-border bg-muted/30 flex items-center justify-between">
        <div>
          <div className="flex items-center gap-3">
            <h2 className="font-display text-lg font-medium tracking-tight">Processing Complete</h2>
            <Badge variant={job.status === "ok" ? "default" : "secondary"} className={job.status === "ok" ? "bg-emerald-600 hover:bg-emerald-700" : ""}>
              {job.status === "ok" ? <CheckCircle size={12} className="mr-1" /> : <WarningCircle size={12} className="mr-1" />}
              {job.status === "ok" ? "Verified" : "Needs Review"}
            </Badge>
          </div>
          <p className="text-sm text-muted-foreground mt-1 font-mono">Job ID: {job.job_id}</p>
        </div>
        <div className="flex gap-2">
          <Button variant="outline" size="sm" onClick={onClose} data-testid="close-result-btn">
            Close
          </Button>
          <Button size="sm" onClick={() => onDownload(job.job_id)} className="hover:bg-primary/90" data-testid="download-btn">
            <Download size={16} className="mr-1.5" /> Download Workbook
          </Button>
        </div>
      </div>

      {/* Stats grid */}
      <div className="grid grid-cols-2 md:grid-cols-4 gap-px bg-border">
        <StatCard icon={<FileMagnifyingGlass />} label="Input Cells" value={stats.input_cells} />
        <StatCard icon={<CheckCircle />} label="Mapped" value={stats.mapped_cells} />
        <StatCard icon={<Files />} label="Curr TB Ledgers" value={stats.curr_ledgers} />
        <StatCard
          icon={<Brain />}
          label="AI Resolution"
          value={stats.ai_used ? "Used" : "Skipped"}
          highlight={stats.ai_used}
        />
      </div>

      {/* Validation Checks */}
      <div className="px-6 py-5 border-t border-border">
        <h3 className="font-display text-sm uppercase tracking-widest text-muted-foreground mb-3">Validation</h3>
        <div className="space-y-2">
          {(v.checks || []).map((c, i) => (
            <div key={i} className="flex items-center gap-3 text-sm" data-testid={`check-${i}`}>
              {c.status === "pass" && <CheckCircle weight="fill" size={18} className="text-emerald-600" />}
              {c.status === "fail" && <WarningCircle weight="fill" size={18} className="text-rose-600" />}
              {c.status === "skip" && <WarningCircle weight="duotone" size={18} className="text-amber-600" />}
              <span className="font-medium">{c.name}</span>
              <span className="text-muted-foreground">— {c.detail}</span>
            </div>
          ))}
          {(v.warnings || []).map((w, i) => (
            <div key={`w${i}`} className="text-sm text-amber-700 flex items-center gap-2">
              <WarningCircle size={16} weight="duotone" /> {w}
            </div>
          ))}
          {(v.errors || []).map((e, i) => (
            <div key={`e${i}`} className="text-sm text-rose-700 flex items-center gap-2">
              <WarningCircle size={16} weight="fill" /> {e}
            </div>
          ))}
        </div>
      </div>

      {/* Mapping Preview */}
      {job.ledger_mapping && job.ledger_mapping.length > 0 && (
        <div className="border-t border-border">
          <div className="px-6 py-3 bg-muted/20 flex items-center justify-between">
            <h3 className="font-display text-sm uppercase tracking-widest text-muted-foreground">
              Ledger Mappings ({job.ledger_mapping.length})
            </h3>
            <ChartLine size={16} className="text-muted-foreground" />
          </div>
          <div className="overflow-x-auto max-h-96 overflow-y-auto">
            <table className="w-full text-sm" data-testid="mapping-table">
              <thead className="sticky top-0 bg-card border-b border-border">
                <tr className="text-left">
                  <th className="px-6 py-2 text-[10px] uppercase tracking-widest text-muted-foreground font-medium">Previous Ledger</th>
                  <th className="px-4 py-2 text-[10px] uppercase tracking-widest text-muted-foreground font-medium">Current Ledger</th>
                  <th className="px-4 py-2 text-[10px] uppercase tracking-widest text-muted-foreground font-medium text-right">Curr Balance</th>
                  <th className="px-4 py-2 text-[10px] uppercase tracking-widest text-muted-foreground font-medium">Method</th>
                  <th className="px-6 py-2 text-[10px] uppercase tracking-widest text-muted-foreground font-medium">Confidence</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-border">
                {job.ledger_mapping.slice(0, 100).map((m, i) => (
                  <tr key={i} className="hover:bg-muted/40">
                    <td className="px-6 py-2">{m.prev_ledger || <span className="text-muted-foreground italic">New ledger</span>}</td>
                    <td className="px-4 py-2">{m.curr_ledger || <span className="text-rose-600">— unmatched —</span>}</td>
                    <td className="px-4 py-2 text-right tabular">{fmtNum(m.curr_balance)}</td>
                    <td className="px-4 py-2 text-xs text-muted-foreground">{m.match_type} ({m.similarity || 0}%)</td>
                    <td className="px-6 py-2"><ConfidencePill c={m.confidence} /></td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* Cell Updates */}
      {job.updates && job.updates.length > 0 && (
        <div className="border-t border-border">
          <div className="px-6 py-3 bg-muted/20">
            <h3 className="font-display text-sm uppercase tracking-widest text-muted-foreground">
              Cell Updates Applied ({job.updates.filter(u => !u.carry_forward).length})
            </h3>
          </div>
          <div className="overflow-x-auto max-h-96 overflow-y-auto">
            <table className="w-full text-sm" data-testid="updates-table">
              <thead className="sticky top-0 bg-card border-b border-border">
                <tr className="text-left">
                  <th className="px-6 py-2 text-[10px] uppercase tracking-widest text-muted-foreground font-medium">Sheet / Cell</th>
                  <th className="px-4 py-2 text-[10px] uppercase tracking-widest text-muted-foreground font-medium">Label</th>
                  <th className="px-4 py-2 text-[10px] uppercase tracking-widest text-muted-foreground font-medium text-right">Old</th>
                  <th className="px-4 py-2 text-[10px] uppercase tracking-widest text-muted-foreground font-medium text-right">New</th>
                  <th className="px-6 py-2 text-[10px] uppercase tracking-widest text-muted-foreground font-medium">Confidence</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-border">
                {job.updates.filter(u => !u.carry_forward).slice(0, 100).map((u, i) => (
                  <tr key={i} className="hover:bg-muted/40">
                    <td className="px-6 py-2 font-mono text-xs">{u.sheet}!{u.coord}</td>
                    <td className="px-4 py-2 text-xs">{u.label}</td>
                    <td className="px-4 py-2 text-right tabular text-muted-foreground">{fmtNum(u.old_value)}</td>
                    <td className="px-4 py-2 text-right tabular font-medium">{fmtNum(u.new_value)}</td>
                    <td className="px-6 py-2"><ConfidencePill c={u.confidence} /></td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}
    </div>
  );
}

function StatCard({ icon, label, value, highlight }) {
  return (
    <div className={`bg-card px-6 py-4 ${highlight ? "bg-emerald-50" : ""}`}>
      <div className="flex items-center gap-2 text-muted-foreground text-[10px] uppercase tracking-widest mb-1">
        {React.cloneElement(icon, { size: 14, weight: "duotone" })}
        {label}
      </div>
      <div className="font-display text-2xl tracking-tight tabular">{value ?? "—"}</div>
    </div>
  );
}
