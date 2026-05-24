import React from "react";
import { Button } from "./components/ui/button";
import { Badge } from "./components/ui/badge";
import { ArrowRight, CheckCircle, Warning, FileX } from "@phosphor-icons/react";

function ConfidenceBadge({ confidence }) {
  const map = {
    high: { cls: "bg-emerald-100 text-emerald-800 border-emerald-200", label: "High" },
    medium: { cls: "bg-amber-100 text-amber-800 border-amber-200", label: "Medium" },
    low: { cls: "bg-rose-100 text-rose-800 border-rose-200", label: "Low" },
  };
  const cfg = map[confidence] || map.low;
  return (
    <span className={`inline-flex items-center text-[10px] uppercase tracking-widest px-2 py-0.5 rounded border ${cfg.cls}`}>
      {cfg.label}
    </span>
  );
}

export default function MatchPreview({ matches, files, onConfirm, onConfirmAll, onUpdate, processing, processingAll }) {
  if (!matches || matches.length === 0) return null;

  const fileById = {};
  Object.values(files).flat().forEach((f) => (fileById[f.file_id] = f));

  const readyCount = matches.filter((m) => m.prev_bs && m.curr_tb).length;

  return (
    <div className="bg-card border border-border rounded-md overflow-hidden" data-testid="match-preview">
      <div className="px-6 py-4 border-b border-border bg-muted/30 flex items-start justify-between gap-4">
        <div>
          <h2 className="font-display text-lg font-medium tracking-tight">File Matching Preview</h2>
          <p className="text-sm text-muted-foreground mt-1">
            Auto-matched by entity name. Review and adjust if needed before processing.
          </p>
        </div>
        {readyCount > 1 && (
          <Button
            onClick={onConfirmAll}
            disabled={processing || processingAll}
            className="bg-emerald-600 hover:bg-emerald-700 text-white shrink-0"
            data-testid="process-all-btn"
          >
            {processingAll ? `Processing ${readyCount}...` : `Process All Matched (${readyCount})`}
            <ArrowRight size={14} className="ml-1" />
          </Button>
        )}
      </div>

      <div className="divide-y divide-border">
        {matches.map((m, idx) => (
          <div key={idx} className="px-6 py-5" data-testid={`match-row-${idx}`}>
            <div className="flex items-center justify-between mb-3">
              <div className="flex items-center gap-3">
                <h3 className="font-display text-base font-medium">{m.entity_name}</h3>
                <ConfidenceBadge confidence={m.confidence} />
              </div>
              <Button
                size="sm"
                onClick={() => onConfirm(m)}
                disabled={!m.prev_bs || !m.curr_tb || processing}
                className="hover:bg-primary/90"
                data-testid={`process-btn-${idx}`}
              >
                {processing ? "Processing..." : "Process"} <ArrowRight size={14} className="ml-1" />
              </Button>
            </div>

            <div className="grid grid-cols-1 md:grid-cols-3 gap-3 text-sm">
              <FileSlot label="Previous Year BS" file={m.prev_bs} required />
              <FileSlot label="Previous Year TB" file={m.prev_tb} score={m.prev_tb_score} optional />
              <FileSlot label="Current Year TB" file={m.curr_tb} score={m.curr_tb_score} required />
            </div>
          </div>
        ))}
      </div>
    </div>
  );
}

function FileSlot({ label, file, score, required, optional }) {
  return (
    <div className="bg-muted/30 rounded-md p-3 border border-border">
      <div className="flex items-center justify-between mb-1">
        <span className="text-[10px] uppercase tracking-widest text-muted-foreground">{label}</span>
        {required && !file && (
          <Badge variant="destructive" className="text-[9px]">Required</Badge>
        )}
        {optional && !file && (
          <Badge variant="outline" className="text-[9px]">Optional</Badge>
        )}
        {file && score !== undefined && (
          <span className="text-[10px] text-muted-foreground tabular">{score}%</span>
        )}
      </div>
      {file ? (
        <div className="flex items-center gap-2">
          <CheckCircle size={14} weight="fill" className="text-emerald-600 flex-shrink-0" />
          <span className="text-sm truncate">{file.filename}</span>
        </div>
      ) : (
        <div className="flex items-center gap-2 text-muted-foreground">
          <FileX size={14} className="flex-shrink-0" />
          <span className="text-sm italic">No match found</span>
        </div>
      )}
    </div>
  );
}
