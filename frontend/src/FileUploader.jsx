import React, { useCallback } from "react";
import { useDropzone } from "react-dropzone";
import { UploadSimple, FileXls, FilePdf, X } from "@phosphor-icons/react";
import { Button } from "./components/ui/button";
import { Badge } from "./components/ui/badge";

export default function FileUploader({ kind, label, accept, files, onUpload, onRemove, color = "primary" }) {
  const onDrop = useCallback(
    (accepted) => {
      if (accepted.length === 0) return;
      onUpload(kind, accepted);
    },
    [kind, onUpload]
  );

  const { getRootProps, getInputProps, isDragActive } = useDropzone({
    onDrop,
    accept,
    multiple: true,
  });

  const getIcon = (name) => {
    const ext = name.split(".").pop().toLowerCase();
    if (ext === "pdf") return <FilePdf size={20} weight="duotone" className="text-rose-600" />;
    return <FileXls size={20} weight="duotone" className="text-emerald-700" />;
  };

  return (
    <div className="bg-card border border-border rounded-md p-5 transition-all duration-200" data-testid={`uploader-${kind}`}>
      <div className="flex items-center justify-between mb-3">
        <div>
          <h3 className="font-display text-base font-medium tracking-tight">{label}</h3>
          <p className="text-xs text-muted-foreground mt-0.5">{files.length} file(s) uploaded</p>
        </div>
        <Badge variant="outline" className="font-mono text-[10px] uppercase tracking-widest">
          {kind.replace("_", " ")}
        </Badge>
      </div>

      <div
        {...getRootProps()}
        className={`border-2 border-dashed rounded-md p-6 text-center cursor-pointer transition-all duration-200
          ${isDragActive
            ? "border-primary bg-primary/5"
            : "border-border hover:border-primary/50 hover:bg-muted/30"}`}
        data-testid={`dropzone-${kind}`}
      >
        <input {...getInputProps()} data-testid={`fileinput-${kind}`} />
        <UploadSimple size={28} weight="duotone" className="mx-auto text-muted-foreground mb-2" />
        <p className="text-sm text-foreground">
          {isDragActive ? "Drop files here" : "Drag & drop or click to browse"}
        </p>
        <p className="text-xs text-muted-foreground mt-1">.xlsx, .xls, .pdf supported</p>
      </div>

      {files.length > 0 && (
        <div className="mt-4 space-y-1.5 max-h-48 overflow-y-auto">
          {files.map((f) => (
            <div
              key={f.file_id}
              className="flex items-center justify-between bg-muted/40 rounded px-3 py-2 group"
              data-testid={`file-item-${f.file_id}`}
            >
              <div className="flex items-center gap-2 min-w-0">
                {getIcon(f.filename)}
                <span className="text-sm truncate">{f.filename}</span>
              </div>
              <Button
                variant="ghost"
                size="sm"
                className="h-6 w-6 p-0 opacity-0 group-hover:opacity-100 transition-opacity"
                onClick={() => onRemove(f.file_id)}
                data-testid={`remove-file-${f.file_id}`}
              >
                <X size={14} />
              </Button>
            </div>
          ))}
        </div>
      )}
    </div>
  );
}
