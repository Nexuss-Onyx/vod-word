import { Download, Eye, Loader2, X } from 'lucide-react';
import { useState } from 'react';
import type { DocxAttachment } from '../types/vod';
import { downloadVerifiedDocxFile } from '../utils/downloadDocx';
import { categorizeFilesByTime, formatBytes, formatClockTime } from '../utils/format';
import { WordDocIcon } from './VodBrandMarks';

interface AllFilesModalProps {
  isOpen: boolean;
  title: string;
  files: DocxAttachment[];
  onClose: () => void;
  onOpenFile: (file: DocxAttachment) => void;
}

export function AllFilesModal({
  isOpen,
  title,
  files,
  onClose,
  onOpenFile,
}: AllFilesModalProps) {
  const [downloadingId, setDownloadingId] = useState<string | null>(null);
  const [downloadError, setDownloadError] = useState<string | null>(null);

  if (!isOpen) return null;

  const groups = categorizeFilesByTime(files);

  const handleDownload = async (file: DocxAttachment) => {
    if (downloadingId) return;
    setDownloadingId(file.id);
    setDownloadError(null);
    try {
      await downloadVerifiedDocxFile(file);
    } catch (err) {
      setDownloadError(err instanceof Error ? err.message : 'Failed to download .docx file.');
    } finally {
      setDownloadingId(null);
    }
  };

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-label={title}
      className="fixed inset-0 z-50 bg-[#2E2252]/40 backdrop-blur-[1px] flex items-center justify-center p-2.5 sm:p-4"
    >
      <div className="bg-white border border-[#D9E1EF] rounded-xl shadow-[0_20px_50px_rgba(46,34,82,0.2)] w-full max-w-2xl max-h-[88dvh] sm:max-h-[82vh] flex flex-col overflow-hidden">
        <div className="px-4 sm:px-5 py-3.5 sm:py-4 border-b border-[#D9E1EF] flex items-center justify-between gap-3 bg-[#F4F6FB]">
          <div className="min-w-0">
            <h2 className="font-display text-sm sm:text-base font-bold text-[#1E1935] truncate">
              {title}
            </h2>
            <p className="text-xs text-[#585470] font-mono-tabular mt-0.5">
              {files.length} Word document{files.length === 1 ? '' : 's'}
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close files dialog"
            className="w-9 h-9 rounded-lg text-[#585470] hover:text-[#2E2252] hover:bg-[#D9E1EF]/60 flex items-center justify-center cursor-pointer shrink-0"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="flex-1 overflow-y-auto p-3 sm:p-4 space-y-4">
          {downloadError && (
            <div className="rounded-lg border border-red-200 bg-red-50 px-3.5 py-2 text-xs text-red-700">
              {downloadError}
            </div>
          )}
          {groups.length === 0 ? (
            <div className="p-8 text-center text-sm text-[#585470]">
              No .docx files in this task yet.
            </div>
          ) : (
            groups.map((group) => (
              <div key={group.label}>
                <div className="px-1 pb-1.5 text-xs font-semibold text-[#585470]">
                  {group.label}
                </div>
                <div className="divide-y divide-[#ECEFF7] border border-[#D9E1EF] rounded-xl overflow-hidden">
                  {group.files.map((file) => (
                    <div
                      key={file.id}
                      className="px-3 sm:px-4 py-3 flex flex-col sm:flex-row sm:items-center justify-between gap-2.5 sm:gap-4 hover:bg-[#F4F6FB] transition-colors"
                    >
                      <div className="flex items-center gap-3 min-w-0">
                        <WordDocIcon className="w-9 h-9 shrink-0" />
                        <div className="min-w-0">
                          <div className="text-sm font-semibold text-[#1E1935] truncate">
                            {file.filename}
                          </div>
                          <div className="text-xs text-[#585470] font-mono-tabular mt-0.5 truncate">
                            DOCX · {formatBytes(file.sizeBytes)} · {formatClockTime(file.updatedAt)}
                          </div>
                        </div>
                      </div>

                      <div className="flex items-center gap-2 shrink-0 self-end sm:self-auto">
                        <button
                          type="button"
                          onClick={() => {
                            onOpenFile(file);
                            onClose();
                          }}
                          className="px-3 py-2 sm:py-1.5 rounded-lg text-xs font-medium text-[#2E2252] bg-white border border-[#D9E1EF] hover:border-[#185ABD] hover:text-[#185ABD] inline-flex items-center gap-1.5 cursor-pointer whitespace-nowrap"
                        >
                          <Eye className="w-3.5 h-3.5" />
                          <span>Open</span>
                        </button>
                        <button
                          type="button"
                          disabled={downloadingId === file.id}
                          onClick={() => void handleDownload(file)}
                          className="px-3 py-2 sm:py-1.5 rounded-lg text-xs font-medium text-white bg-[#185ABD] hover:bg-[#103F91] disabled:opacity-60 inline-flex items-center gap-1.5 whitespace-nowrap cursor-pointer"
                        >
                          {downloadingId === file.id ? (
                            <Loader2 className="w-3.5 h-3.5 animate-spin" />
                          ) : (
                            <Download className="w-3.5 h-3.5" />
                          )}
                          <span>Download</span>
                        </button>
                      </div>
                    </div>
                  ))}
                </div>
              </div>
            ))
          )}
        </div>
      </div>
    </div>
  );
}
