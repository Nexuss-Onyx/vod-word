import JSZip from 'jszip';
import type { DocxAttachment } from '../types/vod';
import {
  deleteLocalFileBlob,
  loadLocalFileBlob,
  saveLocalFileBlob,
} from './localWorkspaceDb';

const DOCX_MIME =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

export async function isValidDocxPackageBuffer(buffer: ArrayBuffer): Promise<boolean> {
  if (!buffer || buffer.byteLength < 100) return false;
  const bytes = new Uint8Array(buffer);
  if (bytes[0] !== 0x50 || bytes[1] !== 0x4b || bytes[2] !== 0x03 || bytes[3] !== 0x04) {
    return false;
  }
  try {
    const zip = await JSZip.loadAsync(buffer);
    return (
      Boolean(zip.file('[Content_Types].xml')) &&
      Boolean(zip.file('_rels/.rels')) &&
      Boolean(zip.file('word/document.xml'))
    );
  } catch {
    return false;
  }
}

function triggerBlobSave(buffer: ArrayBuffer, filename: string): void {
  const safeName = filename.toLowerCase().endsWith('.docx') ? filename : `${filename}.docx`;
  const blob = new Blob([buffer], { type: DOCX_MIME });
  const objectUrl = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = objectUrl;
  link.download = safeName;
  link.style.display = 'none';
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  setTimeout(() => URL.revokeObjectURL(objectUrl), 15_000);
}

export async function downloadVerifiedDocxFile(file: DocxAttachment): Promise<void> {
  let validBuffer: ArrayBuffer | null = null;

  try {
    const res = await fetch(
      `/api/files/${encodeURIComponent(file.id)}/download?v=${encodeURIComponent(String(file.version))}_${Date.now()}`,
      {
        cache: 'no-store',
        credentials: 'same-origin',
      },
    );
    if (res.ok) {
      const contentType = (res.headers.get('content-type') || '').toLowerCase();
      if (!contentType.includes('text/html') && !contentType.includes('application/json')) {
        const fetched = await res.arrayBuffer();
        if (await isValidDocxPackageBuffer(fetched)) {
          validBuffer = fetched;
          void saveLocalFileBlob(file.id, fetched);
        }
      }
    }
  } catch {
    // Fall back to local IndexedDB copy below
  }

  if (!validBuffer) {
    const cached = await loadLocalFileBlob(file.id);
    if (cached?.buffer) {
      if (await isValidDocxPackageBuffer(cached.buffer)) {
        validBuffer = cached.buffer;
      } else {
        void deleteLocalFileBlob(file.id);
      }
    }
  }

  if (!validBuffer) {
    throw new Error('Could not download a valid .docx Word package.');
  }

  triggerBlobSave(validBuffer, file.filename);
}
