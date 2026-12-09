'use strict';

interface WorkbookDropBridge extends ViewerBridge {
  postMessageWithAdditionalObjects(message: ViewerCommand.WorkbookDrop, files: File[]): void;
}

type WorkbookDropState = 'none' | 'ready' | 'pending';

function installWorkbookDrop(target: Document, bridge?: WorkbookDropBridge) {
  if (typeof bridge?.postMessageWithAdditionalObjects !== 'function') return;

  // Same list as WorkbookFormats in C#; macros in .xlsm files are never run.
  const workbookTypes = new Set([
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    'application/vnd.ms-excel.sheet.macroenabled.12',
  ]);
  const unknownTypes = new Set([
    '',
    'application/octet-stream',
    'application/x-zip-compressed',
    'application/zip',
    'application/vnd.ms-excel',
  ]);
  const isWorkbook = (file: File) => /\.xls[xm]$/i.test(file.name);
  let dragDepth = 0;

  function showCue(kind: WorkbookDropState) {
    const cue = target.getElementById('drop-cue');
    if (!cue) return;
    cue.hidden = kind === 'none';
    cue.setAttribute('data-drop-state', kind);
  }

  function containsFiles(data: DataTransfer | null): data is DataTransfer {
    return Array.from(data?.types ?? []).includes('Files');
  }

  function dropState(data: DataTransfer | null): WorkbookDropState {
    if (!containsFiles(data)) return 'none';
    const files = Array.from(data.files ?? []);
    if (files.length) return files.length === 1 && isWorkbook(files[0]) ? 'ready' : 'none';
    const items = Array.from(data.items ?? []).filter(item => item.kind === 'file');
    if (items.length > 1) return 'none';
    const type = items[0]?.type ?? '';
    // Explorer's names may be protected until drop. Do not mark unknown types blue.
    return workbookTypes.has(type.toLowerCase()) ? 'ready' : unknownTypes.has(type) ? 'pending' : 'none';
  }

  target.addEventListener('dragenter', event => {
    if (!containsFiles(event.dataTransfer)) return;
    event.preventDefault();
    dragDepth++;
    showCue(dropState(event.dataTransfer));
  });
  target.addEventListener('dragover', event => {
    event.preventDefault();
    const state = dropState(event.dataTransfer);
    if (event.dataTransfer) event.dataTransfer.dropEffect = state === 'none' ? 'none' : 'copy';
    showCue(state);
  });
  target.addEventListener('dragleave', () => {
    dragDepth = Math.max(0, dragDepth - 1);
    if (!dragDepth) showCue('none');
  });
  target.addEventListener('drop', event => {
    event.preventDefault();
    dragDepth = 0;
    showCue('none');
    const files = event.dataTransfer?.files;
    if (files?.length === 1 && isWorkbook(files[0])) {
      bridge.postMessageWithAdditionalObjects(ViewerCommand.WorkbookDrop, [files[0]]);
    } else if (files?.length) {
      bridge.postMessage(ViewerCommand.InvalidDrop);
    }
  });
}

const workbookDropHost = globalThis as typeof globalThis & { chrome?: { webview?: WorkbookDropBridge } };
installWorkbookDrop(document, workbookDropHost.chrome?.webview);
