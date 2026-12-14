
import type { ReactNode } from 'react';
import { FileText } from 'lucide-react';

import OutputFilenameInput from '../../components/OutputFilenameInput';
import type { ToolComponentProps } from '../types';

import { extractTextFromPdf } from '../../core/extract-text';
import { convertPdfTextToDocx } from '../../core/pdf-to-word';

export default function PdfToWordTool({
  tool,
  stagedFiles,
  onExecute,
  isProcessing,
  onExtraStateChange,
  outputBaseName,
  onOutputBaseNameChange,
  defaultBaseName,
  outputExtension,
}: ToolComponentProps): ReactNode {

  const handleRun = async () => {
    if (stagedFiles.length !== 1) return;

    await onExecute(async (signal) => {
      // Step 1: Extract readable text from the PDF.
      const result = await extractTextFromPdf(
        stagedFiles[0].bytes,
        { keepLineBreaks: true },
        signal,
      );

      if (!result.text.trim()) {
        throw new Error(
          'No selectable text found. Scanned PDFs are not supported yet.',
        );
      }

      // Step 2: Generate the editable Word document.
      const docxBytes = await convertPdfTextToDocx(
        result.text,
        signal,
      );

      onExtraStateChange?.('wordCount', result.wordCount);
      onExtraStateChange?.('pageCount', result.pageCount);

      // Step 3: Return the DOCX bytes to the existing download system.
      return docxBytes;
    });
  };

  return (
    <div className="card opts">
      <b>{tool.name} options</b>

      <p
        style={{
          fontSize: '13px',
          color: 'var(--text-muted)',
          margin: '8px 0 14px',
        }}
      >
        Convert your PDF text into an editable Microsoft Word document.
        Original images, tables and page formatting are not preserved.
      </p>

      <div className="opts-filename">
        <OutputFilenameInput
          value={outputBaseName ?? ''}
          onChange={onOutputBaseNameChange ?? (() => {})}
          placeholder={defaultBaseName ?? 'converted-document'}
          extension={outputExtension ?? '.docx'}
        />
      </div>

      <button
        type="button"
        className="cta"
        onClick={handleRun}
        disabled={isProcessing || stagedFiles.length !== 1}
      >
        <FileText size={16} style={{ flexShrink: 0 }} />

        <span style={{ minWidth: 0, textAlign: 'center', lineHeight: 1.3 }}>
          {isProcessing
            ? 'Converting to Word…'
            : 'Convert PDF to Word'}
        </span>
      </button>
    </div>
  );
}
