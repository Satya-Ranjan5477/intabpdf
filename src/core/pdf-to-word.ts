
import {
  Document,
  Paragraph,
  TextRun,
  Packer,
} from 'docx';

/**
 * Converts extracted PDF text into an editable Word document.
 * This is a text-based conversion; original PDF layout,
 * images, and tables are not preserved.
 */
export async function convertPdfTextToDocx(
  text: string,
  signal?: AbortSignal,
): Promise<Uint8Array> {
  if (!text || !text.trim()) {
    throw new Error('No readable text found in the PDF.');
  }

  if (signal?.aborted) {
    throw new Error('Conversion cancelled.');
  }

  const lines = text.replace(/\r\n/g, '\n').split('\n');

  const paragraphs = lines.map(
    (line) =>
      new Paragraph({
        children: [
          new TextRun({
            text: line,
            size: 22,
            font: 'Arial',
          }),
        ],
        spacing: {
          after: 120,
        },
      }),
  );

  const document = new Document({
    creator: 'InTab PDF',
    title: 'Converted PDF Document',
    sections: [
      {
        children: paragraphs,
      },
    ],
  });

  if (signal?.aborted) {
    throw new Error('Conversion cancelled.');
  }

  const blob = await Packer.toBlob(document);

  if (signal?.aborted) {
    throw new Error('Conversion cancelled.');
  }

  return new Uint8Array(await blob.arrayBuffer());
}
