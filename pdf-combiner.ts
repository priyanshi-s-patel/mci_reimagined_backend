import { PDFDocument } from "pdf-lib";
import { getDocumentPdfBuffer } from "./azure-storage";
import type { FilePageMapping } from "@shared/schema";

export interface CombinePdfsResult {
  buffer: Buffer;
  pageMapping: FilePageMapping[];
  totalPages: number;
}

export interface FileInfo {
  blobPath: string;
  fileName: string;
}

/**
 * Combines multiple PDFs into one and returns page mapping information.
 * The page mapping tracks which pages in the combined PDF came from which original file,
 * enabling coordinate translation when viewing individual documents.
 */
export async function combinePdfs(files: FileInfo[]): Promise<CombinePdfsResult> {
  if (files.length === 0) {
    throw new Error("No PDF files to combine");
  }

  const pageMapping: FilePageMapping[] = [];
  let currentPage = 1;

  if (files.length === 1) {
    const pdfBytes = await getDocumentPdfBuffer(files[0].blobPath);
    const pdf = await PDFDocument.load(pdfBytes);
    const pageCount = pdf.getPageCount();
    
    pageMapping.push({
      blobPath: files[0].blobPath,
      fileName: files[0].fileName,
      startPage: 1,
      endPage: pageCount,
      pageCount: pageCount,
    });
    
    return {
      buffer: Buffer.from(pdfBytes),
      pageMapping,
      totalPages: pageCount,
    };
  }

  const mergedPdf = await PDFDocument.create();

  for (const file of files) {
    try {
      console.log(`Loading PDF: ${file.blobPath}`);
      const pdfBytes = await getDocumentPdfBuffer(file.blobPath);
      const pdf = await PDFDocument.load(pdfBytes);
      const copiedPages = await mergedPdf.copyPages(pdf, pdf.getPageIndices());
      const pageCount = copiedPages.length;
      
      copiedPages.forEach((page) => mergedPdf.addPage(page));
      
      // Record the page mapping for this file
      pageMapping.push({
        blobPath: file.blobPath,
        fileName: file.fileName,
        startPage: currentPage,
        endPage: currentPage + pageCount - 1,
        pageCount: pageCount,
      });
      
      currentPage += pageCount;
      console.log(`Added ${pageCount} pages from ${file.blobPath} (pages ${pageMapping[pageMapping.length - 1].startPage}-${pageMapping[pageMapping.length - 1].endPage})`);
    } catch (error) {
      console.error(`Failed to load PDF ${file.blobPath}:`, error);
      throw new Error(`Failed to combine PDF: ${file.blobPath}`);
    }
  }

  const mergedPdfBytes = await mergedPdf.save();
  console.log(`Combined ${files.length} PDFs into ${mergedPdfBytes.length} bytes (${currentPage - 1} total pages)`);
  
  return {
    buffer: Buffer.from(mergedPdfBytes),
    pageMapping,
    totalPages: currentPage - 1,
  };
}

/**
 * Legacy function for backward compatibility - wraps combinePdfs
 * @deprecated Use combinePdfs with FileInfo[] instead
 */
export async function combinePdfsByPath(pdfBlobPaths: string[]): Promise<Buffer> {
  const files: FileInfo[] = pdfBlobPaths.map(blobPath => ({
    blobPath,
    fileName: blobPath.split('/').pop() || blobPath,
  }));
  const result = await combinePdfs(files);
  return result.buffer;
}
