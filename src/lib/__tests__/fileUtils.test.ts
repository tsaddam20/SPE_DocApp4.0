import { describe, it, expect } from 'vitest';
import { formatFileSize, validatePreviewUrl, isOfficeFile } from '../fileUtils';
import type { DriveItem } from '@/services/graphApi';

describe('formatFileSize', () => {
  it('should format bytes correctly', () => {
    expect(formatFileSize(0)).toBe('—');
    expect(formatFileSize(undefined)).toBe('—');
    expect(formatFileSize(500)).toBe('500 B');
    expect(formatFileSize(1024)).toBe('1.0 KB');
    expect(formatFileSize(1536)).toBe('1.5 KB');
    expect(formatFileSize(1048576)).toBe('1.0 MB');
    expect(formatFileSize(5242880)).toBe('5.0 MB');
  });
});

describe('validatePreviewUrl', () => {
  it('should validate Microsoft domain URLs', () => {
    expect(validatePreviewUrl('https://example.sharepoint.com/file')).toBe(true);
    expect(validatePreviewUrl('https://graph.microsoft.com/v1.0/file')).toBe(true);
    expect(validatePreviewUrl('https://office.com/document')).toBe(true);
  });

  it('should reject non-Microsoft domain URLs', () => {
    expect(validatePreviewUrl('https://evil.com/file')).toBe(false);
    expect(validatePreviewUrl('https://malicious-sharepoint.com/file')).toBe(false);
  });

  it('should handle invalid URLs', () => {
    expect(validatePreviewUrl('not-a-url')).toBe(false);
    expect(validatePreviewUrl('')).toBe(false);
  });
});

describe('isOfficeFile', () => {
  it('should identify Office files by extension', () => {
    const wordItem: DriveItem = {
      id: '1',
      name: 'document.docx',
      createdDateTime: '2024-01-01',
      lastModifiedDateTime: '2024-01-01',
      size: 1024,
      webUrl: 'https://example.com',
    };

    const excelItem: DriveItem = {
      id: '2',
      name: 'spreadsheet.xlsx',
      createdDateTime: '2024-01-01',
      lastModifiedDateTime: '2024-01-01',
      size: 1024,
      webUrl: 'https://example.com',
    };

    const pptItem: DriveItem = {
      id: '3',
      name: 'presentation.pptx',
      createdDateTime: '2024-01-01',
      lastModifiedDateTime: '2024-01-01',
      size: 1024,
      webUrl: 'https://example.com',
    };

    expect(isOfficeFile(wordItem)).toBe(true);
    expect(isOfficeFile(excelItem)).toBe(true);
    expect(isOfficeFile(pptItem)).toBe(true);
  });

  it('should identify Office files by MIME type', () => {
    const wordItem: DriveItem = {
      id: '1',
      name: 'document',
      createdDateTime: '2024-01-01',
      lastModifiedDateTime: '2024-01-01',
      size: 1024,
      webUrl: 'https://example.com',
      file: {
        mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      },
    };

    expect(isOfficeFile(wordItem)).toBe(true);
  });

  it('should reject non-Office files', () => {
    const pdfItem: DriveItem = {
      id: '1',
      name: 'document.pdf',
      createdDateTime: '2024-01-01',
      lastModifiedDateTime: '2024-01-01',
      size: 1024,
      webUrl: 'https://example.com',
    };

    const txtItem: DriveItem = {
      id: '2',
      name: 'file.txt',
      createdDateTime: '2024-01-01',
      lastModifiedDateTime: '2024-01-01',
      size: 1024,
      webUrl: 'https://example.com',
    };

    expect(isOfficeFile(pdfItem)).toBe(false);
    expect(isOfficeFile(txtItem)).toBe(false);
  });
});
