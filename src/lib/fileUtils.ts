import { DriveItem } from "@/services/graphApi";

/**
 * Format file size in bytes to human-readable format
 */
export const formatFileSize = (bytes?: number): string => {
  if (!bytes) return "—";
  if (bytes < 1024) return bytes + " B";
  if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(1) + " KB";
  return (bytes / (1024 * 1024)).toFixed(1) + " MB";
};

/**
 * Validate if URL is from a trusted Microsoft domain
 */
export const validatePreviewUrl = (url: string): boolean => {
  try {
    const urlObj = new URL(url);
    return (
      urlObj.hostname.endsWith(".sharepoint.com") ||
      urlObj.hostname.endsWith(".microsoft.com") ||
      urlObj.hostname.endsWith(".office.com")
    );
  } catch {
    return false;
  }
};

/**
 * Check if a DriveItem is an Office file
 */
export const isOfficeFile = (item: DriveItem): boolean => {
  const name = item.name.toLowerCase();
  const mimeType = item.file?.mimeType || "";

  return (
    mimeType.includes("word") ||
    mimeType.includes("excel") ||
    mimeType.includes("spreadsheet") ||
    mimeType.includes("presentation") ||
    mimeType.includes("powerpoint") ||
    /\.(doc|docx|xls|xlsx|ppt|pptx)$/.test(name)
  );
};

/**
 * Office file type metadata
 */
export const officeFileTypes: Record<
  string,
  { displayName: string; extension: string }
> = {
  docx: { displayName: "Word Document", extension: ".docx" },
  xlsx: { displayName: "Excel Workbook", extension: ".xlsx" },
  pptx: { displayName: "PowerPoint Presentation", extension: ".pptx" },
};
