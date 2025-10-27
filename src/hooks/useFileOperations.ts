import { useState } from "react";
import { DriveItem } from "@/services/graphApi";
import { useGraphApi } from "@/hooks/useGraphApi";
import { logError, showErrorToast, showSuccessToast } from "@/lib/errorHandler";

export const useFileOperations = (containerId: string | undefined) => {
  const { getGraphApi } = useGraphApi();
  const [uploading, setUploading] = useState(false);
  const [uploadProgress, setUploadProgress] = useState(0);

  const uploadFiles = async (
    files: File[],
    folderId: string,
    onComplete: () => void
  ) => {
    if (!containerId || files.length === 0) return;

    try {
      setUploading(true);
      const graphApi = await getGraphApi();
      const totalFiles = files.length;
      const targetFolderId = folderId === "root" ? undefined : folderId;

      let completedFiles = 0;

      // Upload files in parallel with concurrency limit
      const CONCURRENT_UPLOADS = 5; // Upload 5 files at a time (Microsoft Graph API recommended)

      for (let i = 0; i < totalFiles; i += CONCURRENT_UPLOADS) {
        const batch = files.slice(i, i + CONCURRENT_UPLOADS);

        const batchPromises = batch.map(async (file) => {
          try {
            await graphApi.uploadFile(containerId, file.name, file, targetFolderId);
            completedFiles++;
            setUploadProgress((completedFiles / totalFiles) * 100);
          } catch (error) {
            // Log individual file error but continue with others
            logError(`Failed to upload ${file.name}`, error);
            throw error; // Re-throw to be caught by outer try-catch
          }
        });

        // Wait for current batch to complete before starting next batch
        await Promise.all(batchPromises);
      }

      showSuccessToast("Success", `${totalFiles} file(s) uploaded successfully`);
      setUploadProgress(0);
      onComplete();
    } catch (error) {
      logError("File upload failed", error, { fileCount: files.length });
      showErrorToast(error);
    } finally {
      setUploading(false);
    }
  };

  const createFolder = async (
    folderName: string,
    folderId: string,
    onComplete: () => void
  ) => {
    if (!containerId || !folderName.trim()) return;

    try {
      const graphApi = await getGraphApi();
      const targetFolderId = folderId === "root" ? undefined : folderId;
      await graphApi.createFolder(containerId, folderName, targetFolderId);

      showSuccessToast("Success", "Folder created successfully");
      onComplete();
    } catch (error) {
      logError("Failed to create folder", error, { folderName, folderId });
      showErrorToast(error);
    }
  };

  const deleteItem = async (item: DriveItem, onComplete: () => void) => {
    if (!containerId) return;

    try {
      const graphApi = await getGraphApi();
      await graphApi.deleteItem(containerId, item.id);

      showSuccessToast("Success", `${item.folder ? "Folder" : "File"} deleted successfully`);
      onComplete();
    } catch (error) {
      logError("Failed to delete item", error, { itemId: item.id, itemName: item.name });
      showErrorToast(error);
      throw error;
    }
  };

  const renameItem = async (
    item: DriveItem,
    newName: string,
    onComplete: () => void
  ) => {
    if (!containerId || !newName.trim()) {
      showErrorToast(new Error("Name is required"));
      return;
    }

    try {
      const graphApi = await getGraphApi();
      await graphApi.renameItem(containerId, item.id, newName);

      showSuccessToast("Success", "Item renamed successfully");
      onComplete();
    } catch (error) {
      logError("Failed to rename item", error, { itemId: item.id, oldName: item.name, newName });
      showErrorToast(error);
    }
  };

  const downloadFile = async (item: DriveItem) => {
    if (!containerId || item.folder) return;

    try {
      const graphApi = await getGraphApi();
      const blobUrl = await graphApi.downloadFile(containerId, item.id);

      const link = document.createElement("a");
      link.href = blobUrl;
      link.download = item.name;
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      URL.revokeObjectURL(blobUrl);

      showSuccessToast("Success", "File downloaded successfully");
    } catch (error) {
      logError("Failed to download file", error, { itemId: item.id, itemName: item.name });
      showErrorToast(error);
    }
  };

  const copyMoveItem = async (
    item: DriveItem,
    targetFolderId: string,
    mode: "copy" | "move",
    currentFolderId: string,
    onComplete: () => void
  ) => {
    if (!containerId || !targetFolderId) return;

    if (mode === "move" && targetFolderId === currentFolderId) {
      showErrorToast(new Error("Cannot move item to the same location. Please select a different folder."));
      return;
    }

    try {
      const graphApi = await getGraphApi();

      if (mode === "copy") {
        await graphApi.copyItem(containerId, item.id, targetFolderId);
        showSuccessToast("Success", "Item copied successfully. The operation may take a moment to complete.");
      } else {
        await graphApi.moveItem(containerId, item.id, targetFolderId);
        showSuccessToast("Success", "Item moved successfully");
      }

      onComplete();
    } catch (error) {
      logError(`Failed to ${mode} item`, error, { itemId: item.id, itemName: item.name, targetFolderId, mode });
      showErrorToast(error);
    }
  };

  const createNewFile = async (
    fileName: string,
    fileType: string,
    folderId: string,
    onComplete: () => void
  ) => {
    if (!containerId || !fileName.trim()) {
      showErrorToast(new Error("File name is required"));
      return;
    }

    const officeFileTypes: Record<
      string,
      { displayName: string; extension: string }
    > = {
      docx: { displayName: "Word Document", extension: ".docx" },
      xlsx: { displayName: "Excel Workbook", extension: ".xlsx" },
      pptx: { displayName: "PowerPoint Presentation", extension: ".pptx" },
    };

    try {
      const graphApi = await getGraphApi();
      const fileInfo = officeFileTypes[fileType];
      const fullFileName = fileName.endsWith(fileInfo.extension)
        ? fileName
        : `${fileName}${fileInfo.extension}`;

      const targetFolderId = folderId === "root" ? undefined : folderId;
      await graphApi.createNewFile(containerId, fullFileName, targetFolderId);

      showSuccessToast("Success", `${fileInfo.displayName} created successfully`);
      onComplete();
    } catch (error) {
      logError("Failed to create new file", error, { fileName, fileType, folderId });
      showErrorToast(error);
      throw error;
    }
  };

  const getItemDetails = async (itemId: string) => {
    if (!containerId) return null;

    try {
      const graphApi = await getGraphApi();
      return await graphApi.getItemDetails(containerId, itemId);
    } catch (error) {
      logError("Failed to get item details", error, { itemId });
      showErrorToast(error);
      return null;
    }
  };

  const getPreviewUrl = async (itemId: string) => {
    if (!containerId) return null;

    try {
      const graphApi = await getGraphApi();
      return await graphApi.getPreviewUrl(containerId, itemId);
    } catch (error) {
      logError("Failed to get preview URL", error, { itemId });
      showErrorToast(error);
      return null;
    }
  };

  const getOfficeWebAppUrl = async (itemId: string) => {
    if (!containerId) return null;

    try {
      const graphApi = await getGraphApi();
      return await graphApi.getOfficeWebAppUrl(containerId, itemId);
    } catch (error) {
      logError("Failed to get Office Web App URL", error, { itemId });
      showErrorToast(error);
      return null;
    }
  };

  return {
    uploading,
    uploadProgress,
    uploadFiles,
    createFolder,
    deleteItem,
    renameItem,
    downloadFile,
    copyMoveItem,
    createNewFile,
    getItemDetails,
    getPreviewUrl,
    getOfficeWebAppUrl,
  };
};
