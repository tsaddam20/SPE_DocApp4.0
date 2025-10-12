import { useState } from "react";
import { useMsal } from "@azure/msal-react";
import { GraphApiService, DriveItem } from "@/services/graphApi";
import { graphScopes } from "@/config/msal";
import { toast } from "@/hooks/use-toast";
import { logger } from "@/lib/logger";
import { getErrorMessage } from "@/lib/utils";

export const useFileOperations = (containerId: string | undefined) => {
  const { instance, accounts } = useMsal();
  const [uploading, setUploading] = useState(false);
  const [uploadProgress, setUploadProgress] = useState(0);

  const getGraphApi = async () => {
    if (!accounts[0]) throw new Error("No account found");

    const response = await instance.acquireTokenSilent({
      scopes: graphScopes.fileStorage,
      account: accounts[0],
    });

    return new GraphApiService(response.accessToken);
  };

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

      for (let i = 0; i < totalFiles; i++) {
        const file = files[i];
        const targetFolderId = folderId === "root" ? undefined : folderId;
        await graphApi.uploadFile(containerId, file.name, file, targetFolderId);
        setUploadProgress(((i + 1) / totalFiles) * 100);
      }

      toast({
        title: "Success",
        description: `${totalFiles} file(s) uploaded successfully`,
      });

      setUploadProgress(0);
      onComplete();
    } catch (error) {
      logger.error("Upload failed:", error);
      toast({
        variant: "destructive",
        title: "Error",
        description: "Failed to upload files",
      });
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

      toast({
        title: "Success",
        description: "Folder created successfully",
      });

      onComplete();
    } catch (error) {
      logger.error("Failed to create folder:", error);
      toast({
        variant: "destructive",
        title: "Error",
        description: "Failed to create folder",
      });
    }
  };

  const deleteItem = async (item: DriveItem, onComplete: () => void) => {
    if (!containerId) return;

    try {
      const graphApi = await getGraphApi();
      await graphApi.deleteItem(containerId, item.id);

      toast({
        title: "Success",
        description: `${item.folder ? "Folder" : "File"} deleted successfully`,
      });

      onComplete();
    } catch (error) {
      logger.error("Failed to delete item:", error);
      toast({
        variant: "destructive",
        title: "Error",
        description: getErrorMessage(error),
      });
      throw error;
    }
  };

  const renameItem = async (
    item: DriveItem,
    newName: string,
    onComplete: () => void
  ) => {
    if (!containerId || !newName.trim()) {
      toast({
        variant: "destructive",
        title: "Error",
        description: "Name is required",
      });
      return;
    }

    try {
      const graphApi = await getGraphApi();
      await graphApi.renameItem(containerId, item.id, newName);

      toast({
        title: "Success",
        description: "Item renamed successfully",
      });

      onComplete();
    } catch (error) {
      logger.error("Failed to rename item:", error);
      toast({
        variant: "destructive",
        title: "Error",
        description: getErrorMessage(error),
      });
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

      toast({
        title: "Success",
        description: "File downloaded successfully",
      });
    } catch (error) {
      logger.error("Failed to download file:", error);
      toast({
        variant: "destructive",
        title: "Error",
        description: getErrorMessage(error),
      });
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
      toast({
        variant: "destructive",
        title: "Invalid Operation",
        description:
          "Cannot move item to the same location. Please select a different folder.",
      });
      return;
    }

    try {
      const graphApi = await getGraphApi();

      if (mode === "copy") {
        await graphApi.copyItem(containerId, item.id, targetFolderId);
        toast({
          title: "Success",
          description:
            "Item copied successfully. The operation may take a moment to complete.",
        });
      } else {
        await graphApi.moveItem(containerId, item.id, targetFolderId);
        toast({
          title: "Success",
          description: "Item moved successfully",
        });
      }

      onComplete();
    } catch (error) {
      logger.error(`Failed to ${mode} item:`, error);
      toast({
        variant: "destructive",
        title: "Error",
        description: getErrorMessage(error),
      });
    }
  };

  const createNewFile = async (
    fileName: string,
    fileType: string,
    folderId: string,
    onComplete: () => void
  ) => {
    if (!containerId || !fileName.trim()) {
      toast({
        variant: "destructive",
        title: "Error",
        description: "File name is required",
      });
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

      toast({
        title: "Success",
        description: `${fileInfo.displayName} created successfully`,
      });

      onComplete();
    } catch (error) {
      logger.error("Failed to create new file:", error);
      toast({
        variant: "destructive",
        title: "Error",
        description: getErrorMessage(error),
      });
      throw error;
    }
  };

  const getItemDetails = async (itemId: string) => {
    if (!containerId) return null;

    try {
      const graphApi = await getGraphApi();
      return await graphApi.getItemDetails(containerId, itemId);
    } catch (error) {
      logger.error("Failed to get item details:", error);
      toast({
        variant: "destructive",
        title: "Error",
        description: "Failed to load item details",
      });
      return null;
    }
  };

  const getPreviewUrl = async (itemId: string) => {
    if (!containerId) return null;

    try {
      const graphApi = await getGraphApi();
      return await graphApi.getPreviewUrl(containerId, itemId);
    } catch (error) {
      logger.error("Failed to get preview URL:", error);
      toast({
        variant: "destructive",
        title: "Error",
        description: "Failed to preview file",
      });
      return null;
    }
  };

  const getOfficeWebAppUrl = async (itemId: string) => {
    if (!containerId) return null;

    try {
      const graphApi = await getGraphApi();
      return await graphApi.getOfficeWebAppUrl(containerId, itemId);
    } catch (error) {
      logger.error("Failed to get Office Web App URL:", error);
      toast({
        variant: "destructive",
        title: "Error",
        description: "Failed to open file",
      });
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
