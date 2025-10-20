import axios from "axios";
import { GRAPH_API_BASE, SPE_CONFIG } from "@/config/spe";
import { logger } from "@/lib/logger";

export interface Container {
  id: string;
  displayName: string;
  description?: string;
  containerTypeId: string;
  createdDateTime: string;
}

export interface DriveItem {
  id: string;
  name: string;
  webUrl: string;
  folder?: { childCount: number };
  file?: { mimeType: string };
  size?: number;
  createdDateTime: string;
  lastModifiedDateTime: string;
  lastModifiedBy?: {
    user?: {
      displayName: string;
      email: string;
    };
  };
  createdBy?: {
    user?: {
      displayName: string;
      email: string;
    };
  };
  parentReference?: {
    driveId: string;
    id: string;
    path: string;
  };
}

export interface Permission {
  id: string;
  roles: string[];
  grantedToV2?: {
    user?: {
      id: string;
      displayName: string;
      email: string;
      userPrincipalName?: string;
    };
  };
  inheritedFrom?: {
    id: string;
    path: string;
  };
}

export interface RecycleBinItem {
  id: string;
  name: string;
  size?: number;
  folder?: { childCount: number };
  deletedDateTime: string;
  deletedBy?: {
    user?: {
      displayName: string;
      email: string;
    };
  };
}

export class GraphApiService {
  private accessToken: string;

  constructor(accessToken: string) {
    this.accessToken = accessToken;
  }

  private get headers() {
    return {
      Authorization: `Bearer ${this.accessToken}`,
      "Content-Type": "application/json",
    };
  }

  /**
   * Retry a Graph API operation with exponential backoff
   * Handles 429 (Too Many Requests) and 503 (Service Unavailable) errors
   * @param operation - The async operation to retry
   * @param maxRetries - Maximum number of retry attempts (default: 3)
   * @param baseDelay - Base delay in milliseconds (default: 1000)
   * @returns Result of the operation
   */
  private async retryWithBackoff<T>(
    operation: () => Promise<T>,
    maxRetries: number = 3,
    baseDelay: number = 1000
  ): Promise<T> {
    for (let attempt = 0; attempt < maxRetries; attempt++) {
      try {
        return await operation();
      } catch (error: unknown) {
        // Check if this is a retryable error
        if (error && typeof error === 'object' && 'response' in error) {
          const axiosError = error as { response?: { status?: number; headers?: Record<string, string> } };
          const status = axiosError.response?.status;

          // Only retry on throttling (429) or service unavailable (503)
          if ((status === 429 || status === 503) && attempt < maxRetries - 1) {
            // Check for Retry-After header (Microsoft Graph provides this)
            const retryAfter = axiosError.response?.headers?.['retry-after'];
            const retryAfterMs = retryAfter ? parseInt(retryAfter, 10) * 1000 : 0;

            // Use Retry-After if provided, otherwise exponential backoff
            const delay = retryAfterMs > 0 ? retryAfterMs : baseDelay * Math.pow(2, attempt);

            logger.warn(`Graph API throttled (${status}). Retrying in ${delay}ms (attempt ${attempt + 1}/${maxRetries})`);

            // Wait before retrying
            await new Promise(resolve => setTimeout(resolve, delay));
            continue;
          }
        }

        // Not a retryable error or max retries reached
        throw error;
      }
    }

    throw new Error("Max retries exceeded");
  }

  async createContainer(displayName: string, description?: string): Promise<Container> {
    return this.retryWithBackoff(async () => {
      const payload: {
        displayName: string;
        containerTypeId: string;
        description?: string;
      } = {
        displayName,
        containerTypeId: SPE_CONFIG.CONTAINER_TYPE_ID,
      };

      // Add description if provided
      if (description && description.trim() !== "") {
        payload.description = description;
      }

      const response = await axios.post(
        `${GRAPH_API_BASE}/storage/fileStorage/containers`,
        payload,
        { headers: this.headers }
      );

      const container = response.data;

      // CRITICAL: Activate container immediately after creation
      // Containers not activated within 24 hours are automatically deleted by SharePoint
      // Reference: https://learn.microsoft.com/en-us/sharepoint/dev/embedded/development/app-architecture
      try {
        await axios.post(
          `${GRAPH_API_BASE}/storage/fileStorage/containers/${container.id}/activate`,
          {},
          { headers: this.headers }
        );
        logger.info(`Container activated successfully: ${container.id} (${container.displayName})`);
      } catch (error) {
        logger.error(`Failed to activate container ${container.id}:`, error);
        // Don't throw - container is created, activation can be retried
      }

      return container;
    });
  }

  async listContainers(): Promise<Container[]> {
    return this.retryWithBackoff(async () => {
      // First, get the list of container IDs
      const response = await axios.get(
        `${GRAPH_API_BASE}/storage/fileStorage/containers?$filter=containerTypeId eq ${SPE_CONFIG.CONTAINER_TYPE_ID}`,
        { headers: this.headers }
      );

      const containersList = response.data.value;

      // Then fetch full details for each container (including description)
      const containersWithDetails = await Promise.all(
        containersList.map(async (container: Container) => {
          try {
            const detailResponse = await axios.get(
              `${GRAPH_API_BASE}/storage/fileStorage/containers/${container.id}`,
              { headers: this.headers }
            );
            return detailResponse.data;
          } catch (error) {
            logger.error(`Failed to fetch details for container ${container.id}`, error);
            // Return the basic container info if fetching details fails
            return container;
          }
        })
      );

      return containersWithDetails;
    });
  }

  async listFiles(driveId: string, folderId: string = "root"): Promise<DriveItem[]> {
    const path = folderId === "root" ? "root" : `items/${folderId}`;
    const response = await axios.get(
      `${GRAPH_API_BASE}/drives/${driveId}/${path}/children?$expand=listItem($expand=fields)`,
      { headers: this.headers }
    );
    return response.data.value;
  }

  /**
   * Upload file with automatic resumable session for large files
   * Uses simple upload for files <= 4MB, resumable session for larger files
   * @param driveId - The drive (container) ID
   * @param fileName - The desired file name
   * @param fileContent - The file to upload
   * @param folderId - Optional parent folder ID
   * @param onProgress - Optional callback for upload progress (percentage 0-100)
   * @returns The uploaded DriveItem
   */
  async uploadFile(
    driveId: string,
    fileName: string,
    fileContent: File,
    folderId?: string,
    onProgress?: (progress: number) => void
  ): Promise<DriveItem> {
    const SIMPLE_UPLOAD_THRESHOLD = 4 * 1024 * 1024; // 4MB limit for simple upload

    // Check if file exists and generate unique name
    let finalFileName = fileName;
    let fileExists = true;
    let counter = 0;

    while (fileExists) {
      try {
        const checkPath = folderId ? `items/${folderId}:/${finalFileName}` : `root:/${finalFileName}`;
        await axios.get(
          `${GRAPH_API_BASE}/drives/${driveId}/${checkPath}`,
          { headers: this.headers }
        );

        // File exists, generate new name with counter
        counter++;
        const lastDotIndex = fileName.lastIndexOf('.');
        if (lastDotIndex > 0) {
          const nameWithoutExt = fileName.substring(0, lastDotIndex);
          const extension = fileName.substring(lastDotIndex);
          finalFileName = `${nameWithoutExt} (${counter})${extension}`;
        } else {
          finalFileName = `${fileName} (${counter})`;
        }
      } catch (error: unknown) {
        if (error && typeof error === 'object' && 'response' in error) {
          const response = (error as { response?: { status?: number } }).response;
          if (response?.status === 404) {
            fileExists = false;
          } else {
            throw error;
          }
        } else {
          throw error;
        }
      }
    }

    // Use simple upload for small files (<= 4MB)
    if (fileContent.size <= SIMPLE_UPLOAD_THRESHOLD) {
      const path = folderId ? `items/${folderId}:/${finalFileName}:/content` : `root:/${finalFileName}:/content`;
      const response = await axios.put(
        `${GRAPH_API_BASE}/drives/${driveId}/${path}`,
        fileContent,
        {
          headers: {
            Authorization: `Bearer ${this.accessToken}`,
            "Content-Type": fileContent.type,
          },
          onUploadProgress: (progressEvent) => {
            if (onProgress && progressEvent.total) {
              const percentCompleted = Math.round((progressEvent.loaded * 100) / progressEvent.total);
              onProgress(percentCompleted);
            }
          },
        }
      );
      return response.data;
    }

    // Use resumable upload session for large files (> 4MB)
    logger.info(`Using resumable upload for large file: ${finalFileName} (${fileContent.size} bytes)`);

    const sessionPath = folderId
      ? `items/${folderId}:/${finalFileName}:/createUploadSession`
      : `root:/${finalFileName}:/createUploadSession`;

    // Step 1: Create upload session
    const sessionResponse = await axios.post(
      `${GRAPH_API_BASE}/drives/${driveId}/${sessionPath}`,
      {
        item: {
          "@microsoft.graph.conflictBehavior": "fail",
          name: finalFileName,
        },
      },
      { headers: this.headers }
    );

    const uploadUrl = sessionResponse.data.uploadUrl;

    // Step 2: Upload file in chunks (10MB chunks recommended by Microsoft)
    const CHUNK_SIZE = 10 * 1024 * 1024; // 10MB
    const totalChunks = Math.ceil(fileContent.size / CHUNK_SIZE);

    logger.info(`Uploading ${totalChunks} chunks for file: ${finalFileName}`);

    for (let chunkIndex = 0; chunkIndex < totalChunks; chunkIndex++) {
      const start = chunkIndex * CHUNK_SIZE;
      const end = Math.min(start + CHUNK_SIZE, fileContent.size);
      const chunk = fileContent.slice(start, end);

      logger.debug(`Uploading chunk ${chunkIndex + 1}/${totalChunks}: bytes ${start}-${end - 1}/${fileContent.size}`);

      const response = await axios.put(uploadUrl, chunk, {
        headers: {
          "Content-Length": chunk.size.toString(),
          "Content-Range": `bytes ${start}-${end - 1}/${fileContent.size}`,
        },
        onUploadProgress: (progressEvent) => {
          if (onProgress && progressEvent.total) {
            // Calculate overall progress across all chunks
            const chunkProgress = progressEvent.loaded / progressEvent.total;
            const overallProgress = ((chunkIndex + chunkProgress) / totalChunks) * 100;
            onProgress(Math.round(overallProgress));
          }
        },
      });

      // Final chunk returns the DriveItem (200 or 201 status)
      if (response.status === 200 || response.status === 201) {
        logger.info(`File upload completed: ${finalFileName}`);
        return response.data;
      }

      // Intermediate chunks return 202 Accepted with progress info
      if (response.status !== 202) {
        throw new Error(`Unexpected response status during chunk upload: ${response.status}`);
      }
    }

    throw new Error("Upload session completed but no DriveItem returned");
  }

  /**
   * Creates a new blank Office file (Word, Excel, or PowerPoint)
   * Uses SharePoint's native file creation which automatically initializes valid Office files
   * @param driveId - The SharePoint Embedded container ID
   * @param fileName - The desired file name with extension (e.g., "Document.docx")
   * @param folderId - Optional parent folder ID (defaults to root)
   * @returns The created DriveItem
   */
  async createNewFile(
    driveId: string,
    fileName: string,
    folderId?: string
  ): Promise<DriveItem> {
    const parentId = folderId || "root";
    const response = await axios.post(
      `${GRAPH_API_BASE}/drives/${driveId}/items/${parentId}/children`,
      {
        name: fileName,
        file: {}, // Empty file object - SharePoint initializes it as valid Office file
        "@microsoft.graph.conflictBehavior": "rename",
      },
      { headers: this.headers }
    );

    // Small delay to allow SharePoint to fully process the file
    // This prevents "locked resource" errors for immediate operations
    await new Promise((resolve) => setTimeout(resolve, 500));

    return response.data;
  }

  async createFolder(driveId: string, folderName: string, parentFolderId?: string): Promise<DriveItem> {
    const path = parentFolderId ? `items/${parentFolderId}` : "root";
    const response = await axios.post(
      `${GRAPH_API_BASE}/drives/${driveId}/${path}/children`,
      {
        name: folderName,
        folder: {},
        "@microsoft.graph.conflictBehavior": "rename",
      },
      { headers: this.headers }
    );
    return response.data;
  }

  async getPreviewUrl(driveId: string, itemId: string): Promise<string> {
    const response = await axios.post(
      `${GRAPH_API_BASE}/drives/${driveId}/items/${itemId}/preview`,
      {},
      { headers: this.headers }
    );

    // Safely append nb=true parameter to preview URL
    const previewUrl = response.data.getUrl;
    const url = new URL(previewUrl);
    url.searchParams.set('nb', 'true');
    return url.toString();
  }

  // ========== CONTAINER PERMISSIONS ==========

  async listContainerPermissions(containerId: string): Promise<Permission[]> {
    const response = await axios.get(
      `${GRAPH_API_BASE}/storage/fileStorage/containers/${containerId}/permissions`,
      { headers: this.headers }
    );
    return response.data.value;
  }

  /**
   * Add permission to a container
   * Note: Container roles are: reader, writer, manager, owner
   * (Same 'owner' as file roles, but container has additional manager role)
   * Reference: https://learn.microsoft.com/en-us/graph/api/filestoragecontainer-post-permissions
   */
  async addContainerPermission(
    containerId: string,
    userEmail: string,
    role: "reader" | "writer" | "manager" | "owner"
  ): Promise<Permission> {
    const response = await axios.post(
      `${GRAPH_API_BASE}/storage/fileStorage/containers/${containerId}/permissions`,
      {
        roles: [role],
        grantedToV2: {
          user: {
            userPrincipalName: userEmail,
          },
        },
      },
      { headers: this.headers }
    );
    return response.data;
  }

  /**
   * Update container permission role
   * Note: Container roles include manager (not available for files)
   */
  async updateContainerPermission(
    containerId: string,
    permissionId: string,
    role: "reader" | "writer" | "manager" | "owner"
  ): Promise<Permission> {
    const response = await axios.patch(
      `${GRAPH_API_BASE}/storage/fileStorage/containers/${containerId}/permissions/${permissionId}`,
      {
        roles: [role],
      },
      { headers: this.headers }
    );
    return response.data;
  }

  async deleteContainerPermission(containerId: string, permissionId: string): Promise<void> {
    await axios.delete(
      `${GRAPH_API_BASE}/storage/fileStorage/containers/${containerId}/permissions/${permissionId}`,
      { headers: this.headers }
    );
  }

  async deleteContainer(containerId: string): Promise<void> {
    await axios.delete(
      `${GRAPH_API_BASE}/storage/fileStorage/containers/${containerId}`,
      { headers: this.headers }
    );
  }

  // ========== FILE/FOLDER PERMISSIONS ==========

  async listItemPermissions(driveId: string, itemId: string): Promise<Permission[]> {
    const response = await axios.get(
      `${GRAPH_API_BASE}/drives/${driveId}/items/${itemId}/permissions`,
      { headers: this.headers }
    );
    return response.data.value;
  }

  async addItemPermission(
    driveId: string,
    itemId: string,
    userEmail: string,
    role: "read" | "write" | "owner"
  ): Promise<Permission> {
    const response = await axios.post(
      `${GRAPH_API_BASE}/drives/${driveId}/items/${itemId}/invite`,
      {
        recipients: [
          {
            email: userEmail,
          },
        ],
        roles: [role],
        requireSignIn: true,
        sendInvitation: false,
      },
      { headers: this.headers }
    );
    return response.data.value[0];
  }

  async deleteItemPermission(driveId: string, itemId: string, permissionId: string): Promise<void> {
    await axios.delete(
      `${GRAPH_API_BASE}/drives/${driveId}/items/${itemId}/permissions/${permissionId}`,
      { headers: this.headers }
    );
  }

  async deleteItem(driveId: string, itemId: string): Promise<void> {
    await axios.delete(
      `${GRAPH_API_BASE}/drives/${driveId}/items/${itemId}`,
      { headers: this.headers }
    );
  }

  // ========== CONTAINER UPDATE/RENAME ==========

  async updateContainer(
    containerId: string,
    displayName?: string,
    description?: string
  ): Promise<Container> {
    const response = await axios.patch(
      `${GRAPH_API_BASE}/storage/fileStorage/containers/${containerId}`,
      {
        ...(displayName && { displayName }),
        ...(description !== undefined && { description }),
      },
      { headers: this.headers }
    );
    return response.data;
  }

  // ========== FILE/FOLDER OPERATIONS ==========

  async renameItem(driveId: string, itemId: string, newName: string): Promise<DriveItem> {
    const response = await axios.patch(
      `${GRAPH_API_BASE}/drives/${driveId}/items/${itemId}`,
      { name: newName },
      { headers: this.headers }
    );
    return response.data;
  }

  async downloadFile(driveId: string, itemId: string): Promise<string> {
    const response = await axios.get(
      `${GRAPH_API_BASE}/drives/${driveId}/items/${itemId}/content`,
      {
        headers: {
          Authorization: `Bearer ${this.accessToken}`,
        },
        responseType: "blob",
      }
    );

    // Create blob URL for download
    const blob = new Blob([response.data]);
    return URL.createObjectURL(blob);
  }

  async copyItem(
    driveId: string,
    itemId: string,
    destinationFolderId: string,
    newName?: string
  ): Promise<{ id: string; statusUrl: string }> {
    const response = await axios.post(
      `${GRAPH_API_BASE}/drives/${driveId}/items/${itemId}/copy`,
      {
        parentReference: {
          driveId,
          id: destinationFolderId,
        },
        ...(newName && { name: newName }),
      },
      { headers: this.headers }
    );

    // Copy operation is async, returns a monitoring URL
    const statusUrl = response.headers.location;
    return { id: itemId, statusUrl };
  }

  async moveItem(
    driveId: string,
    itemId: string,
    destinationFolderId: string,
    newName?: string
  ): Promise<DriveItem> {
    const response = await axios.patch(
      `${GRAPH_API_BASE}/drives/${driveId}/items/${itemId}`,
      {
        parentReference: {
          driveId,
          id: destinationFolderId,
        },
        ...(newName && { name: newName }),
      },
      { headers: this.headers }
    );
    return response.data;
  }

  async searchItems(driveId: string, query: string): Promise<DriveItem[]> {
    const response = await axios.get(
      `${GRAPH_API_BASE}/drives/${driveId}/root/search(q='${encodeURIComponent(query)}')`,
      { headers: this.headers }
    );
    return response.data.value;
  }

  async getItemDetails(driveId: string, itemId: string): Promise<DriveItem> {
    const response = await axios.get(
      `${GRAPH_API_BASE}/drives/${driveId}/items/${itemId}`,
      { headers: this.headers }
    );
    return response.data;
  }

  async getDirectFileUrl(driveId: string, itemId: string): Promise<string> {
    const response = await axios.get(
      `${GRAPH_API_BASE}/drives/${driveId}/items/${itemId}`,
      { headers: this.headers }
    );

    const item = response.data;

    // Extract tenant from webUrl
    const urlMatch = item.webUrl.match(/https:\/\/([^/]+)\.sharepoint\.com/);
    if (!urlMatch) {
      throw new Error('Unable to parse SharePoint URL');
    }

    const tenant = urlMatch[1];
    const parentPath = item.parentReference?.path?.replace('/drive/root:', '') || '';

    // Construct direct file URL for SharePoint Embedded
    return `https://${tenant}.sharepoint.com/contentstorage/${driveId}${parentPath}/${item.name}`;
  }

  async getOfficeWebAppUrl(driveId: string, itemId: string): Promise<string> {
    const response = await axios.get(
      `${GRAPH_API_BASE}/drives/${driveId}/items/${itemId}`,
      { headers: this.headers }
    );

    // Use the webUrl which opens the file in Office Web Apps editor (not embedded)
    return response.data.webUrl;
  }

  // ========== RECYCLE BIN OPERATIONS ==========

  async listRecycleBinItems(containerId: string): Promise<RecycleBinItem[]> {
    const response = await axios.get(
      `${GRAPH_API_BASE}/storage/fileStorage/containers/${containerId}/recycleBin/items`,
      { headers: this.headers }
    );
    return response.data.value;
  }

  /**
   * Restore items from recycle bin
   * Uses bulk operation API that accepts array of item IDs
   * @param containerId - The container ID
   * @param itemIds - Array of item IDs to restore (can be single or multiple)
   * @returns Array of restored items
   */
  async restoreRecycleBinItems(containerId: string, itemIds: string[]): Promise<{ value: Array<{ id: string }> }> {
    const response = await axios.post(
      `${GRAPH_API_BASE}/storage/fileStorage/containers/${containerId}/recycleBin/items/restore`,
      { ids: itemIds },
      { headers: this.headers }
    );
    return response.data;
  }

  /**
   * Permanently delete items from recycle bin
   * Uses bulk operation API that accepts array of item IDs
   * @param containerId - The container ID
   * @param itemIds - Array of item IDs to permanently delete (can be single or multiple)
   */
  async permanentlyDeleteRecycleBinItems(containerId: string, itemIds: string[]): Promise<void> {
    await axios.post(
      `${GRAPH_API_BASE}/storage/fileStorage/containers/${containerId}/recycleBin/items/delete`,
      { ids: itemIds },
      { headers: this.headers }
    );
  }

  // ========== CONTAINER SEARCH ==========

  /**
   * Search containers using Microsoft Graph Search API
   * Uses official endpoint: POST /search/query with entityTypes: ["drive"]
   * @param query - Search term for container title, description, or properties
   * @returns Array of matching containers
   */
  async searchContainers(query: string): Promise<Container[]> {
    if (!query || query.trim() === '') {
      return this.listContainers();
    }

    try {
      // Get all containers first
      const allContainers = await this.listContainers();

      // Filter containers based on search query (case-insensitive)
      const searchLower = query.toLowerCase();
      const filteredContainers = allContainers.filter(container =>
        container.displayName.toLowerCase().includes(searchLower) ||
        (container.description && container.description.toLowerCase().includes(searchLower))
      );

      return filteredContainers;
    } catch (error) {
      logger.error("Search containers failed:", error);
      throw error;
    }
  }
}
