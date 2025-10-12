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

  async createContainer(displayName: string, description?: string): Promise<Container> {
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
    return response.data;
  }

  async listContainers(): Promise<Container[]> {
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
  }

  async listFiles(driveId: string, folderId: string = "root"): Promise<DriveItem[]> {
    const path = folderId === "root" ? "root" : `items/${folderId}`;
    const response = await axios.get(
      `${GRAPH_API_BASE}/drives/${driveId}/${path}/children?$expand=listItem($expand=fields)`,
      { headers: this.headers }
    );
    return response.data.value;
  }

  async uploadFile(driveId: string, fileName: string, fileContent: File, folderId?: string): Promise<DriveItem> {
    // Check if file exists
    let finalFileName = fileName;
    let fileExists = true;
    let counter = 0;

    while (fileExists) {
      try {
        // Try to get the file to check if it exists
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
        // File doesn't exist (404 error), we can use this name
        if (error && typeof error === 'object' && 'response' in error) {
          const response = (error as { response?: { status?: number } }).response;
          if (response?.status === 404) {
            fileExists = false;
          } else {
            // Some other error occurred, throw it
            throw error;
          }
        } else {
          throw error;
        }
      }
    }

    // Upload with the final file name
    const path = folderId ? `items/${folderId}:/${finalFileName}:/content` : `root:/${finalFileName}:/content`;
    const response = await axios.put(
      `${GRAPH_API_BASE}/drives/${driveId}/${path}`,
      fileContent,
      {
        headers: {
          Authorization: `Bearer ${this.accessToken}`,
          "Content-Type": fileContent.type,
        },
      }
    );
    return response.data;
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

  async listRecycleBinItems(driveId: string): Promise<DriveItem[]> {
    const response = await axios.get(
      `${GRAPH_API_BASE}/drives/${driveId}/items/root/children?$filter=deleted ne null`,
      { headers: this.headers }
    );
    return response.data.value;
  }

  async restoreItem(driveId: string, itemId: string): Promise<DriveItem> {
    const response = await axios.post(
      `${GRAPH_API_BASE}/drives/${driveId}/items/${itemId}/restore`,
      {},
      { headers: this.headers }
    );
    return response.data;
  }

  async permanentlyDeleteItem(driveId: string, itemId: string): Promise<void> {
    await axios.delete(
      `${GRAPH_API_BASE}/drives/${driveId}/items/${itemId}/permanentDelete`,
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
