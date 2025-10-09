import axios from "axios";
import { GRAPH_API_BASE, SPE_CONFIG } from "@/config/spe";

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
    const response = await axios.post(
      `${GRAPH_API_BASE}/storage/fileStorage/containers`,
      {
        displayName,
        description,
        containerTypeId: SPE_CONFIG.CONTAINER_TYPE_ID,
      },
      { headers: this.headers }
    );
    return response.data;
  }

  async listContainers(): Promise<Container[]> {
    const response = await axios.get(
      `${GRAPH_API_BASE}/storage/fileStorage/containers?$select=id,displayName,description,containerTypeId,createdDateTime&$filter=containerTypeId eq ${SPE_CONFIG.CONTAINER_TYPE_ID}`,
      { headers: this.headers }
    );
    return response.data.value;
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
    const path = folderId ? `items/${folderId}:/${fileName}:/content` : `root:/${fileName}:/content`;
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
    return response.data.getUrl + "&nb=true";
  }
}
