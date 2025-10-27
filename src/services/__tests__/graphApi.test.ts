import { describe, it, expect, vi, beforeEach, type Mock } from 'vitest';
import axios from 'axios';
import { GraphApiService, Container, DriveItem } from '../graphApi';

// Mock axios
vi.mock('axios');
const mockedAxios = {
  get: axios.get as Mock,
  post: axios.post as Mock,
  put: axios.put as Mock,
  delete: axios.delete as Mock,
  patch: axios.patch as Mock,
};

// Mock logger
vi.mock('@/lib/logger', () => ({
  logger: {
    info: vi.fn(),
    warn: vi.fn(),
    error: vi.fn(),
    debug: vi.fn(),
  },
}));

// Mock SPE_CONFIG
vi.mock('@/config/spe', () => ({
  SPE_CONFIG: {
    CLIENT_ID: 'test-client-id',
    TENANT_ID: 'test-tenant-id',
    CONTAINER_TYPE_ID: 'test-container-type-id',
  },
  GRAPH_API_BASE: 'https://graph.microsoft.com/v1.0',
}));

describe('GraphApiService', () => {
  const mockToken = 'mock-access-token';
  let graphApi: GraphApiService;

  beforeEach(() => {
    graphApi = new GraphApiService(mockToken);
    vi.clearAllMocks();
  });

  describe('Container Operations', () => {
    describe('createContainer', () => {
      it('should create a container with name and description', async () => {
        const mockContainer: Container = {
          id: 'container-123',
          displayName: 'Test Container',
          description: 'Test Description',
          containerTypeId: 'test-container-type-id',
          createdDateTime: '2025-01-01T00:00:00Z',
        };

        mockedAxios.post.mockResolvedValueOnce({ data: mockContainer });
        mockedAxios.post.mockResolvedValueOnce({}); // Activation call

        const result = await graphApi.createContainer('Test Container', 'Test Description');

        expect(mockedAxios.post).toHaveBeenCalledWith(
          'https://graph.microsoft.com/v1.0/storage/fileStorage/containers',
          {
            displayName: 'Test Container',
            description: 'Test Description',
            containerTypeId: 'test-container-type-id',
          },
          expect.objectContaining({
            headers: expect.objectContaining({
              Authorization: `Bearer ${mockToken}`,
            }),
          })
        );

        expect(result).toEqual(mockContainer);
      });

      it('should create a container without description', async () => {
        const mockContainer: Container = {
          id: 'container-123',
          displayName: 'Test Container',
          containerTypeId: 'test-container-type-id',
          createdDateTime: '2025-01-01T00:00:00Z',
        };

        mockedAxios.post.mockResolvedValueOnce({ data: mockContainer });
        mockedAxios.post.mockResolvedValueOnce({}); // Activation call

        await graphApi.createContainer('Test Container');

        expect(mockedAxios.post).toHaveBeenCalledWith(
          expect.any(String),
          expect.not.objectContaining({
            description: expect.anything(),
          }),
          expect.any(Object)
        );
      });

      it('should retry on 429 throttling error', async () => {
        const mockContainer: Container = {
          id: 'container-123',
          displayName: 'Test Container',
          containerTypeId: 'test-container-type-id',
          createdDateTime: '2025-01-01T00:00:00Z',
        };

        // First call fails with 429, second succeeds (create), third succeeds (activate)
        mockedAxios.post
          .mockRejectedValueOnce({
            response: {
              status: 429,
              headers: { 'retry-after': '1' },
            },
          })
          .mockResolvedValueOnce({ data: mockContainer })
          .mockResolvedValueOnce({}); // Activation call

        const result = await graphApi.createContainer('Test Container');

        expect(mockedAxios.post).toHaveBeenCalledTimes(3); // create (retry) + create (success) + activate
        expect(result).toEqual(mockContainer);
      });
    });

    describe('listContainers', () => {
      it('should list containers and fetch details', async () => {
        const mockContainersList = {
          value: [
            { id: 'container-1', displayName: 'Container 1' },
            { id: 'container-2', displayName: 'Container 2' },
          ],
        };

        const mockContainer1: Container = {
          id: 'container-1',
          displayName: 'Container 1',
          description: 'Description 1',
          containerTypeId: 'test-container-type-id',
          createdDateTime: '2025-01-01T00:00:00Z',
        };

        const mockContainer2: Container = {
          id: 'container-2',
          displayName: 'Container 2',
          description: 'Description 2',
          containerTypeId: 'test-container-type-id',
          createdDateTime: '2025-01-02T00:00:00Z',
        };

        // Mock the list response (without descriptions)
        const mockListResponse = {
          data: {
            value: [
              { id: 'container-1', displayName: 'Container 1' },
              { id: 'container-2', displayName: 'Container 2' }
            ]
          }
        };

        // Mock individual container GET calls (with full details including description)
        const mockContainer1Response = { data: mockContainer1 };
        const mockContainer2Response = { data: mockContainer2 };

        mockedAxios.get
          .mockResolvedValueOnce(mockListResponse)  // List call
          .mockResolvedValueOnce(mockContainer1Response)  // Hydrate container 1
          .mockResolvedValueOnce(mockContainer2Response); // Hydrate container 2

        const result = await graphApi.listContainers();

        // Should call list API
        expect(mockedAxios.get).toHaveBeenCalledWith(
          expect.stringContaining('$filter=containerTypeId eq test-container-type-id'),
          expect.any(Object)
        );

        // Should call individual GET for each container to hydrate
        expect(mockedAxios.get).toHaveBeenCalledWith(
          expect.stringContaining('/storage/fileStorage/containers/container-1'),
          expect.any(Object)
        );
        expect(mockedAxios.get).toHaveBeenCalledWith(
          expect.stringContaining('/storage/fileStorage/containers/container-2'),
          expect.any(Object)
        );

        expect(result).toHaveLength(2);
        expect(result[0]).toEqual(mockContainer1);
        expect(result[1]).toEqual(mockContainer2);
      });
    });

    describe('deleteContainer', () => {
      it('should delete a container', async () => {
        mockedAxios.delete.mockResolvedValueOnce({});

        await graphApi.deleteContainer('container-123');

        expect(mockedAxios.delete).toHaveBeenCalledWith(
          'https://graph.microsoft.com/v1.0/storage/fileStorage/containers/container-123',
          expect.objectContaining({
            headers: expect.objectContaining({
              Authorization: `Bearer ${mockToken}`,
            }),
          })
        );
      });
    });
  });

  describe('File Operations', () => {
    describe('uploadFile', () => {
      it('should upload small file (<= 4MB) using simple upload', async () => {
        const mockFile = new File(['test content'], 'test.txt', { type: 'text/plain' });
        Object.defineProperty(mockFile, 'size', { value: 100 }); // 100 bytes

        const mockDriveItem: DriveItem = {
          id: 'item-123',
          name: 'test.txt',
          webUrl: 'https://example.com/test.txt',
          createdDateTime: '2025-01-01T00:00:00Z',
          lastModifiedDateTime: '2025-01-01T00:00:00Z',
        };

        // After optimization: no file existence check, using @microsoft.graph.conflictBehavior=rename
        mockedAxios.put.mockResolvedValueOnce({ data: mockDriveItem });

        const result = await graphApi.uploadFile('drive-123', 'test.txt', mockFile);

        expect(mockedAxios.put).toHaveBeenCalledWith(
          expect.stringContaining('/root:/test.txt:/content'),
          mockFile,
          expect.objectContaining({
            headers: expect.objectContaining({
              Authorization: `Bearer ${mockToken}`,
              'Content-Type': 'text/plain',
            }),
          })
        );
        // Verify auto-rename parameter is included
        expect(mockedAxios.put).toHaveBeenCalledWith(
          expect.stringContaining('@microsoft.graph.conflictBehavior=rename'),
          expect.anything(),
          expect.anything()
        );

        expect(result).toEqual(mockDriveItem);
      });

      it('should use @microsoft.graph.conflictBehavior=rename for duplicates', async () => {
        const mockFile = new File(['test content'], 'test.txt', { type: 'text/plain' });
        Object.defineProperty(mockFile, 'size', { value: 100 });

        // Graph API auto-renames if file exists (returns renamed file)
        const mockDriveItem: DriveItem = {
          id: 'item-123',
          name: 'test 1.txt', // Graph API renamed it
          webUrl: 'https://example.com/test 1.txt',
          createdDateTime: '2025-01-01T00:00:00Z',
          lastModifiedDateTime: '2025-01-01T00:00:00Z',
        };

        // After optimization: no manual duplicate checking
        mockedAxios.put.mockResolvedValueOnce({ data: mockDriveItem });

        const result = await graphApi.uploadFile('drive-123', 'test.txt', mockFile);

        // Verify request includes auto-rename parameter
        expect(mockedAxios.put).toHaveBeenCalledWith(
          expect.stringContaining('@microsoft.graph.conflictBehavior=rename'),
          mockFile,
          expect.any(Object)
        );

        // Graph API handles renaming server-side
        expect(result).toEqual(mockDriveItem);
      });

      it('should use resumable upload for large file (> 4MB)', async () => {
        const mockFile = new File(['x'.repeat(10 * 1024 * 1024)], 'large.pdf', {
          type: 'application/pdf',
        });
        Object.defineProperty(mockFile, 'size', { value: 10 * 1024 * 1024 }); // 10MB

        const mockDriveItem: DriveItem = {
          id: 'item-123',
          name: 'large.pdf',
          webUrl: 'https://example.com/large.pdf',
          createdDateTime: '2025-01-01T00:00:00Z',
          lastModifiedDateTime: '2025-01-01T00:00:00Z',
        };

        // After optimization: no file existence check
        // Mock upload session creation with auto-rename
        mockedAxios.post.mockResolvedValueOnce({
          data: { uploadUrl: 'https://upload.microsoft.com/session-123' },
        });
        // Mock chunked upload (final chunk returns 201)
        mockedAxios.put.mockResolvedValueOnce({ status: 201, data: mockDriveItem });

        const result = await graphApi.uploadFile('drive-123', 'large.pdf', mockFile);

        expect(mockedAxios.post).toHaveBeenCalledWith(
          expect.stringContaining('/createUploadSession'),
          expect.objectContaining({
            item: {
              '@microsoft.graph.conflictBehavior': 'rename', // After optimization: auto-rename
              name: 'large.pdf',
            },
          }),
          expect.any(Object)
        );

        expect(mockedAxios.put).toHaveBeenCalledWith(
          'https://upload.microsoft.com/session-123',
          expect.any(Blob),
          expect.objectContaining({
            headers: expect.objectContaining({
              'Content-Range': expect.stringContaining('bytes'),
            }),
          })
        );

        expect(result).toEqual(mockDriveItem);
      });
    });

    describe('listFiles', () => {
      it('should list files in a folder', async () => {
        const mockItems: DriveItem[] = [
          {
            id: 'item-1',
            name: 'file1.txt',
            webUrl: 'https://example.com/file1.txt',
            createdDateTime: '2025-01-01T00:00:00Z',
            lastModifiedDateTime: '2025-01-01T00:00:00Z',
          },
          {
            id: 'item-2',
            name: 'folder1',
            webUrl: 'https://example.com/folder1',
            folder: { childCount: 5 },
            createdDateTime: '2025-01-01T00:00:00Z',
            lastModifiedDateTime: '2025-01-01T00:00:00Z',
          },
        ];

        mockedAxios.get.mockResolvedValueOnce({ data: { value: mockItems } });

        const result = await graphApi.listFiles('drive-123', 'root');

        expect(mockedAxios.get).toHaveBeenCalledWith(
          expect.stringContaining('/drives/drive-123/root/children'),
          expect.any(Object)
        );
        // After optimization: verify $select parameter is used
        expect(mockedAxios.get).toHaveBeenCalledWith(
          expect.stringContaining('$select=id,name,webUrl,folder,file,size,createdDateTime,lastModifiedDateTime,lastModifiedBy,createdBy,parentReference'),
          expect.any(Object)
        );
        expect(mockedAxios.get).toHaveBeenCalledWith(
          expect.stringContaining('$top=200'),
          expect.any(Object)
        );

        expect(result).toEqual(mockItems);
      });
    });
  });

  describe('Recycle Bin Operations', () => {
    describe('restoreRecycleBinItems', () => {
      it('should restore items from recycle bin', async () => {
        const mockResponse = {
          value: [{ id: 'item-1' }, { id: 'item-2' }],
        };

        mockedAxios.post.mockResolvedValueOnce({ data: mockResponse });

        const result = await graphApi.restoreRecycleBinItems('container-123', [
          'item-1',
          'item-2',
        ]);

        expect(mockedAxios.post).toHaveBeenCalledWith(
          expect.stringContaining('/recycleBin/items/restore'),
          { ids: ['item-1', 'item-2'] },
          expect.any(Object)
        );

        expect(result).toEqual(mockResponse);
      });
    });

    describe('permanentlyDeleteRecycleBinItems', () => {
      it('should permanently delete items from recycle bin', async () => {
        mockedAxios.post.mockResolvedValueOnce({});

        await graphApi.permanentlyDeleteRecycleBinItems('container-123', ['item-1']);

        expect(mockedAxios.post).toHaveBeenCalledWith(
          expect.stringContaining('/recycleBin/items/delete'),
          { ids: ['item-1'] },
          expect.any(Object)
        );
      });
    });
  });

  describe('Permission Operations', () => {
    describe('addContainerPermission', () => {
      it('should add container permission', async () => {
        const mockPermission = {
          id: 'perm-123',
          roles: ['writer'],
          grantedToV2: {
            user: {
              id: 'user-123',
              displayName: 'Test User',
              email: 'test@example.com',
            },
          },
        };

        mockedAxios.post.mockResolvedValueOnce({ data: mockPermission });

        const result = await graphApi.addContainerPermission(
          'container-123',
          'test@example.com',
          'writer'
        );

        expect(mockedAxios.post).toHaveBeenCalledWith(
          expect.stringContaining('/permissions'),
          {
            roles: ['writer'],
            grantedToV2: {
              user: {
                userPrincipalName: 'test@example.com',
              },
            },
          },
          expect.any(Object)
        );

        expect(result).toEqual(mockPermission);
      });
    });

    describe('listContainerPermissions', () => {
      it('should list all permissions for a container', async () => {
        const mockPermissions = [
          {
            id: 'perm-1',
            roles: ['owner'],
            grantedToV2: {
              user: {
                id: 'user-1',
                displayName: 'Owner User',
                email: 'owner@example.com',
              },
            },
          },
          {
            id: 'perm-2',
            roles: ['writer'],
            grantedToV2: {
              user: {
                id: 'user-2',
                displayName: 'Writer User',
                email: 'writer@example.com',
              },
            },
          },
        ];

        mockedAxios.get.mockResolvedValueOnce({ data: { value: mockPermissions } });

        const result = await graphApi.listContainerPermissions('container-123');

        expect(mockedAxios.get).toHaveBeenCalledWith(
          expect.stringContaining('/storage/fileStorage/containers/container-123/permissions'),
          expect.any(Object)
        );

        expect(result).toEqual(mockPermissions);
        expect(result).toHaveLength(2);
      });
    });

    describe('updateContainerPermission', () => {
      it('should update permission role', async () => {
        const mockUpdatedPermission = {
          id: 'perm-123',
          roles: ['manager'],
        };

        mockedAxios.patch.mockResolvedValueOnce({ data: mockUpdatedPermission });

        const result = await graphApi.updateContainerPermission(
          'container-123',
          'perm-123',
          'manager'
        );

        expect(mockedAxios.patch).toHaveBeenCalledWith(
          expect.stringContaining('/permissions/perm-123'),
          { roles: ['manager'] },
          expect.any(Object)
        );

        expect(result.roles).toEqual(['manager']);
      });
    });

    describe('deleteContainerPermission', () => {
      it('should remove permission from container', async () => {
        mockedAxios.delete.mockResolvedValueOnce({});

        await graphApi.deleteContainerPermission('container-123', 'perm-456');

        expect(mockedAxios.delete).toHaveBeenCalledWith(
          expect.stringContaining('/containers/container-123/permissions/perm-456'),
          expect.any(Object)
        );
      });
    });
  });

  describe('File Management Operations', () => {
    describe('deleteItem', () => {
      it('should delete a file or folder', async () => {
        mockedAxios.delete.mockResolvedValueOnce({});

        await graphApi.deleteItem('drive-123', 'item-456');

        expect(mockedAxios.delete).toHaveBeenCalledWith(
          expect.stringContaining('/drives/drive-123/items/item-456'),
          expect.any(Object)
        );
      });
    });

    describe('renameItem', () => {
      it('should rename a file', async () => {
        const mockRenamedItem: DriveItem = {
          id: 'item-123',
          name: 'renamed-file.pdf',
          webUrl: 'https://example.com/renamed-file.pdf',
          createdDateTime: '2025-01-01T00:00:00Z',
          lastModifiedDateTime: '2025-01-24T00:00:00Z',
        };

        mockedAxios.patch.mockResolvedValueOnce({ data: mockRenamedItem });

        const result = await graphApi.renameItem('drive-123', 'item-123', 'renamed-file.pdf');

        expect(mockedAxios.patch).toHaveBeenCalledWith(
          expect.stringContaining('/drives/drive-123/items/item-123'),
          { name: 'renamed-file.pdf' },
          expect.any(Object)
        );

        expect(result.name).toBe('renamed-file.pdf');
      });
    });

    describe('downloadFile', () => {
      it('should create blob URL for downloaded file', async () => {
        const mockBlobData = new Blob(['file content'], { type: 'application/pdf' });
        const mockBlobUrl = 'blob:http://localhost/mock-blob-url';

        // Mock URL.createObjectURL
        global.URL.createObjectURL = vi.fn(() => mockBlobUrl);

        mockedAxios.get.mockResolvedValueOnce({
          data: mockBlobData,
        });

        const result = await graphApi.downloadFile('drive-123', 'item-456');

        expect(mockedAxios.get).toHaveBeenCalledWith(
          expect.stringContaining('/drives/drive-123/items/item-456/content'),
          expect.objectContaining({
            responseType: 'blob',
          })
        );

        expect(global.URL.createObjectURL).toHaveBeenCalledWith(expect.any(Blob));
        expect(result).toBe(mockBlobUrl);
      });
    });

    describe('copyItem', () => {
      it('should copy item to another location and return status URL', async () => {
        const mockStatusUrl = 'https://graph.microsoft.com/v1.0/monitoring/status-123';

        mockedAxios.post.mockResolvedValueOnce({
          data: {},
          headers: { location: mockStatusUrl },
        });

        const result = await graphApi.copyItem(
          'drive-123',
          'item-456',
          'folder-101'
        );

        expect(mockedAxios.post).toHaveBeenCalledWith(
          expect.stringContaining('/drives/drive-123/items/item-456/copy'),
          expect.objectContaining({
            parentReference: expect.objectContaining({
              driveId: 'drive-123',
              id: 'folder-101',
            }),
          }),
          expect.any(Object)
        );

        expect(result).toEqual({
          id: 'item-456',
          statusUrl: mockStatusUrl,
        });
      });
    });

    describe('moveItem', () => {
      it('should move item to another location', async () => {
        const mockMovedItem: DriveItem = {
          id: 'item-456',
          name: 'moved-file.pdf',
          webUrl: 'https://example.com/new-location/moved-file.pdf',
          createdDateTime: '2025-01-01T00:00:00Z',
          lastModifiedDateTime: '2025-01-24T00:00:00Z',
        };

        mockedAxios.patch.mockResolvedValueOnce({ data: mockMovedItem });

        const result = await graphApi.moveItem(
          'drive-123',
          'item-456',
          'target-drive-789',
          'folder-101'
        );

        expect(mockedAxios.patch).toHaveBeenCalledWith(
          expect.stringContaining('/drives/drive-123/items/item-456'),
          expect.objectContaining({
            parentReference: expect.any(Object),
          }),
          expect.any(Object)
        );

        expect(result).toEqual(mockMovedItem);
      });
    });

    describe('createFolder', () => {
      it('should create a new folder', async () => {
        const mockFolder: DriveItem = {
          id: 'folder-new',
          name: '2024 Reports',
          folder: { childCount: 0 },
          webUrl: 'https://example.com/2024 Reports',
          createdDateTime: '2025-01-24T00:00:00Z',
          lastModifiedDateTime: '2025-01-24T00:00:00Z',
        };

        mockedAxios.post.mockResolvedValueOnce({ data: mockFolder });

        const result = await graphApi.createFolder('drive-123', '2024 Reports');

        expect(mockedAxios.post).toHaveBeenCalledWith(
          expect.stringContaining('/drives/drive-123/root/children'),
          expect.objectContaining({
            name: '2024 Reports',
            folder: {},
          }),
          expect.any(Object)
        );

        expect(result.name).toBe('2024 Reports');
        expect(result.folder).toBeDefined();
      });
    });

    describe('createNewFile', () => {
      it('should create a new blank Office file', async () => {
        const mockNewFile: DriveItem = {
          id: 'file-new',
          name: 'New Document.docx',
          file: { mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' },
          webUrl: 'https://example.com/New Document.docx',
          createdDateTime: '2025-01-24T00:00:00Z',
          lastModifiedDateTime: '2025-01-24T00:00:00Z',
        };

        mockedAxios.post.mockResolvedValueOnce({ data: mockNewFile });

        const result = await graphApi.createNewFile(
          'drive-123',
          'New Document.docx'
        );

        expect(mockedAxios.post).toHaveBeenCalledWith(
          expect.stringContaining('/drives/drive-123/items/root/children'),
          expect.objectContaining({
            name: 'New Document.docx',
            file: {},
          }),
          expect.any(Object)
        );

        expect(result.name).toBe('New Document.docx');
      });
    });
  });

  describe('Item Permission Operations', () => {
    describe('listItemPermissions', () => {
      it('should list permissions for a file', async () => {
        const mockPermissions = [
          {
            id: 'perm-1',
            roles: ['write'],
            grantedToV2: {
              user: {
                displayName: 'Test User',
                email: 'test@example.com',
              },
            },
          },
        ];

        mockedAxios.get.mockResolvedValueOnce({ data: { value: mockPermissions } });

        const result = await graphApi.listItemPermissions('drive-123', 'item-456');

        expect(mockedAxios.get).toHaveBeenCalledWith(
          expect.stringContaining('/drives/drive-123/items/item-456/permissions'),
          expect.any(Object)
        );

        expect(result).toEqual(mockPermissions);
      });
    });

    describe('addItemPermission', () => {
      it('should add permission to a file', async () => {
        const mockPermission = {
          id: 'perm-new',
          roles: ['write'],
          grantedToV2: {
            user: {
              displayName: 'New User',
              email: 'newuser@example.com',
            },
          },
        };

        mockedAxios.post.mockResolvedValueOnce({
          data: { value: [mockPermission] },
        });

        const result = await graphApi.addItemPermission(
          'drive-123',
          'item-456',
          'newuser@example.com',
          'write'
        );

        expect(mockedAxios.post).toHaveBeenCalledWith(
          expect.stringContaining('/drives/drive-123/items/item-456/invite'),
          expect.objectContaining({
            recipients: expect.arrayContaining([
              expect.objectContaining({ email: 'newuser@example.com' }),
            ]),
            roles: ['write'],
          }),
          expect.any(Object)
        );

        expect(result).toEqual(mockPermission);
      });
    });

    describe('deleteItemPermission', () => {
      it('should remove permission from a file', async () => {
        mockedAxios.delete.mockResolvedValueOnce({});

        await graphApi.deleteItemPermission('drive-123', 'item-456', 'perm-789');

        expect(mockedAxios.delete).toHaveBeenCalledWith(
          expect.stringContaining('/drives/drive-123/items/item-456/permissions/perm-789'),
          expect.any(Object)
        );
      });
    });
  });

  describe('Container Management', () => {
    describe('updateContainer', () => {
      it('should update container name and description', async () => {
        const mockUpdatedContainer: Container = {
          id: 'container-123',
          displayName: 'Updated Name',
          description: 'Updated Description',
          containerTypeId: 'test-container-type-id',
          createdDateTime: '2025-01-01T00:00:00Z',
        };

        mockedAxios.patch.mockResolvedValueOnce({ data: mockUpdatedContainer });

        const result = await graphApi.updateContainer(
          'container-123',
          'Updated Name',
          'Updated Description'
        );

        expect(mockedAxios.patch).toHaveBeenCalledWith(
          expect.stringContaining('/storage/fileStorage/containers/container-123'),
          expect.objectContaining({
            displayName: 'Updated Name',
            description: 'Updated Description',
          }),
          expect.any(Object)
        );

        expect(result.displayName).toBe('Updated Name');
        expect(result.description).toBe('Updated Description');
      });
    });

    describe('searchContainers', () => {
      it('should search containers by query', async () => {
        const allContainers: Container[] = [
          {
            id: 'container-1',
            displayName: 'Marketing Documents',
            description: 'Marketing team files',
            containerTypeId: 'test-type',
            createdDateTime: '2025-01-01T00:00:00Z',
          },
          {
            id: 'container-2',
            displayName: 'Sales Reports',
            description: 'Sales data',
            containerTypeId: 'test-type',
            createdDateTime: '2025-01-02T00:00:00Z',
          },
          {
            id: 'container-3',
            displayName: 'HR Files',
            description: 'Human resources',
            containerTypeId: 'test-type',
            createdDateTime: '2025-01-03T00:00:00Z',
          },
        ];

        // Mock list call + individual GET calls for hydration
        mockedAxios.get
          .mockResolvedValueOnce({
            data: {
              value: [
                { id: 'container-1', displayName: 'Marketing Documents' },
                { id: 'container-2', displayName: 'Sales Reports' },
                { id: 'container-3', displayName: 'HR Files' }
              ]
            }
          })
          .mockResolvedValueOnce({ data: allContainers[0] })
          .mockResolvedValueOnce({ data: allContainers[1] })
          .mockResolvedValueOnce({ data: allContainers[2] });

        const result = await graphApi.searchContainers('marketing');

        expect(result).toHaveLength(1);
        expect(result[0].displayName).toBe('Marketing Documents');
      });
    });
  });

  describe('Recycle Bin', () => {
    describe('listRecycleBinItems', () => {
      it('should list items in recycle bin', async () => {
        const mockRecycledItems = [
          {
            id: 'deleted-1',
            name: 'deleted-file.pdf',
            size: 1024,
            deletedDateTime: '2025-01-20T00:00:00Z',
            deletedBy: {
              user: {
                displayName: 'Test User',
                email: 'test@example.com',
              },
            },
          },
          {
            id: 'deleted-2',
            name: 'old-folder',
            folder: { childCount: 3 },
            deletedDateTime: '2025-01-19T00:00:00Z',
          },
        ];

        mockedAxios.get.mockResolvedValueOnce({ data: { value: mockRecycledItems } });

        const result = await graphApi.listRecycleBinItems('container-123');

        expect(mockedAxios.get).toHaveBeenCalledWith(
          expect.stringContaining('/storage/fileStorage/containers/container-123/recycleBin/items'),
          expect.any(Object)
        );

        expect(result).toHaveLength(2);
        expect(result[0].name).toBe('deleted-file.pdf');
      });
    });
  });

  describe('Search and Details', () => {
    describe('searchItems', () => {
      it('should search files in a drive', async () => {
        const mockSearchResults: DriveItem[] = [
          {
            id: 'item-1',
            name: 'report-2024.pdf',
            size: 2048,
            webUrl: 'https://example.com/report-2024.pdf',
            createdDateTime: '2025-01-01T00:00:00Z',
            lastModifiedDateTime: '2025-01-01T00:00:00Z',
          },
          {
            id: 'item-2',
            name: 'report-summary.docx',
            size: 1024,
            webUrl: 'https://example.com/report-summary.docx',
            createdDateTime: '2025-01-02T00:00:00Z',
            lastModifiedDateTime: '2025-01-02T00:00:00Z',
          },
        ];

        mockedAxios.get.mockResolvedValueOnce({ data: { value: mockSearchResults } });

        const result = await graphApi.searchItems('drive-123', 'report');

        expect(mockedAxios.get).toHaveBeenCalledWith(
          expect.stringContaining("/drives/drive-123/root/search(q='report')"),
          expect.any(Object)
        );

        expect(result).toHaveLength(2);
      });
    });

    describe('getItemDetails', () => {
      it('should get detailed information about a file', async () => {
        const mockDetails: DriveItem = {
          id: 'item-123',
          name: 'document.pdf',
          size: 4096,
          webUrl: 'https://example.com/document.pdf',
          createdDateTime: '2025-01-01T00:00:00Z',
          lastModifiedDateTime: '2025-01-24T00:00:00Z',
          lastModifiedBy: {
            user: {
              displayName: 'John Doe',
              email: 'john@example.com',
            },
          },
        };

        mockedAxios.get.mockResolvedValueOnce({ data: mockDetails });

        const result = await graphApi.getItemDetails('drive-123', 'item-123');

        expect(mockedAxios.get).toHaveBeenCalledWith(
          expect.stringContaining('/drives/drive-123/items/item-123'),
          expect.any(Object)
        );

        expect(result).toEqual(mockDetails);
      });
    });
  });

  describe('Preview and Office Integration', () => {
    describe('getPreviewUrl', () => {
      it('should get preview URL with nb=true parameter', async () => {
        const mockPreview = {
          getUrl: 'https://preview.office.com/file.pdf',
        };

        mockedAxios.post.mockResolvedValueOnce({ data: mockPreview });

        const result = await graphApi.getPreviewUrl('drive-123', 'item-456');

        expect(mockedAxios.post).toHaveBeenCalledWith(
          expect.stringContaining('/drives/drive-123/items/item-456/preview'),
          {},
          expect.any(Object)
        );

        // Verify nb=true parameter is added
        expect(result).toContain('https://preview.office.com/file.pdf');
        expect(result).toContain('nb=true');
      });
    });

    describe('getDirectFileUrl', () => {
      it('should construct direct SharePoint Embedded file URL', async () => {
        const mockItem = {
          id: 'item-456',
          name: 'document.pdf',
          webUrl: 'https://contoso.sharepoint.com/sites/container/document.pdf',
          parentReference: {
            driveId: 'drive-123',
            path: '/drive/root:/Documents',
          },
        };

        mockedAxios.get.mockResolvedValueOnce({
          data: mockItem,
        });

        const result = await graphApi.getDirectFileUrl('drive-123', 'item-456');

        expect(mockedAxios.get).toHaveBeenCalledWith(
          expect.stringContaining('/drives/drive-123/items/item-456'),
          expect.any(Object)
        );

        // Verify constructed URL format
        expect(result).toContain('https://contoso.sharepoint.com/contentstorage/drive-123');
        expect(result).toContain('/Documents/document.pdf');
      });
    });

    describe('getOfficeWebAppUrl', () => {
      it('should get Office web app URL for editing', async () => {
        const mockItem: DriveItem = {
          id: 'item-123',
          name: 'document.docx',
          webUrl: 'https://sharepoint.com/file.docx',
          createdDateTime: '2025-01-01T00:00:00Z',
          lastModifiedDateTime: '2025-01-01T00:00:00Z',
        };

        mockedAxios.get.mockResolvedValueOnce({ data: mockItem });

        const result = await graphApi.getOfficeWebAppUrl('drive-123', 'item-123');

        expect(result).toContain('sharepoint.com');
      });
    });
  });
});
