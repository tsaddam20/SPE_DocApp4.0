import { describe, it, expect, vi, beforeEach } from 'vitest';
import axios, { AxiosStatic } from 'axios';
import { GraphApiService, Container, DriveItem } from '../graphApi';

// Mock axios
vi.mock('axios');
const mockedAxios = vi.mocked(axios as AxiosStatic);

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

        mockedAxios.get
          .mockResolvedValueOnce({ data: mockContainersList })
          .mockResolvedValueOnce({ data: mockContainer1 })
          .mockResolvedValueOnce({ data: mockContainer2 });

        const result = await graphApi.listContainers();

        expect(mockedAxios.get).toHaveBeenCalledWith(
          expect.stringContaining('$filter=containerTypeId eq test-container-type-id'),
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

        // Mock file existence check (404 = doesn't exist)
        mockedAxios.get.mockRejectedValueOnce({ response: { status: 404 } });
        // Mock upload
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

        expect(result).toEqual(mockDriveItem);
      });

      it('should rename file if it already exists', async () => {
        const mockFile = new File(['test content'], 'test.txt', { type: 'text/plain' });
        Object.defineProperty(mockFile, 'size', { value: 100 });

        const mockDriveItem: DriveItem = {
          id: 'item-123',
          name: 'test (1).txt',
          webUrl: 'https://example.com/test (1).txt',
          createdDateTime: '2025-01-01T00:00:00Z',
          lastModifiedDateTime: '2025-01-01T00:00:00Z',
        };

        // First check: file exists (200)
        mockedAxios.get.mockResolvedValueOnce({ data: {} });
        // Second check: renamed file doesn't exist (404)
        mockedAxios.get.mockRejectedValueOnce({ response: { status: 404 } });
        // Upload
        mockedAxios.put.mockResolvedValueOnce({ data: mockDriveItem });

        const result = await graphApi.uploadFile('drive-123', 'test.txt', mockFile);

        expect(mockedAxios.put).toHaveBeenCalledWith(
          expect.stringContaining('/root:/test (1).txt:/content'),
          mockFile,
          expect.any(Object)
        );

        expect(result.name).toBe('test (1).txt');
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

        // Mock file existence check
        mockedAxios.get.mockRejectedValueOnce({ response: { status: 404 } });
        // Mock upload session creation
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
              '@microsoft.graph.conflictBehavior': 'fail',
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
  });
});
