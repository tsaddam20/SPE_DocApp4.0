import { useState, useEffect, useCallback } from "react";
import { useParams, useLocation, useNavigate } from "react-router-dom";
import { DriveItem } from "@/services/graphApi";
import { Header } from "@/components/Header";
import { logError, showErrorToast, showSuccessToast } from "@/lib/errorHandler";
import { Loader2, File as FileIcon, Trash2 } from "lucide-react";
import { useGraphApi } from "@/hooks/useGraphApi";
import { Button } from "@/components/ui/button";
import {
  Dialog,
  DialogContent,
  DialogDescription,
  DialogFooter,
  DialogHeader,
  DialogTitle,
} from "@/components/ui/dialog";
import { PermissionsDialog } from "@/components/PermissionsDialog";
import { useContainerNavigation } from "@/hooks/useContainerNavigation";
import { useFileSearch, filterItemsByQuery } from "@/hooks/useFileSearch";
import { useFileOperations } from "@/hooks/useFileOperations";
import { useContainerRole } from "@/hooks/useContainerRole";
import { validatePreviewUrl, isOfficeFile } from "@/lib/fileUtils";
import {
  Breadcrumb,
  SearchBar,
  ActionBar,
  FileList,
  UploadDialog,
  FolderDialog,
  RenameDialog,
  DeleteDialog,
  CopyMoveDialog,
  FileDetailsDialog,
  PreviewDialog,
  NewFileDialog,
} from "@/components/container-browser";
import { RecycleBinDialog } from "@/components/RecycleBinDialog";

export const ContainerBrowser = () => {
  const { containerId } = useParams<{ containerId: string }>();
  const location = useLocation();
  const navigate = useNavigate();
  const { getGraphApi } = useGraphApi();

  const containerName = location.state?.containerName || "Container";
  const [items, setItems] = useState<DriveItem[]>([]);
  const [loading, setLoading] = useState(true);

  // Role-based access control - fetch once for entire container
  const { role, loading: roleLoading, canEdit, canManagePermissions } = useContainerRole(containerId);

  // Show loading spinner if EITHER files or permissions are still loading
  const isLoading = loading || roleLoading;

  // Navigation hook
  const { path, currentFolderId, navigateToFolder, navigateToPath } =
    useContainerNavigation(containerName);

  // File operations hook
  const fileOps = useFileOperations(containerId);

  // Dialog states
  const [uploadDialogOpen, setUploadDialogOpen] = useState(false);
  const [folderDialogOpen, setFolderDialogOpen] = useState(false);
  const [renameDialogOpen, setRenameDialogOpen] = useState(false);
  const [deleteDialogOpen, setDeleteDialogOpen] = useState(false);
  const [copyMoveDialogOpen, setCopyMoveDialogOpen] = useState(false);
  const [detailsDialogOpen, setDetailsDialogOpen] = useState(false);
  const [previewDialogOpen, setPreviewDialogOpen] = useState(false);
  const [newFileDialogOpen, setNewFileDialogOpen] = useState(false);
  const [permissionsDialogOpen, setPermissionsDialogOpen] = useState(false);
  const [recycleBinDialogOpen, setRecycleBinDialogOpen] = useState(false);
  const [bulkDeleteDialogOpen, setBulkDeleteDialogOpen] = useState(false);

  // Item states
  const [selectedItem, setSelectedItem] = useState<DriveItem | null>(null);
  const [selectedItems, setSelectedItems] = useState<string[]>([]);
  const [renamingItem, setRenamingItem] = useState<DriveItem | null>(null);
  const [itemToDelete, setItemToDelete] = useState<DriveItem | null>(null);
  const [copyMoveItem, setCopyMoveItem] = useState<DriveItem | null>(null);
  const [detailsItem, setDetailsItem] = useState<DriveItem | null>(null);
  const [previewItem, setPreviewItem] = useState<DriveItem | null>(null);

  // Other states
  const [copyMoveMode, setCopyMoveMode] = useState<"copy" | "move">("copy");
  const [previewUrl, setPreviewUrl] = useState<string>("");
  const [newFileType, setNewFileType] = useState<string | null>(null);

  const loadItems = useCallback(async (folderId: string = "root") => {
    if (!containerId) return;

    try {
      setLoading(true);
      const graphApi = await getGraphApi();
      const driveItems = await graphApi.listFiles(containerId, folderId);
      setItems(driveItems);
    } catch (error) {
      logError("Failed to load items", error, { containerId, folderId });
      showErrorToast(error);
    } finally {
      setLoading(false);
    }
  }, [containerId, getGraphApi]);

  // Load items only on initial mount
  useEffect(() => {
    if (containerId) {
      loadItems();
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [containerId]);

  // Search functionality
  const handleSearch = useCallback(async (query: string) => {
    if (!containerId || !query.trim()) return;

    try {
      const graphApi = await getGraphApi();
      const allItems = await graphApi.listFiles(containerId, currentFolderId);
      const filteredItems = filterItemsByQuery(allItems, query);
      setItems(filteredItems);
    } catch (error) {
      logError("Search failed", error, { containerId, query });
      showErrorToast(error);
    }
  }, [containerId, getGraphApi, currentFolderId]);

  const handleClearSearch = useCallback(() => {
    loadItems(currentFolderId);
  }, [loadItems, currentFolderId]);

  const { searchQuery, setSearchQuery, searching, clearSearch } =
    useFileSearch({
      onSearch: handleSearch,
      onClear: handleClearSearch,
    });

  // Folder operations
  const openFolder = (folder: DriveItem) => {
    const newFolderId = navigateToFolder(folder.id, folder.name);
    loadItems(newFolderId);
  };

  const handleNavigateToPath = (index: number) => {
    const newFolderId = navigateToPath(index);
    loadItems(newFolderId);
  };

  const handleNavigateHome = () => {
    navigate("/dashboard");
  };

  // File operations
  const openItem = async (item: DriveItem) => {
    if (item.folder) {
      openFolder(item);
      return;
    }

    const url = isOfficeFile(item)
      ? await fileOps.getOfficeWebAppUrl(item.id)
      : await fileOps.getPreviewUrl(item.id);

    if (url && validatePreviewUrl(url)) {
      window.open(url, "_blank", "noopener,noreferrer");
    } else if (url) {
      throw new Error("URL is not from a trusted domain");
    }
  };

  const handlePreview = async (item: DriveItem, e: React.MouseEvent) => {
    e.stopPropagation();
    const url = await fileOps.getPreviewUrl(item.id);

    if (url && validatePreviewUrl(url)) {
      setPreviewUrl(url);
      setPreviewItem(item);
      setPreviewDialogOpen(true);
    }
  };

  const handleShowDetails = async (item: DriveItem, e: React.MouseEvent) => {
    e.stopPropagation();
    const details = await fileOps.getItemDetails(item.id);
    if (details) {
      setDetailsItem(details);
      setDetailsDialogOpen(true);
    }
  };

  const handleManagePermissions = (item: DriveItem, e: React.MouseEvent) => {
    e.stopPropagation();
    setSelectedItem(item);
    setPermissionsDialogOpen(true);
  };

  const handleRenameItem = (item: DriveItem, e: React.MouseEvent) => {
    e.stopPropagation();
    setRenamingItem(item);
    setRenameDialogOpen(true);
  };

  const handleDeleteItem = (item: DriveItem, e: React.MouseEvent) => {
    e.stopPropagation();
    setItemToDelete(item);
    setDeleteDialogOpen(true);
  };

  const handleCopyMove = (
    item: DriveItem,
    mode: "copy" | "move",
    e: React.MouseEvent
  ) => {
    e.stopPropagation();
    setCopyMoveItem(item);
    setCopyMoveMode(mode);
    setCopyMoveDialogOpen(true);
  };

  const handleCreateNewFile = (fileType: string) => {
    setNewFileType(fileType);
    setNewFileDialogOpen(true);
  };

  const handleBulkDelete = () => {
    if (selectedItems.length > 0) {
      setBulkDeleteDialogOpen(true);
    }
  };

  const handleBulkDeleteConfirm = async () => {
    if (!containerId) return;

    try {
      const graphApi = await getGraphApi();
      await graphApi.bulkDeleteItems(containerId, selectedItems);

      setBulkDeleteDialogOpen(false);
      setSelectedItems([]);
      loadItems(currentFolderId);

      showSuccessToast(
        "Items deleted",
        `Successfully deleted ${selectedItems.length} item${selectedItems.length !== 1 ? 's' : ''}`
      );
    } catch (error) {
      logError("Bulk delete failed", error, { containerId, itemCount: selectedItems.length });
      showErrorToast(error);
    }
  };

  return (
    <div className="min-h-screen flex flex-col bg-background">
      <Header />

      <main className="flex-1 container mx-auto px-6 py-8">
        <Breadcrumb
          path={path}
          onNavigateHome={handleNavigateHome}
          onNavigateToPath={handleNavigateToPath}
        />

        <div className="mb-6 flex items-center justify-between gap-4">
          <SearchBar
            searchQuery={searchQuery}
            onSearchChange={setSearchQuery}
            onClearSearch={clearSearch}
            searching={searching}
          />

          <div className="flex items-center gap-2">
            {selectedItems.length > 0 && canEdit && (
              <Button
                variant="destructive"
                onClick={handleBulkDelete}
              >
                <Trash2 className="h-4 w-4 mr-2" />
                Delete ({selectedItems.length})
              </Button>
            )}
            <ActionBar
              onCreateFolder={() => setFolderDialogOpen(true)}
              onUploadFiles={() => setUploadDialogOpen(true)}
              onCreateNewFile={handleCreateNewFile}
              onOpenRecycleBin={() => setRecycleBinDialogOpen(true)}
            />
          </div>
        </div>

        {isLoading ? (
          <div className="flex items-center justify-center py-16">
            <Loader2 className="h-8 w-8 animate-spin text-primary" />
          </div>
        ) : items.length === 0 ? (
          <div className="text-center py-16 border-2 border-dashed rounded-lg">
            <FileIcon className="h-16 w-16 text-muted-foreground mx-auto mb-4" />
            <p className="text-lg font-medium mb-2">No files yet</p>
            <p className="text-sm text-muted-foreground mb-6">
              Upload files or create folders to get started
            </p>
            <Button onClick={() => setUploadDialogOpen(true)}>
              Upload Files
            </Button>
          </div>
        ) : (
          <FileList
              items={items}
              userRole={role}
              canEdit={canEdit}
              canManagePermissions={canManagePermissions}
              selectedItems={selectedItems}
              onSelectionChange={setSelectedItems}
              onOpenFolder={openFolder}
              onOpenFile={openItem}
              onPreview={handlePreview}
              onDownload={(item, e) => {
                e.stopPropagation();
                fileOps.downloadFile(item);
              }}
              onRename={handleRenameItem}
              onDelete={handleDeleteItem}
              onManagePermissions={handleManagePermissions}
              onShowDetails={handleShowDetails}
              onCopyMove={handleCopyMove}
            />
        )}
      </main>

      {/* Dialogs */}
      <UploadDialog
        open={uploadDialogOpen}
        onOpenChange={setUploadDialogOpen}
        onUpload={(files) =>
          fileOps.uploadFiles(files, currentFolderId, () => {
            setUploadDialogOpen(false);
            loadItems(currentFolderId);
          })
        }
        uploading={fileOps.uploading}
        uploadProgress={fileOps.uploadProgress}
      />

      <FolderDialog
        open={folderDialogOpen}
        onOpenChange={setFolderDialogOpen}
        onCreateFolder={(name) =>
          fileOps.createFolder(name, currentFolderId, () => {
            setFolderDialogOpen(false);
            loadItems(currentFolderId);
          })
        }
      />

      {renamingItem && (
        <RenameDialog
          open={renameDialogOpen}
          onOpenChange={setRenameDialogOpen}
          item={renamingItem}
          onRename={(name) =>
            fileOps.renameItem(renamingItem, name, () => {
              setRenameDialogOpen(false);
              setRenamingItem(null);
              loadItems(currentFolderId);
            })
          }
        />
      )}

      {itemToDelete && (
        <DeleteDialog
          open={deleteDialogOpen}
          onOpenChange={setDeleteDialogOpen}
          item={itemToDelete}
          onDelete={async () => {
            try {
              await fileOps.deleteItem(itemToDelete, () => {
                setDeleteDialogOpen(false);
                setItemToDelete(null);
                loadItems(currentFolderId);
              });
            } catch {
              // Error already handled in hook
            }
          }}
        />
      )}

      {copyMoveItem && (
        <CopyMoveDialog
          open={copyMoveDialogOpen}
          onOpenChange={setCopyMoveDialogOpen}
          item={copyMoveItem}
          mode={copyMoveMode}
          items={items}
          currentFolderId={currentFolderId}
          onCopyMove={(targetFolderId) =>
            fileOps.copyMoveItem(
              copyMoveItem,
              targetFolderId,
              copyMoveMode,
              currentFolderId,
              () => {
                setCopyMoveDialogOpen(false);
                setCopyMoveItem(null);
                loadItems(currentFolderId);
              }
            )
          }
        />
      )}

      {detailsItem && (
        <FileDetailsDialog
          open={detailsDialogOpen}
          onOpenChange={setDetailsDialogOpen}
          item={detailsItem}
        />
      )}

      {previewItem && previewUrl && (
        <PreviewDialog
          open={previewDialogOpen}
          onOpenChange={setPreviewDialogOpen}
          item={previewItem}
          previewUrl={previewUrl}
          onDownload={(e) => {
            e.stopPropagation();
            fileOps.downloadFile(previewItem);
          }}
        />
      )}

      {newFileType && (
        <NewFileDialog
          open={newFileDialogOpen}
          onOpenChange={setNewFileDialogOpen}
          fileType={newFileType}
          onCreateFile={(name) =>
            fileOps.createNewFile(name, newFileType, currentFolderId, () => {
              setNewFileDialogOpen(false);
              setNewFileType(null);
              loadItems(currentFolderId);
            })
          }
        />
      )}

      {selectedItem && containerId && (
        <PermissionsDialog
          open={permissionsDialogOpen}
          onOpenChange={setPermissionsDialogOpen}
          driveId={containerId}
          itemId={selectedItem.id}
          title={`Permissions for ${selectedItem.name}`}
          type="item"
        />
      )}

      {containerId && (
        <RecycleBinDialog
          open={recycleBinDialogOpen}
          onOpenChange={setRecycleBinDialogOpen}
          containerId={containerId}
          containerName={containerName}
        />
      )}

      {/* Bulk Delete Confirmation Dialog */}
      <Dialog open={bulkDeleteDialogOpen} onOpenChange={setBulkDeleteDialogOpen}>
        <DialogContent className="sm:max-w-md">
          <DialogHeader>
            <DialogTitle>Delete ({selectedItems.length})</DialogTitle>
            <DialogDescription>
              Are you sure you want to delete {selectedItems.length} selected item{selectedItems.length !== 1 ? 's' : ''}?
            </DialogDescription>
          </DialogHeader>
          <div className="py-4">
            <p className="text-sm text-muted-foreground">
              {selectedItems.length === 1
                ? "This item will be moved to the recycle bin and can be restored later."
                : "These items will be moved to the recycle bin and can be restored later."}
            </p>
          </div>
          <DialogFooter>
            <Button
              variant="outline"
              onClick={() => setBulkDeleteDialogOpen(false)}
            >
              Cancel
            </Button>
            <Button
              variant="destructive"
              onClick={handleBulkDeleteConfirm}
            >
              Delete ({selectedItems.length})
            </Button>
          </DialogFooter>
        </DialogContent>
      </Dialog>
    </div>
  );
};

export default ContainerBrowser;
