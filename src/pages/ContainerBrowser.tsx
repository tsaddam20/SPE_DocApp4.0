import { useState, useEffect } from "react";
import { useParams, useLocation, useNavigate } from "react-router-dom";
import { useMsal } from "@azure/msal-react";
import { GraphApiService, DriveItem } from "@/services/graphApi";
import { graphScopes } from "@/config/msal";
import { formatDateTime, getErrorMessage } from "@/lib/utils";
import { useDebounce } from "@/hooks/useDebounce";
import { Header } from "@/components/Header";
import { logger } from "@/lib/logger";
import { Button } from "@/components/ui/button";
import { Dialog, DialogContent, DialogDescription, DialogFooter, DialogHeader, DialogTitle } from "@/components/ui/dialog";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import { Progress } from "@/components/ui/progress";
import {
  Folder,
  FileText,
  Image as ImageIcon,
  File as FileIcon,
  Loader2,
  Upload,
  FolderPlus,
  ChevronRight,
  Home,
  Eye,
  Shield,
  Trash2,
  MoreVertical,
  Download,
  Edit3,
  Copy,
  FolderInput,
  Info,
  FileSpreadsheet,
  Presentation,
  FileVideo,
  FileArchive,
  FileCode,
} from "lucide-react";
import { toast } from "@/hooks/use-toast";
import { PermissionsDialog } from "@/components/PermissionsDialog";
import {
  DropdownMenu,
  DropdownMenuContent,
  DropdownMenuItem,
  DropdownMenuTrigger,
} from "@/components/ui/dropdown-menu";

interface PathSegment {
  id: string;
  name: string;
}

export const ContainerBrowser = () => {
  const { containerId } = useParams<{ containerId: string }>();
  const location = useLocation();
  const navigate = useNavigate();
  const { instance, accounts } = useMsal();

  const containerName = location.state?.containerName || "Container";
  const [items, setItems] = useState<DriveItem[]>([]);
  const [loading, setLoading] = useState(true);
  const [uploadDialogOpen, setUploadDialogOpen] = useState(false);
  const [folderDialogOpen, setFolderDialogOpen] = useState(false);
  const [folderName, setFolderName] = useState("");
  const [uploading, setUploading] = useState(false);
  const [uploadProgress, setUploadProgress] = useState(0);
  const [selectedFiles, setSelectedFiles] = useState<File[]>([]);
  const [path, setPath] = useState<PathSegment[]>([{ id: "root", name: containerName }]);
  const [currentFolderId, setCurrentFolderId] = useState<string>("root");
  const [permissionsDialogOpen, setPermissionsDialogOpen] = useState(false);
  const [selectedItem, setSelectedItem] = useState<DriveItem | null>(null);
  const [renameDialogOpen, setRenameDialogOpen] = useState(false);
  const [renamingItem, setRenamingItem] = useState<DriveItem | null>(null);
  const [newItemName, setNewItemName] = useState("");
  const [copyMoveDialogOpen, setCopyMoveDialogOpen] = useState(false);
  const [copyMoveMode, setCopyMoveMode] = useState<"copy" | "move">("copy");
  const [copyMoveItem, setCopyMoveItem] = useState<DriveItem | null>(null);
  const [targetFolderId, setTargetFolderId] = useState<string>("root");
  const [detailsDialogOpen, setDetailsDialogOpen] = useState(false);
  const [detailsItem, setDetailsItem] = useState<DriveItem | null>(null);
  const [searchQuery, setSearchQuery] = useState("");
  const [searching, setSearching] = useState(false);
  const [deleteDialogOpen, setDeleteDialogOpen] = useState(false);
  const [itemToDelete, setItemToDelete] = useState<DriveItem | null>(null);
  const [deleting, setDeleting] = useState(false);
  const [previewDialogOpen, setPreviewDialogOpen] = useState(false);
  const [previewUrl, setPreviewUrl] = useState<string>("");
  const [previewItem, setPreviewItem] = useState<DriveItem | null>(null);

  // Debounce search query to avoid excessive API calls
  const debouncedSearchQuery = useDebounce(searchQuery, 500);

  const loadItems = async (folderId: string = "root") => {
    if (!containerId || !accounts[0]) return;

    try {
      setLoading(true);

      // Set active account if not already set
      if (!instance.getActiveAccount() && accounts[0]) {
        instance.setActiveAccount(accounts[0]);
      }

      const response = await instance.acquireTokenSilent({
        scopes: graphScopes.fileStorage,
        account: accounts[0],
      });

      const graphApi = new GraphApiService(response.accessToken);
      const driveItems = await graphApi.listFiles(containerId, folderId);
      setItems(driveItems);
    } catch (error) {
      logger.error("Failed to load items:", error);
      toast({
        variant: "destructive",
        title: "Error",
        description: "Failed to load files",
      });
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    if (accounts[0]) {
      loadItems();
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [accounts]);

  // Handle browser back/forward buttons
  useEffect(() => {
    const handlePopState = (event: PopStateEvent) => {
      if (event.state?.path && event.state?.folderId) {
        setPath(event.state.path);
        setCurrentFolderId(event.state.folderId);
        loadItems(event.state.folderId);
      }
    };

    window.addEventListener('popstate', handlePopState);
    return () => window.removeEventListener('popstate', handlePopState);
  }, []);

  // Automatic debounced search
  useEffect(() => {
    if (debouncedSearchQuery.trim()) {
      handleSearch();
    } else if (searchQuery === "") {
      // Clear search when input is cleared
      loadItems(currentFolderId);
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [debouncedSearchQuery]);

  const handleFileSelect = (e: React.ChangeEvent<HTMLInputElement>) => {
    if (e.target.files) {
      setSelectedFiles(Array.from(e.target.files));
    }
  };

  const handleUpload = async () => {
    if (!containerId || selectedFiles.length === 0) return;

    try {
      setUploading(true);
      const response = await instance.acquireTokenSilent({
        scopes: graphScopes.fileStorage,
        account: accounts[0],
      });

      const graphApi = new GraphApiService(response.accessToken);
      const totalFiles = selectedFiles.length;

      for (let i = 0; i < totalFiles; i++) {
        const file = selectedFiles[i];
        const folderId = currentFolderId === "root" ? undefined : currentFolderId;
        await graphApi.uploadFile(containerId, file.name, file, folderId);
        setUploadProgress(((i + 1) / totalFiles) * 100);
      }

      toast({
        title: "Success",
        description: `${totalFiles} file(s) uploaded successfully`,
      });

      setUploadDialogOpen(false);
      setSelectedFiles([]);
      setUploadProgress(0);
      loadItems(currentFolderId);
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

  const handleCreateFolder = async () => {
    if (!containerId || !folderName.trim()) return;

    try {
      const response = await instance.acquireTokenSilent({
        scopes: graphScopes.fileStorage,
        account: accounts[0],
      });

      const graphApi = new GraphApiService(response.accessToken);
      const folderId = currentFolderId === "root" ? undefined : currentFolderId;
      await graphApi.createFolder(containerId, folderName, folderId);

      toast({
        title: "Success",
        description: "Folder created successfully",
      });

      setFolderDialogOpen(false);
      setFolderName("");
      loadItems(currentFolderId);
    } catch (error) {
      logger.error("Failed to create folder:", error);
      toast({
        variant: "destructive",
        title: "Error",
        description: "Failed to create folder",
      });
    }
  };

  const openFolder = (folder: DriveItem) => {
    const newPath = [...path, { id: folder.id, name: folder.name }];
    setPath(newPath);
    setCurrentFolderId(folder.id);
    loadItems(folder.id);

    // Update browser history for back button support
    window.history.pushState({ path: newPath, folderId: folder.id }, '');
  };

  const navigateToPath = (index: number) => {
    const newPath = path.slice(0, index + 1);
    setPath(newPath);
    const targetId = newPath[newPath.length - 1].id;
    setCurrentFolderId(targetId);
    loadItems(targetId);

    // Update browser history
    window.history.pushState({ path: newPath, folderId: targetId }, '');
  };

  const validatePreviewUrl = (url: string): boolean => {
    try {
      const urlObj = new URL(url);
      return urlObj.hostname.endsWith('.sharepoint.com') ||
             urlObj.hostname.endsWith('.microsoft.com') ||
             urlObj.hostname.endsWith('.office.com');
    } catch {
      return false;
    }
  };

  const isOfficeFile = (item: DriveItem): boolean => {
    const name = item.name.toLowerCase();
    const mimeType = item.file?.mimeType || "";

    // Check if it's an Office file that can be opened in Office Web Apps
    return (
      mimeType.includes("word") ||
      mimeType.includes("excel") ||
      mimeType.includes("spreadsheet") ||
      mimeType.includes("presentation") ||
      mimeType.includes("powerpoint") ||
      /\.(doc|docx|xls|xlsx|ppt|pptx)$/.test(name)
    );
  };

  const openItem = async (item: DriveItem) => {
    if (item.folder) {
      openFolder(item);
      return;
    }

    if (!containerId) return;

    try {
      const response = await instance.acquireTokenSilent({
        scopes: graphScopes.fileStorage,
        account: accounts[0],
      });
      const graphApi = new GraphApiService(response.accessToken);

      // For Office files, use Office Web Apps URL (full editor)
      // For other files (images, PDFs, etc.), use preview URL (embedded viewer)
      if (isOfficeFile(item)) {
        const url = await graphApi.getOfficeWebAppUrl(containerId, item.id);

        if (!validatePreviewUrl(url)) {
          throw new Error("URL is not from a trusted domain");
        }

        window.open(url, '_blank', 'noopener,noreferrer');
      } else {
        // For non-Office files, use preview URL which works better
        const url = await graphApi.getPreviewUrl(containerId, item.id);

        if (!validatePreviewUrl(url)) {
          throw new Error("Preview URL is not from a trusted domain");
        }

        window.open(url, '_blank', 'noopener,noreferrer');
      }
    } catch (error) {
      logger.error("Failed to open item:", error);
      toast({
        variant: "destructive",
        title: "Error",
        description: "Failed to open file",
      });
    }
  };

  const handlePreview = async (item: DriveItem, e: React.MouseEvent) => {
    e.stopPropagation();

    if (!containerId) return;

    try {
      const response = await instance.acquireTokenSilent({
        scopes: graphScopes.fileStorage,
        account: accounts[0],
      });
      const graphApi = new GraphApiService(response.accessToken);

      // Get preview URL for iframe display
      const url = await graphApi.getPreviewUrl(containerId, item.id);

      // Validate URL is from trusted Microsoft domain
      if (!validatePreviewUrl(url)) {
        throw new Error("Preview URL is not from a trusted domain");
      }

      setPreviewUrl(url);
      setPreviewItem(item);
      setPreviewDialogOpen(true);
    } catch (error) {
      logger.error("Failed to preview item:", error);
      toast({
        variant: "destructive",
        title: "Error",
        description: "Failed to preview file",
      });
    }
  };

  const getFileIcon = (item: DriveItem) => {
    if (item.folder) return <Folder className="h-5 w-5 text-amber-500 fill-amber-50" />;

    const name = item.name.toLowerCase();
    const mimeType = item.file?.mimeType || "";

    // Images
    if (mimeType.includes("image") || /\.(jpg|jpeg|png|gif|bmp|svg|webp)$/.test(name)) {
      return <ImageIcon className="h-5 w-5 text-violet-600" />;
    }

    // PDF
    if (mimeType.includes("pdf") || name.endsWith(".pdf")) {
      return <FileText className="h-5 w-5 text-rose-600" />;
    }

    // Word documents
    if (mimeType.includes("word") || /\.(doc|docx)$/.test(name)) {
      return <FileText className="h-5 w-5 text-blue-700" />;
    }

    // Excel spreadsheets
    if (mimeType.includes("excel") || mimeType.includes("spreadsheet") || /\.(xls|xlsx|csv)$/.test(name)) {
      return <FileSpreadsheet className="h-5 w-5 text-emerald-600" />;
    }

    // PowerPoint presentations
    if (mimeType.includes("presentation") || mimeType.includes("powerpoint") || /\.(ppt|pptx)$/.test(name)) {
      return <Presentation className="h-5 w-5 text-orange-600" />;
    }

    // Videos
    if (mimeType.includes("video") || /\.(mp4|avi|mov|wmv|flv|mkv)$/.test(name)) {
      return <FileVideo className="h-5 w-5 text-fuchsia-600" />;
    }

    // Archives
    if (/\.(zip|rar|7z|tar|gz)$/.test(name)) {
      return <FileArchive className="h-5 w-5 text-amber-600" />;
    }

    // Code files
    if (/\.(js|jsx|ts|tsx|py|java|cpp|c|cs|php|rb|go|rs)$/.test(name)) {
      return <FileCode className="h-5 w-5 text-slate-600" />;
    }

    // Default
    return <FileIcon className="h-5 w-5 text-slate-500" />;
  };

  const formatFileSize = (bytes?: number) => {
    if (!bytes) return "—";
    if (bytes < 1024) return bytes + " B";
    if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(1) + " KB";
    return (bytes / (1024 * 1024)).toFixed(1) + " MB";
  };

  const handleManagePermissions = (item: DriveItem, e: React.MouseEvent) => {
    e.stopPropagation();
    setSelectedItem(item);
    setPermissionsDialogOpen(true);
  };

  const handleDeleteItem = (item: DriveItem, e: React.MouseEvent) => {
    e.stopPropagation();
    setItemToDelete(item);
    setDeleteDialogOpen(true);
  };

  const confirmDelete = async () => {
    if (!containerId || !itemToDelete) return;

    const itemType = itemToDelete.folder ? "folder" : "file";

    try {
      setDeleting(true);
      const response = await instance.acquireTokenSilent({
        scopes: graphScopes.fileStorage,
        account: accounts[0],
      });

      const graphApi = new GraphApiService(response.accessToken);
      await graphApi.deleteItem(containerId, itemToDelete.id);

      toast({
        title: "Success",
        description: `${itemType === "folder" ? "Folder" : "File"} deleted successfully`,
      });

      setDeleteDialogOpen(false);
      setItemToDelete(null);
      loadItems(currentFolderId);
    } catch (error: unknown) {
      logger.error("Failed to delete item:", error);
      toast({
        variant: "destructive",
        title: "Error",
        description: getErrorMessage(error),
      });
    } finally {
      setDeleting(false);
    }
  };

  const handleRenameItem = (item: DriveItem, e: React.MouseEvent) => {
    e.stopPropagation();
    setRenamingItem(item);
    setNewItemName(item.name);
    setRenameDialogOpen(true);
  };

  const handleRenameSubmit = async () => {
    if (!containerId || !renamingItem || !newItemName.trim()) {
      toast({
        variant: "destructive",
        title: "Error",
        description: "Name is required",
      });
      return;
    }

    try {
      const response = await instance.acquireTokenSilent({
        scopes: graphScopes.fileStorage,
        account: accounts[0],
      });

      const graphApi = new GraphApiService(response.accessToken);
      await graphApi.renameItem(containerId, renamingItem.id, newItemName);

      toast({
        title: "Success",
        description: "Item renamed successfully",
      });

      setRenameDialogOpen(false);
      setRenamingItem(null);
      loadItems(currentFolderId);
    } catch (error: unknown) {
      logger.error("Failed to rename item:", error);
      toast({
        variant: "destructive",
        title: "Error",
        description: getErrorMessage(error),
      });
    }
  };

  const handleDownload = async (item: DriveItem, e: React.MouseEvent) => {
    e.stopPropagation();

    if (!containerId || item.folder) return;

    try {
      const response = await instance.acquireTokenSilent({
        scopes: graphScopes.fileStorage,
        account: accounts[0],
      });

      const graphApi = new GraphApiService(response.accessToken);
      const blobUrl = await graphApi.downloadFile(containerId, item.id);

      // Trigger download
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
    } catch (error: unknown) {
      logger.error("Failed to download file:", error);
      toast({
        variant: "destructive",
        title: "Error",
        description: getErrorMessage(error),
      });
    }
  };

  const handleCopyMove = (item: DriveItem, mode: "copy" | "move", e: React.MouseEvent) => {
    e.stopPropagation();
    setCopyMoveItem(item);
    setCopyMoveMode(mode);
    // Copy defaults to root folder, Move defaults to current folder
    setTargetFolderId(mode === "copy" ? "root" : currentFolderId);
    setCopyMoveDialogOpen(true);
  };

  const handleCopyMoveSubmit = async () => {
    if (!containerId || !copyMoveItem || !targetFolderId) return;

    // Prevent moving to the same location
    if (copyMoveMode === "move" && targetFolderId === currentFolderId) {
      toast({
        variant: "destructive",
        title: "Invalid Operation",
        description: "Cannot move item to the same location. Please select a different folder.",
      });
      return;
    }

    try {
      const response = await instance.acquireTokenSilent({
        scopes: graphScopes.fileStorage,
        account: accounts[0],
      });

      const graphApi = new GraphApiService(response.accessToken);

      if (copyMoveMode === "copy") {
        await graphApi.copyItem(containerId, copyMoveItem.id, targetFolderId);
        toast({
          title: "Success",
          description: "Item copied successfully. The operation may take a moment to complete.",
        });
      } else {
        await graphApi.moveItem(containerId, copyMoveItem.id, targetFolderId);
        toast({
          title: "Success",
          description: "Item moved successfully",
        });
      }

      setCopyMoveDialogOpen(false);
      setCopyMoveItem(null);
      loadItems(currentFolderId);
    } catch (error: unknown) {
      logger.error(`Failed to ${copyMoveMode} item:`, error);
      toast({
        variant: "destructive",
        title: "Error",
        description: getErrorMessage(error),
      });
    }
  };

  const handleShowDetails = async (item: DriveItem, e: React.MouseEvent) => {
    e.stopPropagation();

    if (!containerId) return;

    try {
      const response = await instance.acquireTokenSilent({
        scopes: graphScopes.fileStorage,
        account: accounts[0],
      });

      const graphApi = new GraphApiService(response.accessToken);
      const details = await graphApi.getItemDetails(containerId, item.id);
      setDetailsItem(details);
      setDetailsDialogOpen(true);
    } catch (error: unknown) {
      logger.error("Failed to get item details:", error);
      toast({
        variant: "destructive",
        title: "Error",
        description: "Failed to load item details",
      });
    }
  };

  const handleSearch = async () => {
    if (!containerId || !searchQuery.trim()) {
      loadItems(currentFolderId);
      return;
    }

    try {
      setSearching(true);

      // Load all items from current folder
      const response = await instance.acquireTokenSilent({
        scopes: graphScopes.fileStorage,
        account: accounts[0],
      });

      const graphApi = new GraphApiService(response.accessToken);
      const allItems = await graphApi.listFiles(containerId, currentFolderId);

      // Filter items based on search query (case-insensitive)
      const searchLower = searchQuery.toLowerCase();
      const filteredItems = allItems.filter(item =>
        item.name.toLowerCase().includes(searchLower)
      );

      setItems(filteredItems);
    } catch (error: unknown) {
      logger.error("Search failed:", error);
      toast({
        variant: "destructive",
        title: "Error",
        description: "Search failed",
      });
    } finally {
      setSearching(false);
    }
  };

  const clearSearch = () => {
    setSearchQuery("");
    loadItems(currentFolderId);
  };

  return (
    <div className="min-h-screen flex flex-col bg-background">
      <Header />
      
      <main className="flex-1 container mx-auto px-6 py-8">
        {/* Breadcrumb */}
        <div className="mb-6 flex items-center gap-2 text-sm text-muted-foreground">
          <Home 
            className="h-4 w-4 cursor-pointer hover:text-foreground transition-colors" 
            onClick={() => navigate("/dashboard")}
          />
          {path.map((segment, index) => (
            <div key={segment.id} className="flex items-center gap-2">
              <ChevronRight className="h-4 w-4" />
              <span
                className={`${
                  index === path.length - 1
                    ? "text-foreground font-medium"
                    : "cursor-pointer hover:text-foreground transition-colors"
                }`}
                onClick={() => index < path.length - 1 && navigateToPath(index)}
              >
                {segment.name}
              </span>
            </div>
          ))}
        </div>

        {/* Search Bar */}
        <div className="mb-6">
          <div className="flex gap-3">
            <div className="flex-1 flex gap-2">
              <Input
                placeholder="Search files and folders..."
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                className="max-w-md"
              />
              {searching && <Loader2 className="h-4 w-4 animate-spin" />}
              {searchQuery && (
                <Button variant="outline" onClick={clearSearch}>
                  Clear
                </Button>
              )}
            </div>
          </div>
        </div>

        {/* Actions */}
        <div className="mb-6 flex gap-3">
          <Button onClick={() => setUploadDialogOpen(true)}>
            <Upload className="h-4 w-4 mr-2" />
            Upload Files
          </Button>
          <Button variant="outline" onClick={() => setFolderDialogOpen(true)}>
            <FolderPlus className="h-4 w-4 mr-2" />
            New Folder
          </Button>
        </div>

        {/* Items List */}
        {loading ? (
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
              <Upload className="h-4 w-4 mr-2" />
              Upload Files
            </Button>
          </div>
        ) : (
          <div className="bg-card rounded-lg border overflow-hidden">
            <div className="overflow-x-auto">
              <table className="w-full">
                <thead className="bg-muted/50 border-b">
                  <tr>
                    <th className="text-left py-3 px-4 font-medium text-sm">Name</th>
                    <th className="text-left py-3 px-4 font-medium text-sm hidden lg:table-cell">Modified</th>
                    <th className="text-left py-3 px-4 font-medium text-sm hidden md:table-cell">Modified By</th>
                    <th className="text-left py-3 px-4 font-medium text-sm hidden sm:table-cell">Size</th>
                    <th className="text-right py-3 px-4 font-medium text-sm">Actions</th>
                  </tr>
                </thead>
                <tbody>
                  {items.map((item) => (
                    <tr
                      key={item.id}
                      className="border-b last:border-0 hover:bg-muted/30 transition-colors group"
                    >
                      <td className="py-3 px-4">
                        <div
                          className="flex items-center gap-3 cursor-pointer"
                          onClick={() => item.folder ? openFolder(item) : openItem(item)}
                        >
                          {getFileIcon(item)}
                          <span className="font-medium truncate">{item.name}</span>
                        </div>
                      </td>
                      <td className="py-3 px-4 text-sm text-muted-foreground hidden lg:table-cell">
                        {formatDateTime(item.lastModifiedDateTime)}
                      </td>
                      <td className="py-3 px-4 text-sm text-muted-foreground hidden md:table-cell">
                        {item.lastModifiedBy?.user?.displayName || "—"}
                      </td>
                      <td className="py-3 px-4 text-sm text-muted-foreground hidden sm:table-cell">
                        {item.folder ? "—" : formatFileSize(item.size)}
                      </td>
                      <td className="py-3 px-4">
                        <div className="flex items-center gap-2 justify-end opacity-0 group-hover:opacity-100 transition-opacity">
                          <DropdownMenu>
                            <DropdownMenuTrigger asChild>
                              <Button variant="ghost" size="sm" className="h-8 w-8 p-0">
                                <MoreVertical className="h-4 w-4" />
                              </Button>
                            </DropdownMenuTrigger>
                            <DropdownMenuContent align="end">
                              {!item.folder && (
                                <DropdownMenuItem onClick={(e) => handlePreview(item, e)}>
                                  <Eye className="h-4 w-4 mr-2" />
                                  Preview (in app)
                                </DropdownMenuItem>
                              )}
                              <DropdownMenuItem onClick={(e) => handleShowDetails(item, e)}>
                                <Info className="h-4 w-4 mr-2" />
                                Details
                              </DropdownMenuItem>
                              <DropdownMenuItem onClick={(e) => handleRenameItem(item, e)}>
                                <Edit3 className="h-4 w-4 mr-2" />
                                Rename
                              </DropdownMenuItem>
                              {!item.folder && (
                                <DropdownMenuItem onClick={(e) => handleDownload(item, e)}>
                                  <Download className="h-4 w-4 mr-2" />
                                  Download
                                </DropdownMenuItem>
                              )}
                              <DropdownMenuItem onClick={(e) => handleCopyMove(item, "copy", e)}>
                                <Copy className="h-4 w-4 mr-2" />
                                Copy
                              </DropdownMenuItem>
                              <DropdownMenuItem onClick={(e) => handleCopyMove(item, "move", e)}>
                                <FolderInput className="h-4 w-4 mr-2" />
                                Move
                              </DropdownMenuItem>
                              <DropdownMenuItem onClick={(e) => handleManagePermissions(item, e)}>
                                <Shield className="h-4 w-4 mr-2" />
                                Permissions
                              </DropdownMenuItem>
                              <DropdownMenuItem
                                onClick={(e) => handleDeleteItem(item, e)}
                                className="text-destructive focus:text-destructive"
                              >
                                <Trash2 className="h-4 w-4 mr-2" />
                                Delete
                              </DropdownMenuItem>
                            </DropdownMenuContent>
                          </DropdownMenu>
                        </div>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}
      </main>

      {/* Upload Dialog */}
      <Dialog open={uploadDialogOpen} onOpenChange={setUploadDialogOpen}>
        <DialogContent>
          <DialogHeader>
            <DialogTitle>Upload Files</DialogTitle>
            <DialogDescription>
              Select one or more files to upload to this container
            </DialogDescription>
          </DialogHeader>
          <div className="space-y-4 py-4">
            <div className="space-y-2">
              <Label htmlFor="files">Files</Label>
              <div className="relative">
                <Input
                  id="files"
                  type="file"
                  multiple
                  onChange={handleFileSelect}
                  disabled={uploading}
                  className="cursor-pointer file:mr-4 file:py-2 file:px-4 file:rounded-md file:border-0 file:text-sm file:font-semibold file:bg-primary file:text-primary-foreground hover:file:bg-primary/90 file:cursor-pointer transition-all"
                />
              </div>
            </div>
            {selectedFiles.length > 0 && (
              <div className="text-sm text-muted-foreground">
                {selectedFiles.length} file(s) selected
              </div>
            )}
            {uploading && (
              <div className="space-y-2">
                <Progress value={uploadProgress} />
                <p className="text-xs text-center text-muted-foreground">
                  Uploading... {Math.round(uploadProgress)}%
                </p>
              </div>
            )}
          </div>
          <DialogFooter>
            <Button variant="outline" onClick={() => setUploadDialogOpen(false)} disabled={uploading}>
              Cancel
            </Button>
            <Button onClick={handleUpload} disabled={uploading || selectedFiles.length === 0}>
              {uploading ? (
                <>
                  <Loader2 className="mr-2 h-4 w-4 animate-spin" />
                  Uploading
                </>
              ) : (
                "Upload"
              )}
            </Button>
          </DialogFooter>
        </DialogContent>
      </Dialog>

      {/* Create Folder Dialog */}
      <Dialog open={folderDialogOpen} onOpenChange={setFolderDialogOpen}>
        <DialogContent>
          <DialogHeader>
            <DialogTitle>Create New Folder</DialogTitle>
            <DialogDescription>
              Enter a name for the new folder
            </DialogDescription>
          </DialogHeader>
          <div className="py-4">
            <div className="space-y-2">
              <Label htmlFor="folderName">Folder Name</Label>
              <Input
                id="folderName"
                placeholder="Enter folder name"
                value={folderName}
                onChange={(e) => setFolderName(e.target.value)}
              />
            </div>
          </div>
          <DialogFooter>
            <Button variant="outline" onClick={() => setFolderDialogOpen(false)}>
              Cancel
            </Button>
            <Button onClick={handleCreateFolder} disabled={!folderName.trim()}>
              Create Folder
            </Button>
          </DialogFooter>
        </DialogContent>
      </Dialog>

      {/* Rename Dialog */}
      <Dialog open={renameDialogOpen} onOpenChange={setRenameDialogOpen}>
        <DialogContent>
          <DialogHeader>
            <DialogTitle>Rename {renamingItem?.folder ? "Folder" : "File"}</DialogTitle>
            <DialogDescription>
              Enter a new name for this {renamingItem?.folder ? "folder" : "file"}
            </DialogDescription>
          </DialogHeader>
          <div className="py-4">
            <div className="space-y-2">
              <Label htmlFor="newName">New Name</Label>
              <Input
                id="newName"
                value={newItemName}
                onChange={(e) => setNewItemName(e.target.value)}
                placeholder="Enter new name"
              />
            </div>
          </div>
          <DialogFooter>
            <Button variant="outline" onClick={() => setRenameDialogOpen(false)}>
              Cancel
            </Button>
            <Button onClick={handleRenameSubmit}>
              Rename
            </Button>
          </DialogFooter>
        </DialogContent>
      </Dialog>

      {/* Copy/Move Dialog */}
      <Dialog open={copyMoveDialogOpen} onOpenChange={setCopyMoveDialogOpen}>
        <DialogContent>
          <DialogHeader>
            <DialogTitle>{copyMoveMode === "copy" ? "Copy" : "Move"} Item</DialogTitle>
            <DialogDescription>
              {copyMoveMode === "copy"
                ? `Create a duplicate of "${copyMoveItem?.name}" in the selected destination`
                : `Relocate "${copyMoveItem?.name}" to a different folder`}
            </DialogDescription>
          </DialogHeader>
          <div className="py-4">
            <div className="space-y-2">
              <Label htmlFor="targetFolder">Destination Folder</Label>
              <select
                id="targetFolder"
                value={targetFolderId}
                onChange={(e) => setTargetFolderId(e.target.value)}
                className="w-full p-2 border rounded-md"
              >
                <option value="root">Root Folder</option>
                {items
                  .filter((item) => item.folder && item.id !== copyMoveItem?.id)
                  .map((folder) => (
                    <option key={folder.id} value={folder.id}>
                      {folder.name}
                    </option>
                  ))}
              </select>
              <p className="text-xs text-muted-foreground mt-2">
                {copyMoveMode === "copy"
                  ? "Copy creates a duplicate - the original remains in its current location"
                  : "Move relocates the item - it will be removed from its current location"}
              </p>
            </div>
          </div>
          <DialogFooter>
            <Button variant="outline" onClick={() => setCopyMoveDialogOpen(false)}>
              Cancel
            </Button>
            <Button onClick={handleCopyMoveSubmit}>
              {copyMoveMode === "copy" ? "Copy" : "Move"}
            </Button>
          </DialogFooter>
        </DialogContent>
      </Dialog>

      {/* File Details Dialog */}
      <Dialog open={detailsDialogOpen} onOpenChange={setDetailsDialogOpen}>
        <DialogContent className="sm:max-w-md">
          <DialogHeader>
            <DialogTitle>Details</DialogTitle>
            <DialogDescription>{detailsItem?.name}</DialogDescription>
          </DialogHeader>
          <div className="py-4 space-y-4">
            <div className="flex justify-between text-sm">
              <span className="text-muted-foreground">Type</span>
              <span className="font-medium">{detailsItem?.folder ? "Folder" : "File"}</span>
            </div>
            {!detailsItem?.folder && (
              <div className="flex justify-between text-sm">
                <span className="text-muted-foreground">Size</span>
                <span className="font-medium">{formatFileSize(detailsItem?.size)}</span>
              </div>
            )}
            <div className="flex justify-between text-sm">
              <span className="text-muted-foreground">Created</span>
              <span className="font-medium">
                {detailsItem?.createdDateTime
                  ? new Date(detailsItem.createdDateTime).toLocaleDateString('en-US', {
                      month: 'short',
                      day: 'numeric',
                      year: 'numeric',
                      hour: 'numeric',
                      minute: '2-digit',
                      hour12: true
                    })
                  : "—"}
              </span>
            </div>
            {detailsItem?.createdBy?.user?.displayName && (
              <div className="flex justify-between text-sm">
                <span className="text-muted-foreground">Created By</span>
                <span className="font-medium">{detailsItem.createdBy.user.displayName}</span>
              </div>
            )}
            <div className="flex justify-between text-sm">
              <span className="text-muted-foreground">Modified</span>
              <span className="font-medium">
                {detailsItem?.lastModifiedDateTime
                  ? new Date(detailsItem.lastModifiedDateTime).toLocaleDateString('en-US', {
                      month: 'short',
                      day: 'numeric',
                      year: 'numeric',
                      hour: 'numeric',
                      minute: '2-digit',
                      hour12: true
                    })
                  : "—"}
              </span>
            </div>
            {detailsItem?.lastModifiedBy?.user?.displayName && (
              <div className="flex justify-between text-sm">
                <span className="text-muted-foreground">Modified By</span>
                <span className="font-medium">{detailsItem.lastModifiedBy.user.displayName}</span>
              </div>
            )}
          </div>
          <DialogFooter>
            <Button onClick={() => setDetailsDialogOpen(false)}>Close</Button>
          </DialogFooter>
        </DialogContent>
      </Dialog>

      {/* Permissions Dialog */}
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

      {/* Delete Confirmation Dialog */}
      <Dialog open={deleteDialogOpen} onOpenChange={setDeleteDialogOpen}>
        <DialogContent className="sm:max-w-md">
          <DialogHeader>
            <DialogTitle>Delete {itemToDelete?.folder ? "Folder" : "File"}</DialogTitle>
            <DialogDescription>
              Are you sure you want to delete "{itemToDelete?.name}"?
            </DialogDescription>
          </DialogHeader>
          <div className="py-4">
            <p className="text-sm text-muted-foreground">
              {itemToDelete?.folder
                ? "All contents inside this folder will also be deleted. This action cannot be undone."
                : "This action cannot be undone."}
            </p>
          </div>
          <DialogFooter>
            <Button
              variant="outline"
              onClick={() => setDeleteDialogOpen(false)}
              disabled={deleting}
            >
              Cancel
            </Button>
            <Button
              variant="destructive"
              onClick={confirmDelete}
              disabled={deleting}
            >
              {deleting && <Loader2 className="mr-2 h-4 w-4 animate-spin" />}
              Delete
            </Button>
          </DialogFooter>
        </DialogContent>
      </Dialog>

      {/* Preview Dialog */}
      <Dialog open={previewDialogOpen} onOpenChange={setPreviewDialogOpen}>
        <DialogContent className="max-w-7xl h-[90vh] flex flex-col p-0">
          <div className="flex items-center justify-between p-6 pb-4 border-b">
            <div>
              <div className="flex items-center gap-2 mb-1">
                {previewItem && getFileIcon(previewItem)}
                <h2 className="text-lg font-semibold">{previewItem?.name}</h2>
              </div>
              <p className="text-sm text-muted-foreground">
                {formatFileSize(previewItem?.size)}
              </p>
            </div>
            <div className="flex items-center gap-2">
              {previewItem && !previewItem.folder && (
                <Button
                  variant="outline"
                  size="sm"
                  onClick={(e) => handleDownload(previewItem, e)}
                >
                  <Download className="h-4 w-4 mr-2" />
                  Download
                </Button>
              )}
              <Button
                variant="ghost"
                size="sm"
                onClick={() => setPreviewDialogOpen(false)}
              >
                Close
              </Button>
            </div>
          </div>
          <div className="flex-1 overflow-hidden">
            {previewUrl && validatePreviewUrl(previewUrl) && (
              <iframe
                src={previewUrl}
                className="w-full h-full border-0"
                title="File Preview"
                sandbox="allow-scripts allow-popups allow-forms allow-same-origin"
                allow="clipboard-write"
              />
            )}
          </div>
        </DialogContent>
      </Dialog>
    </div>
  );
};

export default ContainerBrowser;
