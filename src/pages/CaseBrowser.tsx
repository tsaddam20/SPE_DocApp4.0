import { useState, useEffect } from "react";
import { useParams, useLocation, useNavigate } from "react-router-dom";
import { useMsal } from "@azure/msal-react";
import { GraphApiService, DriveItem } from "@/services/graphApi";
import { graphScopes } from "@/config/msal";
import { Header } from "@/components/Header";
import { Footer } from "@/components/Footer";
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
  Edit,
} from "lucide-react";
import { toast } from "@/hooks/use-toast";

interface PathSegment {
  id: string;
  name: string;
}

export const CaseBrowser = () => {
  const { caseId } = useParams<{ caseId: string }>();
  const location = useLocation();
  const navigate = useNavigate();
  const { instance, accounts } = useMsal();
  
  const caseName = location.state?.caseName || "Legal Case";
  const [items, setItems] = useState<DriveItem[]>([]);
  const [loading, setLoading] = useState(true);
  const [uploadDialogOpen, setUploadDialogOpen] = useState(false);
  const [folderDialogOpen, setFolderDialogOpen] = useState(false);
  const [folderName, setFolderName] = useState("");
  const [uploading, setUploading] = useState(false);
  const [uploadProgress, setUploadProgress] = useState(0);
  const [selectedFiles, setSelectedFiles] = useState<File[]>([]);
  const [path, setPath] = useState<PathSegment[]>([{ id: "root", name: caseName }]);
  const [currentFolderId, setCurrentFolderId] = useState<string>("root");

  const loadItems = async (folderId: string = "root") => {
    if (!caseId) return;
    
    try {
      setLoading(true);
      const response = await instance.acquireTokenSilent({
        scopes: graphScopes.fileStorage,
        account: accounts[0],
      });

      const graphApi = new GraphApiService(response.accessToken);
      const driveItems = await graphApi.listFiles(caseId, folderId);
      setItems(driveItems);
    } catch (error) {
      console.error("Failed to load items:", error);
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
    loadItems();
  }, []);

  const handleFileSelect = (e: React.ChangeEvent<HTMLInputElement>) => {
    if (e.target.files) {
      setSelectedFiles(Array.from(e.target.files));
    }
  };

  const handleUpload = async () => {
    if (!caseId || selectedFiles.length === 0) return;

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
        await graphApi.uploadFile(caseId, file.name, file, folderId);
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
      console.error("Upload failed:", error);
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
    if (!caseId || !folderName.trim()) return;

    try {
      const response = await instance.acquireTokenSilent({
        scopes: graphScopes.fileStorage,
        account: accounts[0],
      });

      const graphApi = new GraphApiService(response.accessToken);
      const folderId = currentFolderId === "root" ? undefined : currentFolderId;
      await graphApi.createFolder(caseId, folderName, folderId);

      toast({
        title: "Success",
        description: "Folder created successfully",
      });

      setFolderDialogOpen(false);
      setFolderName("");
      loadItems(currentFolderId);
    } catch (error) {
      console.error("Failed to create folder:", error);
      toast({
        variant: "destructive",
        title: "Error",
        description: "Failed to create folder",
      });
    }
  };

  const openFolder = (folder: DriveItem) => {
    setPath([...path, { id: folder.id, name: folder.name }]);
    setCurrentFolderId(folder.id);
    loadItems(folder.id);
  };

  const navigateToPath = (index: number) => {
    const newPath = path.slice(0, index + 1);
    setPath(newPath);
    const targetId = newPath[newPath.length - 1].id;
    setCurrentFolderId(targetId);
    loadItems(targetId);
  };

  const openItem = async (item: DriveItem) => {
    if (item.folder) {
      openFolder(item);
      return;
    }

    if (!caseId) return;

    try {
      const isOfficeDoc = item.file?.mimeType?.includes("officedocument") || 
                         item.file?.mimeType?.includes("ms-excel") ||
                         item.file?.mimeType?.includes("ms-powerpoint") ||
                         item.file?.mimeType?.includes("msword");

      if (isOfficeDoc) {
        window.open(item.webUrl, "_blank");
      } else {
        const response = await instance.acquireTokenSilent({
          scopes: graphScopes.fileStorage,
          account: accounts[0],
        });
        const graphApi = new GraphApiService(response.accessToken);
        const previewUrl = await graphApi.getPreviewUrl(caseId, item.id);
        window.open(previewUrl, "_blank");
      }
    } catch (error) {
      console.error("Failed to open item:", error);
      toast({
        variant: "destructive",
        title: "Error",
        description: "Failed to open file",
      });
    }
  };

  const getFileIcon = (item: DriveItem) => {
    if (item.folder) return <Folder className="h-5 w-5 text-primary" />;
    
    const mimeType = item.file?.mimeType || "";
    if (mimeType.includes("image")) return <ImageIcon className="h-5 w-5 text-blue-500" />;
    if (mimeType.includes("pdf")) return <FileText className="h-5 w-5 text-red-500" />;
    if (mimeType.includes("word")) return <FileText className="h-5 w-5 text-blue-600" />;
    if (mimeType.includes("excel")) return <FileText className="h-5 w-5 text-green-600" />;
    
    return <FileIcon className="h-5 w-5 text-muted-foreground" />;
  };

  const isOfficeDoc = (item: DriveItem) => {
    const mimeType = item.file?.mimeType || "";
    return mimeType.includes("officedocument") || 
           mimeType.includes("ms-excel") ||
           mimeType.includes("ms-powerpoint") ||
           mimeType.includes("msword");
  };

  const formatFileSize = (bytes?: number) => {
    if (!bytes) return "—";
    if (bytes < 1024) return bytes + " B";
    if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(1) + " KB";
    return (bytes / (1024 * 1024)).toFixed(1) + " MB";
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
                    <th className="text-left py-3 px-4 font-medium text-sm hidden md:table-cell">Modified</th>
                    <th className="text-left py-3 px-4 font-medium text-sm hidden sm:table-cell">Size</th>
                    <th className="text-left py-3 px-4 font-medium text-sm">Action</th>
                  </tr>
                </thead>
                <tbody>
                  {items.map((item) => (
                    <tr
                      key={item.id}
                      className="border-b last:border-0 hover:bg-muted/30 transition-colors"
                    >
                      <td className="py-3 px-4">
                        <div
                          className="flex items-center gap-3 cursor-pointer"
                          onClick={() => item.folder ? openFolder(item) : null}
                        >
                          {getFileIcon(item)}
                          <span className="font-medium truncate">{item.name}</span>
                        </div>
                      </td>
                      <td className="py-3 px-4 text-sm text-muted-foreground hidden md:table-cell">
                        {new Date(item.lastModifiedDateTime).toLocaleDateString()}
                      </td>
                      <td className="py-3 px-4 text-sm text-muted-foreground hidden sm:table-cell">
                        {item.folder ? "—" : formatFileSize(item.size)}
                      </td>
                      <td className="py-3 px-4">
                        {!item.folder && (
                          <Button
                            variant="ghost"
                            size="sm"
                            onClick={() => openItem(item)}
                          >
                            {isOfficeDoc(item) ? (
                              <>
                                <Edit className="h-4 w-4 mr-1" />
                                Edit
                              </>
                            ) : (
                              <>
                                <Eye className="h-4 w-4 mr-1" />
                                Preview
                              </>
                            )}
                          </Button>
                        )}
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
              Select one or more files to upload to this case
            </DialogDescription>
          </DialogHeader>
          <div className="space-y-4 py-4">
            <div className="space-y-2">
              <Label htmlFor="files">Files</Label>
              <Input
                id="files"
                type="file"
                multiple
                onChange={handleFileSelect}
                disabled={uploading}
              />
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
                placeholder="e.g., Discovery Documents"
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

      <Footer />
    </div>
  );
};
