import { useState, useEffect, useCallback } from "react";
import { useMsal } from "@azure/msal-react";
import { GraphApiService, Container } from "@/services/graphApi";
import { graphScopes } from "@/config/msal";
import { formatDateTime, getErrorMessage, isConsentError, isForbiddenError } from "@/lib/utils";
import { Header } from "@/components/Header";
import { SkipToContent } from "@/components/SkipToContent";
import { Button } from "@/components/ui/button";
import { Card, CardContent, CardDescription, CardTitle } from "@/components/ui/card";
import { Dialog, DialogContent, DialogDescription, DialogFooter, DialogHeader, DialogTitle, DialogTrigger } from "@/components/ui/dialog";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import { Textarea } from "@/components/ui/textarea";
import { Plus, Folder, Loader2, Shield, Trash2, MoreVertical, Edit3, Search } from "lucide-react";
import { toast } from "@/hooks/use-toast";
import { useNavigate } from "react-router-dom";
import { useDebounce } from "@/hooks/useDebounce";
import { PermissionsDialog } from "@/components/PermissionsDialog";
import {
  DropdownMenu,
  DropdownMenuContent,
  DropdownMenuItem,
  DropdownMenuTrigger,
} from "@/components/ui/dropdown-menu";
import { Checkbox } from "@/components/ui/checkbox";
import { logger } from "@/lib/logger";

export const Dashboard = () => {
  const { instance, accounts } = useMsal();
  const navigate = useNavigate();
  const [containers, setContainers] = useState<Container[]>([]);
  const [loading, setLoading] = useState(true);
  const [creating, setCreating] = useState(false);
  const [dialogOpen, setDialogOpen] = useState(false);
  const [newContainer, setNewContainer] = useState({ name: "", description: "" });
  const [permissionsDialogOpen, setPermissionsDialogOpen] = useState(false);
  const [selectedContainer, setSelectedContainer] = useState<Container | null>(null);
  const [renameDialogOpen, setRenameDialogOpen] = useState(false);
  const [renamingContainer, setRenamingContainer] = useState<Container | null>(null);
  const [newContainerName, setNewContainerName] = useState("");
  const [newContainerDesc, setNewContainerDesc] = useState("");
  const [selectedContainers, setSelectedContainers] = useState<string[]>([]);
  const [bulkDeleteDialogOpen, setBulkDeleteDialogOpen] = useState(false);
  const [deleting, setDeleting] = useState(false);
  const [deleteDialogOpen, setDeleteDialogOpen] = useState(false);
  const [containerToDelete, setContainerToDelete] = useState<Container | null>(null);
  const [searchQuery, setSearchQuery] = useState("");
  const [searching, setSearching] = useState(false);

  // Debounce search query to avoid excessive API calls
  const debouncedSearchQuery = useDebounce(searchQuery, 500);

  const loadContainers = useCallback(async () => {
    if (!accounts[0]) return;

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
      const containersList = await graphApi.listContainers();
      setContainers(containersList);
    } catch (error: unknown) {
      logger.error("Failed to load containers", error);

      if (isConsentError(error)) {
        toast({
          variant: "destructive",
          title: "Admin Consent Required",
          description: "An administrator must grant consent to this application before you can access containers. Please contact your IT administrator.",
        });
      } else if (isForbiddenError(error)) {
        toast({
          variant: "destructive",
          title: "Access Denied",
          description: "You may need a OneDrive license or container permissions to view containers. Please contact your administrator.",
        });
      } else {
        toast({
          variant: "destructive",
          title: "Error",
          description: getErrorMessage(error),
        });
      }
    } finally {
      setLoading(false);
    }
  }, [accounts, instance]);

  useEffect(() => {
    if (accounts[0]) {
      loadContainers();
    }
  }, [accounts, loadContainers]);

  const handleSearch = useCallback(async () => {
    if (!searchQuery.trim()) {
      loadContainers();
      return;
    }

    try {
      setSearching(true);

      const response = await instance.acquireTokenSilent({
        scopes: graphScopes.fileStorage,
        account: accounts[0],
      });

      const graphApi = new GraphApiService(response.accessToken);
      const searchResults = await graphApi.searchContainers(searchQuery);
      setContainers(searchResults);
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
  }, [searchQuery, loadContainers, instance, accounts]);

  // Automatic debounced search
  useEffect(() => {
    if (debouncedSearchQuery.trim()) {
      handleSearch();
    } else if (searchQuery === "") {
      // Clear search when input is cleared
      loadContainers();
    }
  }, [debouncedSearchQuery, searchQuery, handleSearch, loadContainers]);

  const clearSearch = () => {
    setSearchQuery("");
    loadContainers();
  };


  const handleCreateContainer = async () => {
    if (!newContainer.name.trim()) {
      toast({
        variant: "destructive",
        title: "Error",
        description: "Container name is required",
      });
      return;
    }

    try {
      setCreating(true);
      const response = await instance.acquireTokenSilent({
        scopes: graphScopes.fileStorage,
        account: accounts[0],
      });

      const graphApi = new GraphApiService(response.accessToken);
      await graphApi.createContainer(newContainer.name, newContainer.description);

      toast({
        title: "Success",
        description: "Container created successfully",
      });

      setDialogOpen(false);
      setNewContainer({ name: "", description: "" });
      loadContainers();
    } catch (error: unknown) {
      logger.error("Failed to create container", error);

      if (isConsentError(error)) {
        toast({
          variant: "destructive",
          title: "Admin Consent Required",
          description: "An administrator must grant consent before you can create containers.",
        });
      } else {
        toast({
          variant: "destructive",
          title: "Error",
          description: getErrorMessage(error),
        });
      }
    } finally {
      setCreating(false);
    }
  };

  const openContainer = (container: Container) => {
    navigate(`/container/${container.id}`, { state: { containerName: container.displayName } });
  };

  const handleManagePermissions = (container: Container, e: React.MouseEvent) => {
    e.stopPropagation();
    setSelectedContainer(container);
    setPermissionsDialogOpen(true);
  };

  const handleRenameContainer = (container: Container, e: React.MouseEvent) => {
    e.stopPropagation();
    setRenamingContainer(container);
    setNewContainerName(container.displayName);
    setNewContainerDesc(container.description || "");
    setRenameDialogOpen(true);
  };

  const handleRenameSubmit = async () => {
    if (!renamingContainer || !newContainerName.trim()) {
      toast({
        variant: "destructive",
        title: "Error",
        description: "Container name is required",
      });
      return;
    }

    try {
      const response = await instance.acquireTokenSilent({
        scopes: graphScopes.fileStorage,
        account: accounts[0],
      });

      const graphApi = new GraphApiService(response.accessToken);
      await graphApi.updateContainer(
        renamingContainer.id,
        newContainerName,
        newContainerDesc
      );

      toast({
        title: "Success",
        description: "Container updated successfully",
      });

      setRenameDialogOpen(false);
      setRenamingContainer(null);
      loadContainers();
    } catch (error: unknown) {
      logger.error("Failed to rename container", error);
      toast({
        variant: "destructive",
        title: "Error",
        description: getErrorMessage(error),
      });
    }
  };

  const handleDeleteContainer = (container: Container, e: React.MouseEvent) => {
    e.stopPropagation();
    setContainerToDelete(container);
    setDeleteDialogOpen(true);
  };

  const confirmDeleteContainer = async () => {
    if (!containerToDelete) return;

    try {
      setDeleting(true);
      const response = await instance.acquireTokenSilent({
        scopes: graphScopes.fileStorage,
        account: accounts[0],
      });

      const graphApi = new GraphApiService(response.accessToken);
      await graphApi.deleteContainer(containerToDelete.id);

      toast({
        title: "Success",
        description: "Container deleted successfully",
      });

      setDeleteDialogOpen(false);
      setContainerToDelete(null);
      loadContainers();
    } catch (error: unknown) {
      logger.error("Failed to delete container", error);
      toast({
        variant: "destructive",
        title: "Error",
        description: getErrorMessage(error),
      });
    } finally {
      setDeleting(false);
    }
  };

  const handleBulkDelete = async () => {
    if (selectedContainers.length === 0) return;
    setBulkDeleteDialogOpen(true);
  };

  const confirmBulkDelete = async () => {
    if (selectedContainers.length === 0) return;

    setDeleting(true);

    try {
      const response = await instance.acquireTokenSilent({
        scopes: graphScopes.fileStorage,
        account: accounts[0],
      });

      const graphApi = new GraphApiService(response.accessToken);

      // Delete all selected containers
      const deletePromises = selectedContainers.map(containerId =>
        graphApi.deleteContainer(containerId)
      );

      await Promise.all(deletePromises);

      toast({
        title: "Success",
        description: `Successfully deleted ${selectedContainers.length} container(s)`,
      });

      // Clear selection and reload
      setSelectedContainers([]);
      setBulkDeleteDialogOpen(false);
      loadContainers();
    } catch (error: unknown) {
      logger.error("Failed to delete containers", error);
      toast({
        variant: "destructive",
        title: "Error",
        description: getErrorMessage(error),
      });
    } finally {
      setDeleting(false);
    }
  };

  return (
    <div className="min-h-screen flex flex-col bg-background">
      <SkipToContent />
      <Header />

      <main id="main-content" className="flex-1 container mx-auto px-6 py-8">
        <div className="mb-6">
          <div className="flex items-center justify-between mb-4">
            <div>
              <h2 className="text-3xl font-semibold text-foreground">Containers</h2>
              <p className="text-muted-foreground mt-2">Document storage and collaboration workspace</p>
            </div>
          </div>

          {/* Search Bar and Actions */}
          <div className="flex items-center justify-between gap-4">
            {/* Search Bar - Left Side */}
            <div className="flex flex-1 gap-2 max-w-md">
              <div className="relative flex-1">
                <Search className="absolute left-3 top-1/2 transform -translate-y-1/2 h-4 w-4 text-muted-foreground" />
                <Input
                  placeholder="Search containers..."
                  value={searchQuery}
                  onChange={(e) => setSearchQuery(e.target.value)}
                  className="pl-9 flex-1"
                  autoComplete="off"
                />
              </div>
              {searching && <Loader2 className="h-4 w-4 animate-spin" />}
              {searchQuery && (
                <Button variant="outline" onClick={clearSearch}>
                  Clear
                </Button>
              )}
            </div>

            {/* Actions - Right Side */}
            <div className="flex items-center gap-2">
              {/* Bulk Delete Button - Show when containers are selected */}
              {selectedContainers.length > 0 && (
                <Button
                  variant="destructive"
                  size="sm"
                  onClick={handleBulkDelete}
                  className="gap-2"
                >
                  <Trash2 className="h-4 w-4" />
                  Delete ({selectedContainers.length})
                </Button>
              )}

              <Dialog open={dialogOpen} onOpenChange={setDialogOpen}>
                <DialogTrigger asChild>
                  <Button size="lg" className="shadow-sm">
                    <Plus className="h-5 w-5 mr-2" />
                    Create Container
                  </Button>
                </DialogTrigger>
              <DialogContent>
              <DialogHeader>
                <DialogTitle>Create New Container</DialogTitle>
                <DialogDescription>
                  Create a new document container to organize your files
                </DialogDescription>
              </DialogHeader>
              <div className="space-y-4 py-4">
                <div className="space-y-2">
                  <Label htmlFor="name">Container Name *</Label>
                  <Input
                    id="name"
                    placeholder="Enter container name"
                    value={newContainer.name}
                    onChange={(e) => setNewContainer({ ...newContainer, name: e.target.value })}
                    autoComplete="off"
                    spellCheck="false"
                  />
                </div>
                <div className="space-y-2">
                  <Label htmlFor="description">Description (Optional)</Label>
                  <Textarea
                    id="description"
                    placeholder="Enter a brief description of this container"
                    value={newContainer.description}
                    onChange={(e) => setNewContainer({ ...newContainer, description: e.target.value })}
                    rows={3}
                  />
                </div>
              </div>
              <DialogFooter>
                <Button variant="outline" onClick={() => setDialogOpen(false)} disabled={creating}>
                  Cancel
                </Button>
                <Button onClick={handleCreateContainer} disabled={creating}>
                  {creating && <Loader2 className="mr-2 h-4 w-4 animate-spin" />}
                  Create Container
                </Button>
              </DialogFooter>
              </DialogContent>
            </Dialog>
            </div>
          </div>
        </div>

        {loading ? (
          <div className="flex items-center justify-center py-16">
            <Loader2 className="h-8 w-8 animate-spin text-primary" />
          </div>
        ) : containers.length === 0 ? (
          <Card className="border-dashed">
            <CardContent className="flex flex-col items-center justify-center py-16 text-center">
              <Folder className="h-16 w-16 text-muted-foreground mb-4" />
              <CardTitle className="mb-2">No containers yet</CardTitle>
              <CardDescription className="mb-6">
                Create your first container to get started
              </CardDescription>
              <Button onClick={() => setDialogOpen(true)}>
                <Plus className="h-4 w-4 mr-2" />
                Create First Container
              </Button>
            </CardContent>
          </Card>
        ) : (
          <div className="bg-card rounded-lg border overflow-hidden">
            <div className="overflow-x-auto">
              <table className="w-full">
                <thead className="bg-muted/50 border-b">
                  <tr>
                    <th className="text-left py-3 px-4 font-medium text-sm w-12">
                      <Checkbox
                        checked={selectedContainers.length === containers.length}
                        onCheckedChange={(checked) => {
                          if (checked) {
                            setSelectedContainers(containers.map(c => c.id));
                          } else {
                            setSelectedContainers([]);
                          }
                        }}
                      />
                    </th>
                    <th className="text-left py-3 px-4 font-medium text-sm">Display name</th>
                    <th className="text-left py-3 px-4 font-medium text-sm">Description</th>
                    <th className="text-left py-3 px-4 font-medium text-sm">Created</th>
                    <th className="text-right py-3 px-4 font-medium text-sm">Actions</th>
                  </tr>
                </thead>
                <tbody>
                  {containers.map((container) => (
                    <tr
                      key={container.id}
                      className="border-b last:border-0 hover:bg-muted/30 transition-colors group cursor-pointer"
                      onClick={() => openContainer(container)}
                    >
                      <td className="py-3 px-4" onClick={(e) => e.stopPropagation()}>
                        <Checkbox
                          checked={selectedContainers.includes(container.id)}
                          onCheckedChange={(checked) => {
                            if (checked) {
                              setSelectedContainers([...selectedContainers, container.id]);
                            } else {
                              setSelectedContainers(selectedContainers.filter(id => id !== container.id));
                            }
                          }}
                        />
                      </td>
                      <td className="py-3 px-4">
                        <p className="font-medium hover:underline">{container.displayName}</p>
                      </td>
                      <td className="py-3 px-4 text-sm text-muted-foreground">
                        {container.description || "—"}
                      </td>
                      <td className="py-3 px-4 text-sm text-muted-foreground">
                        {formatDateTime(container.createdDateTime)}
                      </td>
                      <td className="py-3 px-4" onClick={(e) => e.stopPropagation()}>
                        <div className="flex items-center gap-2 justify-end">
                          <DropdownMenu>
                            <DropdownMenuTrigger asChild>
                              <Button variant="ghost" size="sm" className="h-8 w-8 p-0" aria-label="Container options">
                                <MoreVertical className="h-4 w-4" />
                              </Button>
                            </DropdownMenuTrigger>
                            <DropdownMenuContent align="end">
                              <DropdownMenuItem onClick={(e) => handleRenameContainer(container, e)}>
                                <Edit3 className="h-4 w-4 mr-2" />
                                Rename
                              </DropdownMenuItem>
                              <DropdownMenuItem onClick={(e) => handleManagePermissions(container, e)}>
                                <Shield className="h-4 w-4 mr-2" />
                                Manage Permissions
                              </DropdownMenuItem>
                              <DropdownMenuItem
                                onClick={(e) => handleDeleteContainer(container, e)}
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

      {/* Rename Dialog */}
      <Dialog open={renameDialogOpen} onOpenChange={setRenameDialogOpen}>
        <DialogContent>
          <DialogHeader>
            <DialogTitle>Rename Container</DialogTitle>
            <DialogDescription>
              Update the name and description for this container
            </DialogDescription>
          </DialogHeader>
          <div className="space-y-4 py-4">
            <div className="space-y-2">
              <Label htmlFor="rename">Container Name *</Label>
              <Input
                id="rename"
                value={newContainerName}
                onChange={(e) => setNewContainerName(e.target.value)}
                placeholder="Enter container name"
                autoComplete="off"
                spellCheck="false"
              />
            </div>
            <div className="space-y-2">
              <Label htmlFor="rename-desc">Description (Optional)</Label>
              <Textarea
                id="rename-desc"
                value={newContainerDesc}
                onChange={(e) => setNewContainerDesc(e.target.value)}
                placeholder="Enter description"
                rows={3}
              />
            </div>
          </div>
          <DialogFooter>
            <Button variant="outline" onClick={() => setRenameDialogOpen(false)}>
              Cancel
            </Button>
            <Button onClick={handleRenameSubmit}>
              Save Changes
            </Button>
          </DialogFooter>
        </DialogContent>
      </Dialog>

      {/* Permissions Dialog */}
      {selectedContainer && (
        <PermissionsDialog
          open={permissionsDialogOpen}
          onOpenChange={setPermissionsDialogOpen}
          containerId={selectedContainer.id}
          title={`Permissions for ${selectedContainer.displayName}`}
          type="container"
        />
      )}

      {/* Single Delete Confirmation Dialog */}
      <Dialog open={deleteDialogOpen} onOpenChange={setDeleteDialogOpen}>
        <DialogContent className="sm:max-w-md">
          <DialogHeader>
            <DialogTitle>Delete Container</DialogTitle>
            <DialogDescription>
              Are you sure you want to delete "{containerToDelete?.displayName}"?
            </DialogDescription>
          </DialogHeader>
          <div className="py-4">
            <p className="text-sm text-muted-foreground">
              All files and folders in this container will be permanently deleted. This action cannot be undone.
            </p>
          </div>
          <DialogFooter>
            <Button
              variant="outline"
              onClick={() => {
                setDeleteDialogOpen(false);
                setContainerToDelete(null);
              }}
              disabled={deleting}
            >
              Cancel
            </Button>
            <Button variant="destructive" onClick={confirmDeleteContainer} disabled={deleting}>
              {deleting && <Loader2 className="mr-2 h-4 w-4 animate-spin" />}
              Delete
            </Button>
          </DialogFooter>
        </DialogContent>
      </Dialog>

      {/* Bulk Delete Confirmation Dialog */}
      <Dialog open={bulkDeleteDialogOpen} onOpenChange={setBulkDeleteDialogOpen}>
        <DialogContent className="sm:max-w-md">
          <DialogHeader>
            <DialogTitle>Delete {selectedContainers.length} Container{selectedContainers.length !== 1 ? 's' : ''}</DialogTitle>
            <DialogDescription>
              This action will permanently delete the selected container{selectedContainers.length !== 1 ? 's' : ''} and all their contents.
            </DialogDescription>
          </DialogHeader>
          <div className="py-4">
            <p className="text-sm text-muted-foreground mb-3">
              This action cannot be undone.
            </p>
            <div className="bg-muted/50 border rounded-lg p-3 max-h-40 overflow-y-auto">
              <ul className="space-y-1.5">
                {containers
                  .filter(c => selectedContainers.includes(c.id))
                  .map(container => (
                    <li key={container.id} className="text-sm">
                      <span className="truncate">{container.displayName}</span>
                    </li>
                  ))}
              </ul>
            </div>
          </div>
          <DialogFooter>
            <Button
              variant="outline"
              onClick={() => setBulkDeleteDialogOpen(false)}
              disabled={deleting}
            >
              Cancel
            </Button>
            <Button
              variant="destructive"
              onClick={confirmBulkDelete}
              disabled={deleting}
            >
              {deleting && <Loader2 className="mr-2 h-4 w-4 animate-spin" />}
              Delete
            </Button>
          </DialogFooter>
        </DialogContent>
      </Dialog>
    </div>
  );
};
