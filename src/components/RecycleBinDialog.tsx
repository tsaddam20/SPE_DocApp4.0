import { useState, useEffect, useCallback } from "react";
import { useMsal } from "@azure/msal-react";
import { GraphApiService, RecycleBinItem } from "@/services/graphApi";
import { graphScopes } from "@/config/msal";
import { formatDateTime, getErrorMessage } from "@/lib/utils";
import {
  Dialog,
  DialogContent,
  DialogDescription,
  DialogFooter,
  DialogHeader,
  DialogTitle,
} from "@/components/ui/dialog";
import {
  Table,
  TableBody,
  TableCell,
  TableHead,
  TableHeader,
  TableRow,
} from "@/components/ui/table";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { Badge } from "@/components/ui/badge";
import {
  AlertDialog,
  AlertDialogAction,
  AlertDialogCancel,
  AlertDialogContent,
  AlertDialogDescription,
  AlertDialogFooter,
  AlertDialogHeader,
  AlertDialogTitle,
} from "@/components/ui/alert-dialog";
import { Checkbox } from "@/components/ui/checkbox";
import {
  Trash2,
  RotateCcw,
  Loader2,
  Search,
  AlertTriangle,
  Clock
} from "lucide-react";
import { Icon } from "@fluentui/react/lib/Icon";
import { getFileTypeIconProps } from "@fluentui/react-file-type-icons";
import { Folder24Filled } from "@fluentui/react-icons";
import { toast } from "@/hooks/use-toast";
import { logger } from "@/lib/logger";
import { Card, CardContent } from "@/components/ui/card";

interface RecycleBinDialogProps {
  open: boolean;
  onOpenChange: (open: boolean) => void;
  containerId: string;
  containerName: string;
}

export const RecycleBinDialog = ({
  open,
  onOpenChange,
  containerId,
  containerName
}: RecycleBinDialogProps) => {
  const { instance, accounts } = useMsal();
  const [items, setItems] = useState<RecycleBinItem[]>([]);
  const [filteredItems, setFilteredItems] = useState<RecycleBinItem[]>([]);
  const [loading, setLoading] = useState(false);
  const [searchQuery, setSearchQuery] = useState("");
  const [selectedItems, setSelectedItems] = useState<string[]>([]);
  const [restoring, setRestoring] = useState(false);
  const [deleting, setDeleting] = useState(false);
  const [confirmDeleteOpen, setConfirmDeleteOpen] = useState(false);
  const [itemToDelete, setItemToDelete] = useState<RecycleBinItem | null>(null);
  const [bulkDeleteOpen, setBulkDeleteOpen] = useState(false);

  // Load recycle bin items
  const loadRecycleBinItems = useCallback(async () => {
    if (!accounts[0]) return;

    try {
      setLoading(true);

      const response = await instance.acquireTokenSilent({
        scopes: graphScopes.fileStorage,
        account: accounts[0],
      });

      const graphApi = new GraphApiService(response.accessToken);
      const recycleBinItems = await graphApi.listRecycleBinItems(containerId);

      // Debug: Log first item to see what properties are available
      if (recycleBinItems.length > 0) {
        logger.info("Sample recycle bin item:", recycleBinItems[0]);
      }

      setItems(recycleBinItems);
      setFilteredItems(recycleBinItems);
    } catch (error: unknown) {
      logger.error("Failed to load recycle bin items", error);
      toast({
        variant: "destructive",
        title: "Error",
        description: getErrorMessage(error),
      });
    } finally {
      setLoading(false);
    }
  }, [accounts, instance, containerId]);

  // Filter items based on search query
  useEffect(() => {
    if (searchQuery.trim() === "") {
      setFilteredItems(items);
    } else {
      const query = searchQuery.toLowerCase();
      const filtered = items.filter(item =>
        item.name.toLowerCase().includes(query)
      );
      setFilteredItems(filtered);
    }
  }, [searchQuery, items]);

  // Load items when dialog opens
  useEffect(() => {
    if (open) {
      loadRecycleBinItems();
      setSearchQuery("");
      setSelectedItems([]);
    }
  }, [open, loadRecycleBinItems]);

  // Calculate days until permanent deletion (default 93 days retention)
  const getDaysRemaining = (deletedDateTime: string) => {
    const deletedDate = new Date(deletedDateTime);
    const now = new Date();
    const retentionDays = 93; // Default SharePoint Embedded retention
    const expiryDate = new Date(deletedDate);
    expiryDate.setDate(expiryDate.getDate() + retentionDays);

    const daysRemaining = Math.ceil((expiryDate.getTime() - now.getTime()) / (1000 * 60 * 60 * 24));
    return Math.max(0, daysRemaining);
  };

  // Format file size
  const formatSize = (bytes?: number) => {
    if (!bytes) return "—";
    const sizes = ["Bytes", "KB", "MB", "GB"];
    if (bytes === 0) return "0 Bytes";
    const i = Math.floor(Math.log(bytes) / Math.log(1024));
    return Math.round(bytes / Math.pow(1024, i) * 100) / 100 + " " + sizes[i];
  };

  // Get file icon based on extension or folder
  const getFileIcon = (item: RecycleBinItem) => {
    // Check if it's a folder
    // Folders typically have no size or have the folder property
    if (item.folder || (!item.size && !item.name.includes('.'))) {
      return <Folder24Filled primaryFill='#FFCE3D' />;
    }

    const lastDotIndex = item.name.lastIndexOf('.');
    const extension = lastDotIndex > 0 ? item.name.substring(lastDotIndex + 1) : '';

    const iconProps = getFileTypeIconProps({
      extension: extension,
      size: 20,
      imageFileType: 'svg'
    });

    return <Icon {...iconProps} style={{ fontSize: '20px', display: 'inline-block' }} />;
  };

  // Restore single item
  const handleRestore = async (item: RecycleBinItem) => {
    try {
      setRestoring(true);

      const response = await instance.acquireTokenSilent({
        scopes: graphScopes.fileStorage,
        account: accounts[0],
      });

      const graphApi = new GraphApiService(response.accessToken);
      // Use bulk API with single item ID
      await graphApi.restoreRecycleBinItems(containerId, [item.id]);

      toast({
        title: "Success",
        description: `"${item.name}" has been restored`,
      });

      // Reload items
      await loadRecycleBinItems();
    } catch (error: unknown) {
      logger.error("Failed to restore item", error);
      toast({
        variant: "destructive",
        title: "Error",
        description: getErrorMessage(error),
      });
    } finally {
      setRestoring(false);
    }
  };

  // Restore multiple items
  const handleBulkRestore = async () => {
    if (selectedItems.length === 0) return;

    try {
      setRestoring(true);

      const response = await instance.acquireTokenSilent({
        scopes: graphScopes.fileStorage,
        account: accounts[0],
      });

      const graphApi = new GraphApiService(response.accessToken);

      // Use bulk API with array of item IDs
      await graphApi.restoreRecycleBinItems(containerId, selectedItems);

      toast({
        title: "Success",
        description: `${selectedItems.length} item(s) have been restored`,
      });

      setSelectedItems([]);
      await loadRecycleBinItems();
    } catch (error: unknown) {
      logger.error("Failed to restore items", error);
      toast({
        variant: "destructive",
        title: "Error",
        description: getErrorMessage(error),
      });
    } finally {
      setRestoring(false);
    }
  };

  // Permanently delete single item
  const handlePermanentDelete = async (item: RecycleBinItem) => {
    setItemToDelete(item);
    setConfirmDeleteOpen(true);
  };

  const confirmPermanentDelete = async () => {
    if (!itemToDelete) return;

    try {
      setDeleting(true);

      const response = await instance.acquireTokenSilent({
        scopes: graphScopes.fileStorage,
        account: accounts[0],
      });

      const graphApi = new GraphApiService(response.accessToken);
      // Use bulk API with single item ID
      await graphApi.permanentlyDeleteRecycleBinItems(containerId, [itemToDelete.id]);

      toast({
        title: "Success",
        description: `"${itemToDelete.name}" has been permanently deleted`,
      });

      setConfirmDeleteOpen(false);
      setItemToDelete(null);
      await loadRecycleBinItems();
    } catch (error: unknown) {
      logger.error("Failed to permanently delete item", error);
      toast({
        variant: "destructive",
        title: "Error",
        description: getErrorMessage(error),
      });
    } finally {
      setDeleting(false);
    }
  };

  // Bulk permanent delete
  const handleBulkDelete = () => {
    if (selectedItems.length === 0) return;
    setBulkDeleteOpen(true);
  };

  const confirmBulkDelete = async () => {
    if (selectedItems.length === 0) return;

    try {
      setDeleting(true);

      const response = await instance.acquireTokenSilent({
        scopes: graphScopes.fileStorage,
        account: accounts[0],
      });

      const graphApi = new GraphApiService(response.accessToken);

      // Use bulk API with array of item IDs
      await graphApi.permanentlyDeleteRecycleBinItems(containerId, selectedItems);

      toast({
        title: "Success",
        description: `${selectedItems.length} item(s) have been permanently deleted`,
      });

      setSelectedItems([]);
      setBulkDeleteOpen(false);
      await loadRecycleBinItems();
    } catch (error: unknown) {
      logger.error("Failed to permanently delete items", error);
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
    <>
      <Dialog open={open} onOpenChange={onOpenChange}>
        <DialogContent className="max-w-5xl max-h-[85vh] flex flex-col">
          <DialogHeader>
            <DialogTitle className="flex items-center gap-2">
              <Trash2 className="h-5 w-5" />
              Recycle Bin - {containerName}
            </DialogTitle>
            <DialogDescription>
              Deleted items are kept for 93 days before permanent deletion.
              You can restore or permanently delete items from here.
            </DialogDescription>
          </DialogHeader>

          {/* Search and Actions Bar */}
          <div className="flex items-center gap-3 py-3">
            {/* Search */}
            <div className="relative flex-1">
              <Search className="absolute left-3 top-1/2 transform -translate-y-1/2 h-4 w-4 text-muted-foreground" />
              <Input
                placeholder="Search deleted items..."
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                className="pl-9"
                autoComplete="off"
              />
            </div>

            {/* Bulk Actions */}
            {selectedItems.length > 0 && (
              <div className="flex gap-2">
                <Button
                  variant="outline"
                  size="sm"
                  onClick={handleBulkRestore}
                  disabled={restoring || deleting}
                  className="gap-2"
                >
                  <RotateCcw className="h-4 w-4" />
                  Restore ({selectedItems.length})
                </Button>
                <Button
                  variant="destructive"
                  size="sm"
                  onClick={handleBulkDelete}
                  disabled={restoring || deleting}
                  className="gap-2"
                >
                  <Trash2 className="h-4 w-4" />
                  Delete ({selectedItems.length})
                </Button>
              </div>
            )}
          </div>

          {/* Content */}
          <div className="flex-1 overflow-auto border rounded-lg">
            {loading ? (
              <div className="flex items-center justify-center py-16">
                <Loader2 className="h-8 w-8 animate-spin text-primary" />
              </div>
            ) : filteredItems.length === 0 ? (
              <Card className="border-none shadow-none">
                <CardContent className="flex flex-col items-center justify-center py-16 text-center">
                  <Trash2 className="h-16 w-16 text-muted-foreground mb-4" />
                  {searchQuery ? (
                    <>
                      <p className="text-lg font-medium">No items found</p>
                      <p className="text-sm text-muted-foreground mt-2">
                        Try a different search term
                      </p>
                    </>
                  ) : (
                    <>
                      <p className="text-lg font-medium">Recycle bin is empty</p>
                      <p className="text-sm text-muted-foreground mt-2">
                        Deleted items will appear here
                      </p>
                    </>
                  )}
                </CardContent>
              </Card>
            ) : (
              <Table>
                <TableHeader>
                  <TableRow>
                    <TableHead className="w-12">
                      <Checkbox
                        checked={selectedItems.length === filteredItems.length}
                        onCheckedChange={(checked) => {
                          if (checked) {
                            setSelectedItems(filteredItems.map(item => item.id));
                          } else {
                            setSelectedItems([]);
                          }
                        }}
                      />
                    </TableHead>
                    <TableHead>Name</TableHead>
                    <TableHead>Size</TableHead>
                    <TableHead>Deleted</TableHead>
                    <TableHead>Deleted By</TableHead>
                    <TableHead>Expires In</TableHead>
                    <TableHead className="w-40 text-right">Actions</TableHead>
                  </TableRow>
                </TableHeader>
                <TableBody>
                  {filteredItems.map((item) => {
                    const daysRemaining = getDaysRemaining(item.deletedDateTime);
                    const isExpiringSoon = daysRemaining <= 7;

                    return (
                      <TableRow key={item.id}>
                        <TableCell onClick={(e) => e.stopPropagation()}>
                          <Checkbox
                            checked={selectedItems.includes(item.id)}
                            onCheckedChange={(checked) => {
                              if (checked) {
                                setSelectedItems([...selectedItems, item.id]);
                              } else {
                                setSelectedItems(selectedItems.filter(id => id !== item.id));
                              }
                            }}
                          />
                        </TableCell>
                        <TableCell>
                          <div className="flex items-center gap-2">
                            {getFileIcon(item)}
                            <span className="font-medium">{item.name}</span>
                          </div>
                        </TableCell>
                        <TableCell className="text-sm text-muted-foreground">
                          {formatSize(item.size)}
                        </TableCell>
                        <TableCell className="text-sm text-muted-foreground">
                          {formatDateTime(item.deletedDateTime)}
                        </TableCell>
                        <TableCell className="text-sm text-muted-foreground">
                          {item.deletedBy?.user?.displayName || "—"}
                        </TableCell>
                        <TableCell>
                          <Badge
                            variant={isExpiringSoon ? "destructive" : "secondary"}
                            className="gap-1"
                          >
                            <Clock className="h-3 w-3" />
                            {daysRemaining} day{daysRemaining !== 1 ? 's' : ''}
                          </Badge>
                        </TableCell>
                        <TableCell onClick={(e) => e.stopPropagation()}>
                          <div className="flex justify-end gap-2">
                            <Button
                              variant="outline"
                              size="sm"
                              onClick={() => handleRestore(item)}
                              disabled={restoring || deleting}
                              className="gap-1"
                            >
                              <RotateCcw className="h-3 w-3" />
                              Restore
                            </Button>
                            <Button
                              variant="ghost"
                              size="sm"
                              onClick={() => handlePermanentDelete(item)}
                              disabled={restoring || deleting}
                              className="gap-1 text-destructive hover:text-destructive"
                            >
                              <Trash2 className="h-3 w-3" />
                              Delete
                            </Button>
                          </div>
                        </TableCell>
                      </TableRow>
                    );
                  })}
                </TableBody>
              </Table>
            )}
          </div>

          {/* Footer with info */}
          {items.length > 0 && (
            <div className="flex items-center justify-between pt-3 border-t text-sm text-muted-foreground">
              <div className="flex items-center gap-2">
                <AlertTriangle className="h-4 w-4" />
                <span>Items are permanently deleted after 93 days</span>
              </div>
              <span>{filteredItems.length} of {items.length} item(s)</span>
            </div>
          )}

          <DialogFooter>
            <Button variant="outline" onClick={() => onOpenChange(false)}>
              Close
            </Button>
          </DialogFooter>
        </DialogContent>
      </Dialog>

      {/* Single Item Delete Confirmation */}
      <AlertDialog open={confirmDeleteOpen} onOpenChange={setConfirmDeleteOpen}>
        <AlertDialogContent>
          <AlertDialogHeader>
            <AlertDialogTitle>Permanently Delete Item</AlertDialogTitle>
            <AlertDialogDescription>
              Are you sure you want to permanently delete "{itemToDelete?.name}"?
              <br /><br />
              <strong className="text-destructive">This action cannot be undone.</strong>
              The item will be permanently removed and cannot be recovered.
            </AlertDialogDescription>
          </AlertDialogHeader>
          <AlertDialogFooter>
            <AlertDialogCancel disabled={deleting}>Cancel</AlertDialogCancel>
            <AlertDialogAction
              onClick={confirmPermanentDelete}
              disabled={deleting}
              className="bg-destructive text-destructive-foreground hover:bg-destructive/90"
            >
              {deleting && <Loader2 className="mr-2 h-4 w-4 animate-spin" />}
              Permanently Delete
            </AlertDialogAction>
          </AlertDialogFooter>
        </AlertDialogContent>
      </AlertDialog>

      {/* Bulk Delete Confirmation */}
      <AlertDialog open={bulkDeleteOpen} onOpenChange={setBulkDeleteOpen}>
        <AlertDialogContent>
          <AlertDialogHeader>
            <AlertDialogTitle>Permanently Delete {selectedItems.length} Item(s)</AlertDialogTitle>
            <AlertDialogDescription>
              Are you sure you want to permanently delete {selectedItems.length} selected item(s)?
              <br /><br />
              <strong className="text-destructive">This action cannot be undone.</strong>
              These items will be permanently removed and cannot be recovered.
            </AlertDialogDescription>
          </AlertDialogHeader>
          <AlertDialogFooter>
            <AlertDialogCancel disabled={deleting}>Cancel</AlertDialogCancel>
            <AlertDialogAction
              onClick={confirmBulkDelete}
              disabled={deleting}
              className="bg-destructive text-destructive-foreground hover:bg-destructive/90"
            >
              {deleting && <Loader2 className="mr-2 h-4 w-4 animate-spin" />}
              Permanently Delete All
            </AlertDialogAction>
          </AlertDialogFooter>
        </AlertDialogContent>
      </AlertDialog>
    </>
  );
};
