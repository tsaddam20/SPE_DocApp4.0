import { useState, useEffect, useMemo, useCallback } from "react";
import { useMsal } from "@azure/msal-react";
import { GraphApiService, Permission } from "@/services/graphApi";
import { graphScopes } from "@/config/msal";
import { getErrorMessage } from "@/lib/utils";
import { logger } from "@/lib/logger";
import {
  Dialog,
  DialogContent,
  DialogDescription,
  DialogFooter,
  DialogHeader,
  DialogTitle,
} from "@/components/ui/dialog";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import {
  Select,
  SelectContent,
  SelectItem,
  SelectTrigger,
  SelectValue,
} from "@/components/ui/select";
import {
  Table,
  TableBody,
  TableCell,
  TableHead,
  TableHeader,
  TableRow,
} from "@/components/ui/table";
import { Badge } from "@/components/ui/badge";
import { Checkbox } from "@/components/ui/checkbox";
import { Loader2, Trash2, UserPlus, Edit2, Search, ChevronLeft, ChevronRight } from "lucide-react";
import { toast } from "@/hooks/use-toast";

interface PermissionsDialogProps {
  open: boolean;
  onOpenChange: (open: boolean) => void;
  containerId?: string;
  driveId?: string;
  itemId?: string;
  title: string;
  type: "container" | "item";
}

export const PermissionsDialog = ({
  open,
  onOpenChange,
  containerId,
  driveId,
  itemId,
  title,
  type,
}: PermissionsDialogProps) => {
  const { instance, accounts } = useMsal();
  const [permissions, setPermissions] = useState<Permission[]>([]);
  const [loading, setLoading] = useState(false);
  const [adding, setAdding] = useState(false);
  const [newUserEmail, setNewUserEmail] = useState("");
  const [newUserRole, setNewUserRole] = useState<string>(type === "item" ? "read" : "reader");
  const [showAddForm, setShowAddForm] = useState(false);
  const [editingPermission, setEditingPermission] = useState<Permission | null>(null);
  const [editRole, setEditRole] = useState<string>("");
  const [currentUserRole, setCurrentUserRole] = useState<string | null>(null);

  // Scalability features
  const [searchQuery, setSearchQuery] = useState("");
  const [roleFilter, setRoleFilter] = useState<string>("all");
  const [currentPage, setCurrentPage] = useState(1);
  const [selectedPermissions, setSelectedPermissions] = useState<Set<string>>(new Set());
  const [bulkDeleting, setBulkDeleting] = useState(false);
  const [deleteDialogOpen, setDeleteDialogOpen] = useState(false);
  const [permissionToDelete, setPermissionToDelete] = useState<Permission | null>(null);
  const itemsPerPage = 25;

  const loadPermissions = useCallback(async () => {
    try {
      setLoading(true);
      const response = await instance.acquireTokenSilent({
        scopes: graphScopes.fileStorage,
        account: accounts[0],
      });

      const graphApi = new GraphApiService(response.accessToken);
      let perms: Permission[];
      let containerPerms: Permission[] = [];

      if (type === "container" && containerId) {
        perms = await graphApi.listContainerPermissions(containerId);
      } else if (type === "item" && driveId && itemId) {
        // Get file/item permissions
        perms = await graphApi.listItemPermissions(driveId, itemId);

        // Also get container permissions to show inherited permissions
        // Since driveId is the containerId in SharePoint Embedded
        try {
          containerPerms = await graphApi.listContainerPermissions(driveId);

          // Mark container permissions as inherited
          containerPerms = containerPerms.map(p => ({
            ...p,
            inheritedFrom: {
              id: driveId,
              path: "/Container",
            },
          }));

          // Merge: direct permissions first, then inherited
          perms = [...perms, ...containerPerms];
        } catch (error) {
          logger.error("Failed to load container permissions for item:", error);
        }
      } else {
        perms = [];
      }

      setPermissions(perms);

      // Find current user's role (check both direct and inherited)
      const currentUserEmail = accounts[0]?.username?.toLowerCase();
      const currentUserPerm = perms.find(
        (p) =>
          p.grantedToV2?.user?.email?.toLowerCase() === currentUserEmail ||
          p.grantedToV2?.user?.userPrincipalName?.toLowerCase() === currentUserEmail
      );

      if (currentUserPerm && currentUserPerm.roles.length > 0) {
        setCurrentUserRole(currentUserPerm.roles[0].toLowerCase());
      } else {
        setCurrentUserRole(null);
      }
    } catch (error) {
      logger.error("Failed to load permissions:", error);
      toast({
        variant: "destructive",
        title: "Error",
        description: "Failed to load permissions",
      });
    } finally {
      setLoading(false);
    }
  }, [instance, accounts, type, containerId, driveId, itemId]);

  useEffect(() => {
    if (open) {
      loadPermissions();
      setShowAddForm(false);
      setNewUserEmail("");
      setNewUserRole(type === "item" ? "read" : "reader");
      setSearchQuery("");
      setRoleFilter("all");
      setCurrentPage(1);
      setSelectedPermissions(new Set());
    }
  }, [open, loadPermissions, type]);

  // Filter and paginate permissions
  const filteredPermissions = useMemo(() => {
    return permissions.filter((perm) => {
      const matchesSearch =
        searchQuery === "" ||
        perm.grantedToV2?.user?.displayName?.toLowerCase().includes(searchQuery.toLowerCase()) ||
        perm.grantedToV2?.user?.email?.toLowerCase().includes(searchQuery.toLowerCase()) ||
        perm.grantedToV2?.user?.userPrincipalName?.toLowerCase().includes(searchQuery.toLowerCase());

      const matchesRole =
        roleFilter === "all" ||
        perm.roles.some((role) => role.toLowerCase() === roleFilter.toLowerCase());

      return matchesSearch && matchesRole;
    });
  }, [permissions, searchQuery, roleFilter]);

  const totalPages = Math.ceil(filteredPermissions.length / itemsPerPage);
  const paginatedPermissions = useMemo(() => {
    const startIndex = (currentPage - 1) * itemsPerPage;
    return filteredPermissions.slice(startIndex, startIndex + itemsPerPage);
  }, [filteredPermissions, currentPage, itemsPerPage]);

  // Reset to page 1 when filters change
  useEffect(() => {
    setCurrentPage(1);
  }, [searchQuery, roleFilter]);

  const handleSelectAll = (checked: boolean) => {
    if (checked) {
      const selectableIds = paginatedPermissions
        .filter((p) => !p.inheritedFrom)
        .map((p) => p.id);
      setSelectedPermissions(new Set(selectableIds));
    } else {
      setSelectedPermissions(new Set());
    }
  };

  const handleSelectPermission = (permissionId: string, checked: boolean) => {
    const newSelected = new Set(selectedPermissions);
    if (checked) {
      newSelected.add(permissionId);
    } else {
      newSelected.delete(permissionId);
    }
    setSelectedPermissions(newSelected);
  };

  const handleAddPermission = async () => {
    if (!newUserEmail.trim()) {
      toast({
        variant: "destructive",
        title: "Error",
        description: "Please enter a valid email",
      });
      return;
    }

    try {
      setAdding(true);
      const response = await instance.acquireTokenSilent({
        scopes: graphScopes.fileStorage,
        account: accounts[0],
      });

      const graphApi = new GraphApiService(response.accessToken);

      if (type === "container" && containerId) {
        await graphApi.addContainerPermission(
          containerId,
          newUserEmail,
          newUserRole as "reader" | "writer" | "manager" | "owner"
        );
      } else if (type === "item" && driveId && itemId) {
        await graphApi.addItemPermission(
          driveId,
          itemId,
          newUserEmail,
          newUserRole as "read" | "write" | "owner"
        );
      }

      toast({
        title: "Success",
        description: "Permission added successfully",
      });

      setShowAddForm(false);
      setNewUserEmail("");
      setNewUserRole(type === "item" ? "read" : "reader");
      loadPermissions();
    } catch (error: unknown) {
      logger.error("Failed to add permission:", error);
      toast({
        variant: "destructive",
        title: "Error",
        description: getErrorMessage(error),
      });
    } finally {
      setAdding(false);
    }
  };

  const handleEditPermission = (permission: Permission) => {
    setEditingPermission(permission);
    setEditRole(permission.roles[0]);
  };

  const handleUpdatePermission = async () => {
    if (!editingPermission) return;

    try {
      const response = await instance.acquireTokenSilent({
        scopes: graphScopes.fileStorage,
        account: accounts[0],
      });

      const graphApi = new GraphApiService(response.accessToken);

      if (type === "container" && containerId) {
        await graphApi.updateContainerPermission(
          containerId,
          editingPermission.id,
          editRole as "reader" | "writer" | "manager" | "owner"
        );
      } else {
        toast({
          variant: "destructive",
          title: "Not Supported",
          description: "Updating file permissions is not supported by the API. Please delete and re-add.",
        });
        setEditingPermission(null);
        return;
      }

      toast({
        title: "Success",
        description: "Permission updated successfully",
      });

      setEditingPermission(null);
      loadPermissions();
    } catch (error: unknown) {
      logger.error("Failed to update permission:", error);
      toast({
        variant: "destructive",
        title: "Error",
        description: getErrorMessage(error),
      });
    }
  };

  const handleDeletePermission = (permission: Permission) => {
    setPermissionToDelete(permission);
    setDeleteDialogOpen(true);
  };

  const confirmDeletePermission = async () => {
    if (!permissionToDelete) return;

    try {
      const response = await instance.acquireTokenSilent({
        scopes: graphScopes.fileStorage,
        account: accounts[0],
      });

      const graphApi = new GraphApiService(response.accessToken);

      if (type === "container" && containerId) {
        await graphApi.deleteContainerPermission(containerId, permissionToDelete.id);
      } else if (type === "item" && driveId && itemId) {
        await graphApi.deleteItemPermission(driveId, itemId, permissionToDelete.id);
      }

      toast({
        title: "Success",
        description: "Permission removed successfully",
      });

      setDeleteDialogOpen(false);
      setPermissionToDelete(null);
      loadPermissions();
    } catch (error: unknown) {
      logger.error("Failed to delete permission:", error);
      toast({
        variant: "destructive",
        title: "Error",
        description: getErrorMessage(error),
      });
    }
  };

  const handleBulkDelete = async () => {
    if (selectedPermissions.size === 0) return;

    try {
      setBulkDeleting(true);
      const response = await instance.acquireTokenSilent({
        scopes: graphScopes.fileStorage,
        account: accounts[0],
      });

      const graphApi = new GraphApiService(response.accessToken);

      // Delete all selected permissions
      const deletePromises = Array.from(selectedPermissions).map((permissionId) => {
        if (type === "container" && containerId) {
          return graphApi.deleteContainerPermission(containerId, permissionId);
        } else if (type === "item" && driveId && itemId) {
          return graphApi.deleteItemPermission(driveId, itemId, permissionId);
        }
        return Promise.resolve();
      });

      await Promise.all(deletePromises);

      toast({
        title: "Success",
        description: `${selectedPermissions.size} permission(s) removed successfully`,
      });

      setSelectedPermissions(new Set());
      loadPermissions();
    } catch (error: unknown) {
      logger.error("Failed to delete permissions:", error);
      toast({
        variant: "destructive",
        title: "Error",
        description: getErrorMessage(error),
      });
    } finally {
      setBulkDeleting(false);
    }
  };


  // Check if current user can manage permissions
  const canManagePermissions = () => {
    if (!currentUserRole) return false;

    const role = currentUserRole.toLowerCase();

    // For containers: owner and manager can manage permissions
    if (type === "container") {
      return role === "owner" || role === "manager" || role === "principalowner";
    }

    // For files: owner and manager (if inherited from container) can manage
    // Note: In restrictive model, only owners/managers can add permissions
    return role === "owner" || role === "manager" || role === "principalowner";
  };

  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent className="max-w-3xl max-h-[80vh] overflow-y-auto">
        <DialogHeader>
          <DialogTitle>Manage Permissions</DialogTitle>
          <DialogDescription asChild>
            <div className="space-y-2">
              <div>{title}</div>
              {currentUserRole && (
                <div className="flex items-center gap-2">
                  <span className="text-sm text-muted-foreground">Your role:</span>
                  <Badge variant="outline" className="text-xs">
                    {currentUserRole.toUpperCase()}
                  </Badge>
                </div>
              )}
              {type === "item" && (
                <div className="bg-muted/50 border rounded-md p-3 mt-2">
                  <div className="text-xs text-muted-foreground">
                    <strong>Note:</strong> Files/folders inherit container permissions (locked).
                    You can add additive permissions to grant specific users additional access.
                  </div>
                </div>
              )}
            </div>
          </DialogDescription>
        </DialogHeader>

        <div className="space-y-4 py-4">
          {loading ? (
            <div className="flex items-center justify-center py-8">
              <Loader2 className="h-6 w-6 animate-spin text-primary" />
            </div>
          ) : (
            <>
              {/* Search and Filter Controls */}
              <div className="flex flex-col sm:flex-row gap-3">
                <div className="relative flex-1">
                  <Search className="absolute left-3 top-1/2 -translate-y-1/2 h-4 w-4 text-muted-foreground" />
                  <Input
                    placeholder="Search by name or email..."
                    value={searchQuery}
                    onChange={(e) => setSearchQuery(e.target.value)}
                    className="pl-9"
                    autoComplete="off"
                  />
                </div>
                <Select value={roleFilter} onValueChange={setRoleFilter}>
                  <SelectTrigger className="w-full sm:w-[180px]">
                    <SelectValue placeholder="Filter by role" />
                  </SelectTrigger>
                  <SelectContent>
                    <SelectItem value="all">All Roles</SelectItem>
                    <SelectItem value="owner">Owner</SelectItem>
                    <SelectItem value="manager">Manager</SelectItem>
                    <SelectItem value="writer">Writer</SelectItem>
                    <SelectItem value="reader">Reader</SelectItem>
                    {type === "item" && (
                      <>
                        <SelectItem value="write">Write</SelectItem>
                        <SelectItem value="read">Read</SelectItem>
                      </>
                    )}
                  </SelectContent>
                </Select>
              </div>

              {/* Bulk Actions Bar */}
              {selectedPermissions.size > 0 && canManagePermissions() && (
                <div className="bg-muted/50 border rounded-lg p-3 flex items-center justify-between">
                  <span className="text-sm font-medium">
                    {selectedPermissions.size} selected
                  </span>
                  <Button
                    variant="destructive"
                    size="sm"
                    onClick={handleBulkDelete}
                    disabled={bulkDeleting}
                  >
                    {bulkDeleting ? (
                      <>
                        <Loader2 className="mr-2 h-4 w-4 animate-spin" />
                        Removing...
                      </>
                    ) : (
                      <>
                        <Trash2 className="mr-2 h-4 w-4" />
                        Remove Selected
                      </>
                    )}
                  </Button>
                </div>
              )}

              {/* Results Summary */}
              <div className="text-sm text-muted-foreground">
                Showing {paginatedPermissions.length} of {filteredPermissions.length} permission{filteredPermissions.length !== 1 ? "s" : ""}
                {searchQuery || roleFilter !== "all" ? ` (filtered from ${permissions.length} total)` : ""}
              </div>

              {/* Permissions List */}
              <div className="border rounded-lg">
                <Table>
                  <TableHeader>
                    <TableRow>
                      {canManagePermissions() && (
                        <TableHead className="w-12">
                          <Checkbox
                            checked={
                              paginatedPermissions.filter((p) => !p.inheritedFrom).length > 0 &&
                              paginatedPermissions
                                .filter((p) => !p.inheritedFrom)
                                .every((p) => selectedPermissions.has(p.id))
                            }
                            onCheckedChange={handleSelectAll}
                          />
                        </TableHead>
                      )}
                      <TableHead>User</TableHead>
                      <TableHead>Email</TableHead>
                      <TableHead>Role</TableHead>
                      <TableHead className="w-24">Actions</TableHead>
                    </TableRow>
                  </TableHeader>
                  <TableBody>
                    {paginatedPermissions.length === 0 ? (
                      <TableRow>
                        <TableCell colSpan={canManagePermissions() ? 5 : 4} className="text-center text-muted-foreground py-8">
                          {searchQuery || roleFilter !== "all"
                            ? "No permissions match your filters"
                            : "No permissions found"}
                        </TableCell>
                      </TableRow>
                    ) : (
                      paginatedPermissions.map((permission) => (
                        <TableRow key={permission.id}>
                          {canManagePermissions() && (
                            <TableCell>
                              {!permission.inheritedFrom ? (
                                <Checkbox
                                  checked={selectedPermissions.has(permission.id)}
                                  onCheckedChange={(checked) =>
                                    handleSelectPermission(permission.id, checked as boolean)
                                  }
                                />
                              ) : (
                                <span className="text-muted-foreground text-xs">—</span>
                              )}
                            </TableCell>
                          )}
                          <TableCell className="font-medium">
                            {permission.grantedToV2?.user?.displayName || "Unknown User"}
                          </TableCell>
                          <TableCell className="text-sm text-muted-foreground">
                            {permission.grantedToV2?.user?.email ||
                             permission.grantedToV2?.user?.userPrincipalName ||
                             "—"}
                          </TableCell>
                          <TableCell>
                            <div className="flex gap-1.5 flex-wrap items-center">
                              {permission.roles.map((role) => (
                                <Badge
                                  key={role}
                                  variant="outline"
                                  className="text-xs"
                                >
                                  {role.charAt(0).toUpperCase() + role.slice(1)}
                                </Badge>
                              ))}
                              {permission.inheritedFrom && (
                                <Badge variant="secondary" className="text-xs">
                                  Inherited
                                </Badge>
                              )}
                            </div>
                          </TableCell>
                          <TableCell>
                            {canManagePermissions() ? (
                              <div className="flex items-center gap-1">
                                {!permission.inheritedFrom && type === "container" && (
                                  <Button
                                    variant="ghost"
                                    size="sm"
                                    onClick={() => handleEditPermission(permission)}
                                  >
                                    <Edit2 className="h-4 w-4" />
                                  </Button>
                                )}
                                {!permission.inheritedFrom && (
                                  <Button
                                    variant="ghost"
                                    size="sm"
                                    onClick={() => handleDeletePermission(permission)}
                                  >
                                    <Trash2 className="h-4 w-4" />
                                  </Button>
                                )}
                                {permission.inheritedFrom && (
                                  <span className="text-xs text-muted-foreground">
                                    —
                                  </span>
                                )}
                              </div>
                            ) : (
                              <span className="text-xs text-muted-foreground">—</span>
                            )}
                          </TableCell>
                        </TableRow>
                      ))
                    )}
                  </TableBody>
                </Table>
              </div>

              {/* Pagination Controls */}
              {totalPages > 1 && (
                <div className="flex items-center justify-between">
                  <div className="text-sm text-muted-foreground">
                    Page {currentPage} of {totalPages}
                  </div>
                  <div className="flex gap-2">
                    <Button
                      variant="outline"
                      size="sm"
                      onClick={() => setCurrentPage((p) => Math.max(1, p - 1))}
                      disabled={currentPage === 1}
                    >
                      <ChevronLeft className="h-4 w-4 mr-1" />
                      Previous
                    </Button>
                    <Button
                      variant="outline"
                      size="sm"
                      onClick={() => setCurrentPage((p) => Math.min(totalPages, p + 1))}
                      disabled={currentPage === totalPages}
                    >
                      Next
                      <ChevronRight className="h-4 w-4 ml-1" />
                    </Button>
                  </div>
                </div>
              )}

              {/* Add Permission Form */}
              {canManagePermissions() && (
                <>
                  {!showAddForm ? (
                    <Button onClick={() => setShowAddForm(true)} className="w-full" variant="outline">
                      <UserPlus className="h-4 w-4 mr-2" />
                      {type === "item" ? "Add Additive Permission" : "Add Permission"}
                    </Button>
                  ) : (
                <div className="border rounded-lg p-4 space-y-4">
                  <h4 className="font-medium text-sm">
                    {type === "item" ? "Add Additive Permission" : "Add New Permission"}
                  </h4>
                  <div className="space-y-3">
                    <div className="space-y-2">
                      <Label htmlFor="email">User Email</Label>
                      <Input
                        id="email"
                        type="email"
                        placeholder="user@example.com"
                        value={newUserEmail}
                        onChange={(e) => setNewUserEmail(e.target.value)}
                        disabled={adding}
                        autoComplete="off"
                      />
                    </div>
                    <div className="space-y-2">
                      <Label htmlFor="role">Role</Label>
                      <Select value={newUserRole} onValueChange={setNewUserRole} disabled={adding}>
                        <SelectTrigger id="role">
                          <SelectValue />
                        </SelectTrigger>
                        <SelectContent>
                          {type === "container" ? (
                            <>
                              <SelectItem value="reader">Reader</SelectItem>
                              <SelectItem value="writer">Writer</SelectItem>
                              <SelectItem value="manager">Manager</SelectItem>
                              <SelectItem value="owner">Owner</SelectItem>
                            </>
                          ) : (
                            <>
                              <SelectItem value="read">Read</SelectItem>
                              <SelectItem value="write">Write</SelectItem>
                              <SelectItem value="owner">Owner</SelectItem>
                            </>
                          )}
                        </SelectContent>
                      </Select>
                    </div>
                  </div>
                  <div className="flex gap-2">
                    <Button onClick={handleAddPermission} disabled={adding} className="flex-1">
                      {adding ? (
                        <>
                          <Loader2 className="mr-2 h-4 w-4 animate-spin" />
                          Adding...
                        </>
                      ) : (
                        "Add Permission"
                      )}
                    </Button>
                    <Button
                      variant="outline"
                      onClick={() => {
                        setShowAddForm(false);
                        setNewUserEmail("");
                        setNewUserRole(type === "item" ? "read" : "reader");
                      }}
                      disabled={adding}
                    >
                      Cancel
                    </Button>
                  </div>
                </div>
                  )}
                </>
              )}

              {/* Message for users without permission management rights */}
              {!canManagePermissions() && (
                <div className="border rounded-lg p-4 text-center">
                  <p className="text-sm text-muted-foreground">
                    You need Owner or Manager role to manage permissions.
                  </p>
                </div>
              )}
            </>
          )}
        </div>

        <DialogFooter>
          <Button variant="outline" onClick={() => onOpenChange(false)}>
            Close
          </Button>
        </DialogFooter>
      </DialogContent>

      {/* Edit Permission Dialog */}
      <Dialog open={!!editingPermission} onOpenChange={(open) => !open && setEditingPermission(null)}>
        <DialogContent>
          <DialogHeader>
            <DialogTitle>Edit Permission</DialogTitle>
            <DialogDescription>
              Change the role for {editingPermission?.grantedToV2?.user?.displayName || "this user"}
            </DialogDescription>
          </DialogHeader>
          <div className="space-y-4 py-4">
            <div className="space-y-2">
              <Label htmlFor="edit-user">User</Label>
              <Input
                id="edit-user"
                value={editingPermission?.grantedToV2?.user?.displayName || ""}
                disabled
              />
            </div>
            <div className="space-y-2">
              <Label htmlFor="edit-email">Email</Label>
              <Input
                id="edit-email"
                value={
                  editingPermission?.grantedToV2?.user?.email ||
                  editingPermission?.grantedToV2?.user?.userPrincipalName ||
                  ""
                }
                disabled
              />
            </div>
            <div className="space-y-2">
              <Label htmlFor="edit-role">New Role</Label>
              <Select value={editRole} onValueChange={setEditRole}>
                <SelectTrigger id="edit-role">
                  <SelectValue />
                </SelectTrigger>
                <SelectContent>
                  {type === "container" ? (
                    <>
                      <SelectItem value="reader">Reader</SelectItem>
                      <SelectItem value="writer">Writer</SelectItem>
                      <SelectItem value="manager">Manager</SelectItem>
                      <SelectItem value="owner">Owner</SelectItem>
                    </>
                  ) : (
                    <>
                      <SelectItem value="read">Read</SelectItem>
                      <SelectItem value="write">Write</SelectItem>
                      <SelectItem value="owner">Owner</SelectItem>
                    </>
                  )}
                </SelectContent>
              </Select>
            </div>
          </div>
          <DialogFooter>
            <Button variant="outline" onClick={() => setEditingPermission(null)}>
              Cancel
            </Button>
            <Button onClick={handleUpdatePermission}>
              Update Permission
            </Button>
          </DialogFooter>
        </DialogContent>
      </Dialog>

      {/* Delete Confirmation Dialog */}
      <Dialog open={deleteDialogOpen} onOpenChange={setDeleteDialogOpen}>
        <DialogContent className="sm:max-w-md">
          <DialogHeader>
            <DialogTitle>Remove Permission</DialogTitle>
            <DialogDescription>
              Remove access for {permissionToDelete?.grantedToV2?.user?.displayName || "this user"}?
            </DialogDescription>
          </DialogHeader>
          <div className="py-4">
            <p className="text-sm text-muted-foreground">
              This user will lose access to this {type === "container" ? "container" : "item"}. This action cannot be undone.
            </p>
          </div>
          <DialogFooter>
            <Button
              variant="outline"
              onClick={() => {
                setDeleteDialogOpen(false);
                setPermissionToDelete(null);
              }}
            >
              Cancel
            </Button>
            <Button variant="destructive" onClick={confirmDeletePermission}>
              Remove
            </Button>
          </DialogFooter>
        </DialogContent>
      </Dialog>
    </Dialog>
  );
};
