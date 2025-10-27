import { Container } from "@/services/graphApi";
import { Button } from "@/components/ui/button";
import {
  DropdownMenu,
  DropdownMenuContent,
  DropdownMenuItem,
  DropdownMenuTrigger,
} from "@/components/ui/dropdown-menu";
import { MoreVertical, Edit3, Shield, Trash2 } from "lucide-react";

interface ContainerActionsMenuProps {
  container: Container;
  userRole: string | null;
  canManageContainer: boolean;
  canDeleteContainer: boolean;
  onRename: (e: React.MouseEvent) => void;
  onManagePermissions: (e: React.MouseEvent) => void;
  onDelete: (e: React.MouseEvent) => void;
}

/**
 * Container actions menu with role-based visibility
 * Only Manager and Owner can rename containers
 */
export const ContainerActionsMenu = ({
  canManageContainer,
  canDeleteContainer,
  onRename,
  onManagePermissions,
  onDelete,
}: ContainerActionsMenuProps) => {

  return (
    <DropdownMenu>
      <DropdownMenuTrigger asChild>
        <Button variant="ghost" size="sm" className="h-8 w-8 p-0" aria-label="Container options">
          <MoreVertical className="h-4 w-4" />
        </Button>
      </DropdownMenuTrigger>
      <DropdownMenuContent align="end">
        {/* Rename - Manager and Owner only */}
        {canManageContainer && (
          <DropdownMenuItem onClick={onRename}>
            <Edit3 className="h-4 w-4 mr-2" />
            Rename
          </DropdownMenuItem>
        )}

        {/* Permission Viewing/Management - All roles can view, only Manager/Owner can edit */}
        <DropdownMenuItem onClick={onManagePermissions}>
          <Shield className="h-4 w-4 mr-2" />
          {canManageContainer ? "Permissions" : "View Members"}
        </DropdownMenuItem>

        {/* Delete - Owner only */}
        {canDeleteContainer && (
          <DropdownMenuItem
            onClick={onDelete}
            className="text-destructive focus:text-destructive"
          >
            <Trash2 className="h-4 w-4 mr-2" />
            Delete
          </DropdownMenuItem>
        )}

        {/* Show message if no actions available */}
        {!canManageContainer && (
          <div className="px-2 py-1.5 text-sm text-muted-foreground">
            View-only access
          </div>
        )}
      </DropdownMenuContent>
    </DropdownMenu>
  );
};
