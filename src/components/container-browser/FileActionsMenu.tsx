import { DriveItem } from "@/services/graphApi";
import { Button } from "@/components/ui/button";
import {
  DropdownMenu,
  DropdownMenuContent,
  DropdownMenuItem,
  DropdownMenuSeparator,
  DropdownMenuTrigger,
} from "@/components/ui/dropdown-menu";
import {
  MoreVertical,
  Eye,
  Download,
  Edit3,
  Copy,
  FolderInput,
  Shield,
  Trash2,
  Info,
} from "lucide-react";

interface FileActionsMenuProps {
  item: DriveItem;
  userRole: string | null;
  canEdit: boolean;
  canManagePermissions: boolean;
  onPreview: (item: DriveItem, e: React.MouseEvent) => void;
  onDownload: (item: DriveItem, e: React.MouseEvent) => void;
  onRename: (item: DriveItem, e: React.MouseEvent) => void;
  onDelete: (item: DriveItem, e: React.MouseEvent) => void;
  onManagePermissions: (item: DriveItem, e: React.MouseEvent) => void;
  onShowDetails: (item: DriveItem, e: React.MouseEvent) => void;
  onCopyMove: (item: DriveItem, mode: "copy" | "move", e: React.MouseEvent) => void;
}

export const FileActionsMenu = ({
  item,
  userRole,
  canEdit,
  canManagePermissions,
  onPreview,
  onDownload,
  onRename,
  onDelete,
  onManagePermissions,
  onShowDetails,
  onCopyMove,
}: FileActionsMenuProps) => {
  // Permission logic
  const isReader = userRole === "reader";

  return (
    <DropdownMenu>
      <DropdownMenuTrigger asChild>
        <Button variant="ghost" size="sm" className="h-8 w-8 p-0">
          <MoreVertical className="h-4 w-4" />
        </Button>
      </DropdownMenuTrigger>
      <DropdownMenuContent align="end">
        {/* View Actions - Available to all roles */}
        {!item.folder && (
          <DropdownMenuItem onClick={(e) => onPreview(item, e)}>
            <Eye className="h-4 w-4 mr-2" />
            Preview
          </DropdownMenuItem>
        )}
        <DropdownMenuItem onClick={(e) => onShowDetails(item, e)}>
          <Info className="h-4 w-4 mr-2" />
          Details
        </DropdownMenuItem>
        {!item.folder && (
          <DropdownMenuItem onClick={(e) => onDownload(item, e)}>
            <Download className="h-4 w-4 mr-2" />
            Download
          </DropdownMenuItem>
        )}

        {/* Edit Actions - Only for Writer, Manager, Owner */}
        {canEdit && (
          <>
            <DropdownMenuSeparator />
            <DropdownMenuItem onClick={(e) => onRename(item, e)}>
              <Edit3 className="h-4 w-4 mr-2" />
              Rename
            </DropdownMenuItem>
            <DropdownMenuItem onClick={(e) => onCopyMove(item, "copy", e)}>
              <Copy className="h-4 w-4 mr-2" />
              Copy
            </DropdownMenuItem>
            <DropdownMenuItem onClick={(e) => onCopyMove(item, "move", e)}>
              <FolderInput className="h-4 w-4 mr-2" />
              Move
            </DropdownMenuItem>
          </>
        )}

        {/* Permission Viewing/Management - All roles can view, only Manager/Owner can edit */}
        <DropdownMenuSeparator />
        <DropdownMenuItem onClick={(e) => onManagePermissions(item, e)}>
          <Shield className="h-4 w-4 mr-2" />
          {canManagePermissions ? "Permissions" : "View Members"}
        </DropdownMenuItem>

        {/* Delete Action - Only for Writer, Manager, Owner */}
        {canEdit && (
          <>
            <DropdownMenuSeparator />
            <DropdownMenuItem
              onClick={(e) => onDelete(item, e)}
              className="text-destructive focus:text-destructive"
            >
              <Trash2 className="h-4 w-4 mr-2" />
              Delete
            </DropdownMenuItem>
          </>
        )}

        {/* Show message if Reader (no edit actions) */}
        {isReader && (
          <>
            <DropdownMenuSeparator />
            <div className="px-2 py-1.5 text-xs text-muted-foreground">
              Read-only access
            </div>
          </>
        )}
      </DropdownMenuContent>
    </DropdownMenu>
  );
};
