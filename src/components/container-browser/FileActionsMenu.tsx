import { DriveItem } from "@/services/graphApi";
import { Button } from "@/components/ui/button";
import {
  DropdownMenu,
  DropdownMenuContent,
  DropdownMenuItem,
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
  onPreview,
  onDownload,
  onRename,
  onDelete,
  onManagePermissions,
  onShowDetails,
  onCopyMove,
}: FileActionsMenuProps) => {
  return (
    <DropdownMenu>
      <DropdownMenuTrigger asChild>
        <Button variant="ghost" size="sm" className="h-8 w-8 p-0">
          <MoreVertical className="h-4 w-4" />
        </Button>
      </DropdownMenuTrigger>
      <DropdownMenuContent align="end">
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
        <DropdownMenuItem onClick={(e) => onRename(item, e)}>
          <Edit3 className="h-4 w-4 mr-2" />
          Rename
        </DropdownMenuItem>
        {!item.folder && (
          <DropdownMenuItem onClick={(e) => onDownload(item, e)}>
            <Download className="h-4 w-4 mr-2" />
            Download
          </DropdownMenuItem>
        )}
        <DropdownMenuItem onClick={(e) => onCopyMove(item, "copy", e)}>
          <Copy className="h-4 w-4 mr-2" />
          Copy
        </DropdownMenuItem>
        <DropdownMenuItem onClick={(e) => onCopyMove(item, "move", e)}>
          <FolderInput className="h-4 w-4 mr-2" />
          Move
        </DropdownMenuItem>
        <DropdownMenuItem onClick={(e) => onManagePermissions(item, e)}>
          <Shield className="h-4 w-4 mr-2" />
          Permissions
        </DropdownMenuItem>
        <DropdownMenuItem
          onClick={(e) => onDelete(item, e)}
          className="text-destructive focus:text-destructive"
        >
          <Trash2 className="h-4 w-4 mr-2" />
          Delete
        </DropdownMenuItem>
      </DropdownMenuContent>
    </DropdownMenu>
  );
};
