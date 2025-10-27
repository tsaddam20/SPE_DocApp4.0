import { DriveItem } from "@/services/graphApi";
import { formatDateTime } from "@/lib/utils";
import { formatFileSize } from "@/lib/fileUtils";
import { Icon } from "@fluentui/react/lib/Icon";
import { getFileTypeIconProps } from "@fluentui/react-file-type-icons";
import { Folder24Filled } from "@fluentui/react-icons";
import { FileActionsMenu } from "./FileActionsMenu";
import { Checkbox } from "@/components/ui/checkbox";

interface FileListProps {
  items: DriveItem[];
  userRole: string | null;
  canEdit: boolean;
  canManagePermissions: boolean;
  selectedItems: string[];
  onSelectionChange: (itemIds: string[]) => void;
  onOpenFolder: (item: DriveItem) => void;
  onOpenFile: (item: DriveItem) => void;
  onPreview: (item: DriveItem, e: React.MouseEvent) => void;
  onDownload: (item: DriveItem, e: React.MouseEvent) => void;
  onRename: (item: DriveItem, e: React.MouseEvent) => void;
  onDelete: (item: DriveItem, e: React.MouseEvent) => void;
  onManagePermissions: (item: DriveItem, e: React.MouseEvent) => void;
  onShowDetails: (item: DriveItem, e: React.MouseEvent) => void;
  onCopyMove: (item: DriveItem, mode: "copy" | "move", e: React.MouseEvent) => void;
}

export const FileList = ({
  items,
  userRole,
  canEdit,
  canManagePermissions,
  selectedItems,
  onSelectionChange,
  onOpenFolder,
  onOpenFile,
  onPreview,
  onDownload,
  onRename,
  onDelete,
  onManagePermissions,
  onShowDetails,
  onCopyMove,
}: FileListProps) => {
  const getFileIcon = (item: DriveItem) => {
    if (item.folder) {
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

  const handleItemClick = (item: DriveItem) => {
    if (item.folder) {
      onOpenFolder(item);
    } else {
      onOpenFile(item);
    }
  };

  const handleSelectAll = (checked: boolean) => {
    if (checked) {
      onSelectionChange(items.map(item => item.id));
    } else {
      onSelectionChange([]);
    }
  };

  const handleSelectItem = (itemId: string, checked: boolean) => {
    if (checked) {
      onSelectionChange([...selectedItems, itemId]);
    } else {
      onSelectionChange(selectedItems.filter(id => id !== itemId));
    }
  };

  const allSelected = items.length > 0 && selectedItems.length === items.length;
  const someSelected = selectedItems.length > 0 && selectedItems.length < items.length;

  return (
    <div className="bg-card rounded-lg border overflow-hidden">
      <div className="overflow-x-auto">
        <table className="w-full">
          <thead className="bg-muted/50 border-b">
            <tr>
              <th className="text-left py-3 px-4 font-medium text-sm w-12">
                {canEdit && (
                  <Checkbox
                    checked={allSelected}
                    onCheckedChange={handleSelectAll}
                    aria-label="Select all items"
                    className={someSelected ? "data-[state=checked]:bg-primary" : ""}
                  />
                )}
              </th>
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
                  {canEdit && (
                    <Checkbox
                      checked={selectedItems.includes(item.id)}
                      onCheckedChange={(checked) => handleSelectItem(item.id, checked as boolean)}
                      aria-label={`Select ${item.name}`}
                      onClick={(e) => e.stopPropagation()}
                    />
                  )}
                </td>
                <td className="py-3 px-4">
                  <div
                    className="flex items-center gap-3 cursor-pointer"
                    onClick={() => handleItemClick(item)}
                  >
                    {getFileIcon(item)}
                    <span className="font-medium truncate hover:underline">{item.name}</span>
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
                  <div className="flex items-center gap-2 justify-end">
                    <FileActionsMenu
                      item={item}
                      userRole={userRole}
                      canEdit={canEdit}
                      canManagePermissions={canManagePermissions}
                      onPreview={onPreview}
                      onDownload={onDownload}
                      onRename={onRename}
                      onDelete={onDelete}
                      onManagePermissions={onManagePermissions}
                      onShowDetails={onShowDetails}
                      onCopyMove={onCopyMove}
                    />
                  </div>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
};
