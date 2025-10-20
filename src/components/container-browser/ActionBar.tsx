import { Button } from "@/components/ui/button";
import {
  DropdownMenu,
  DropdownMenuContent,
  DropdownMenuItem,
  DropdownMenuTrigger,
  DropdownMenuSeparator,
} from "@/components/ui/dropdown-menu";
import { FolderPlus, Upload, Trash2 } from "lucide-react";
import { Icon } from "@fluentui/react/lib/Icon";
import { getFileTypeIconProps } from "@fluentui/react-file-type-icons";
import { Folder24Filled } from "@fluentui/react-icons";

interface ActionBarProps {
  onCreateFolder: () => void;
  onUploadFiles: () => void;
  onCreateNewFile: (fileType: string) => void;
  onOpenRecycleBin: () => void;
}

export const ActionBar = ({
  onCreateFolder,
  onUploadFiles,
  onCreateNewFile,
  onOpenRecycleBin,
}: ActionBarProps) => {
  return (
    <div className="flex gap-3">
      <DropdownMenu>
        <DropdownMenuTrigger asChild>
          <Button>
            <FolderPlus className="h-4 w-4 mr-2" />
            New
          </Button>
        </DropdownMenuTrigger>
        <DropdownMenuContent align="start" className="w-56">
          <DropdownMenuItem onClick={onCreateFolder}>
            <Folder24Filled
              primaryFill="#FFCE3D"
              style={{ fontSize: "16px", marginRight: "8px" }}
            />
            Folder
          </DropdownMenuItem>
          <DropdownMenuSeparator />
          <DropdownMenuItem onClick={() => onCreateNewFile("docx")}>
            <Icon
              {...getFileTypeIconProps({ extension: "docx", size: 16 })}
              style={{ fontSize: "16px", marginRight: "8px" }}
            />
            Word Document
          </DropdownMenuItem>
          <DropdownMenuItem onClick={() => onCreateNewFile("xlsx")}>
            <Icon
              {...getFileTypeIconProps({ extension: "xlsx", size: 16 })}
              style={{ fontSize: "16px", marginRight: "8px" }}
            />
            Excel Workbook
          </DropdownMenuItem>
          <DropdownMenuItem onClick={() => onCreateNewFile("pptx")}>
            <Icon
              {...getFileTypeIconProps({ extension: "pptx", size: 16 })}
              style={{ fontSize: "16px", marginRight: "8px" }}
            />
            PowerPoint Presentation
          </DropdownMenuItem>
        </DropdownMenuContent>
      </DropdownMenu>
      <Button variant="outline" onClick={onUploadFiles}>
        <Upload className="h-4 w-4 mr-2" />
        Upload Files
      </Button>
      <Button variant="outline" onClick={onOpenRecycleBin}>
        <Trash2 className="h-4 w-4 mr-2" />
        Recycle Bin
      </Button>
    </div>
  );
};
