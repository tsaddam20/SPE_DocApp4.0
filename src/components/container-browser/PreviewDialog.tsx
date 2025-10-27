import { DriveItem } from "@/services/graphApi";
import { Dialog, DialogContent, DialogTitle } from "@/components/ui/dialog";
import { VisuallyHidden } from "@/components/ui/visually-hidden";
import { Button } from "@/components/ui/button";
import { Download } from "lucide-react";
import { Icon } from "@fluentui/react/lib/Icon";
import { getFileTypeIconProps } from "@fluentui/react-file-type-icons";
import { formatFileSize, validatePreviewUrl } from "@/lib/fileUtils";

interface PreviewDialogProps {
  open: boolean;
  onOpenChange: (open: boolean) => void;
  item: DriveItem;
  previewUrl: string;
  onDownload: (e: React.MouseEvent) => void;
}

export const PreviewDialog = ({
  open,
  onOpenChange,
  item,
  previewUrl,
  onDownload,
}: PreviewDialogProps) => {

  const getFileIcon = () => {
    if (!item) return null;
    const lastDotIndex = item.name.lastIndexOf('.');
    const extension = lastDotIndex > 0 ? item.name.substring(lastDotIndex + 1) : '';
    const iconProps = getFileTypeIconProps({
      extension: extension,
      size: 20,
      imageFileType: 'svg'
    });
    return <Icon {...iconProps} style={{ fontSize: '20px', display: 'inline-block' }} />;
  };

  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent className="max-w-7xl h-[90vh] flex flex-col p-0">
        <VisuallyHidden>
          <DialogTitle>Preview: {item.name}</DialogTitle>
        </VisuallyHidden>
        <div className="flex items-center justify-between p-6 pb-4 border-b">
          <div>
            <div className="flex items-center gap-2 mb-1">
              {getFileIcon()}
              <h2 className="text-lg font-semibold">{item.name}</h2>
            </div>
            <p className="text-sm text-muted-foreground">
              {formatFileSize(item.size)}
            </p>
          </div>
          <div className="flex items-center gap-2">
            {!item.folder && (
              <Button
                variant="outline"
                size="sm"
                onClick={onDownload}
              >
                <Download className="h-4 w-4 mr-2" />
                Download
              </Button>
            )}
            <Button
              variant="ghost"
              size="sm"
              onClick={() => onOpenChange(false)}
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
  );
};
