import { DriveItem } from "@/services/graphApi";
import { Dialog, DialogContent, DialogDescription, DialogFooter, DialogHeader, DialogTitle } from "@/components/ui/dialog";
import { Button } from "@/components/ui/button";
import { formatFileSize } from "@/lib/fileUtils";

interface FileDetailsDialogProps {
  open: boolean;
  onOpenChange: (open: boolean) => void;
  item: DriveItem;
}

export const FileDetailsDialog = ({
  open,
  onOpenChange,
  item,
}: FileDetailsDialogProps) => {

  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent className="sm:max-w-md">
        <DialogHeader>
          <DialogTitle>Details</DialogTitle>
          <DialogDescription>{item?.name}</DialogDescription>
        </DialogHeader>
        <div className="py-4 space-y-4">
          <div className="flex justify-between text-sm">
            <span className="text-muted-foreground">Type</span>
            <span className="font-medium">{item?.folder ? "Folder" : "File"}</span>
          </div>
          {!item?.folder && (
            <div className="flex justify-between text-sm">
              <span className="text-muted-foreground">Size</span>
              <span className="font-medium">{formatFileSize(item?.size)}</span>
            </div>
          )}
          <div className="flex justify-between text-sm">
            <span className="text-muted-foreground">Created</span>
            <span className="font-medium">
              {item?.createdDateTime
                ? new Date(item.createdDateTime).toLocaleDateString('en-US', {
                    month: 'short',
                    day: 'numeric',
                    year: 'numeric',
                    hour: 'numeric',
                    minute: '2-digit',
                    hour12: true
                  })
                : "—"}
            </span>
          </div>
          {item?.createdBy?.user?.displayName && (
            <div className="flex justify-between text-sm">
              <span className="text-muted-foreground">Created By</span>
              <span className="font-medium">{item.createdBy.user.displayName}</span>
            </div>
          )}
          <div className="flex justify-between text-sm">
            <span className="text-muted-foreground">Modified</span>
            <span className="font-medium">
              {item?.lastModifiedDateTime
                ? new Date(item.lastModifiedDateTime).toLocaleDateString('en-US', {
                    month: 'short',
                    day: 'numeric',
                    year: 'numeric',
                    hour: 'numeric',
                    minute: '2-digit',
                    hour12: true
                  })
                : "—"}
            </span>
          </div>
          {item?.lastModifiedBy?.user?.displayName && (
            <div className="flex justify-between text-sm">
              <span className="text-muted-foreground">Modified By</span>
              <span className="font-medium">{item.lastModifiedBy.user.displayName}</span>
            </div>
          )}
        </div>
        <DialogFooter>
          <Button onClick={() => onOpenChange(false)}>Close</Button>
        </DialogFooter>
      </DialogContent>
    </Dialog>
  );
};
