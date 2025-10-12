import { useState } from "react";
import { DriveItem } from "@/services/graphApi";
import { Dialog, DialogContent, DialogDescription, DialogFooter, DialogHeader, DialogTitle } from "@/components/ui/dialog";
import { Button } from "@/components/ui/button";
import { Label } from "@/components/ui/label";

interface CopyMoveDialogProps {
  open: boolean;
  onOpenChange: (open: boolean) => void;
  item: DriveItem;
  mode: "copy" | "move";
  items: DriveItem[];
  currentFolderId: string;
  onCopyMove: (targetFolderId: string) => void;
}

export const CopyMoveDialog = ({
  open,
  onOpenChange,
  item,
  mode,
  items,
  currentFolderId,
  onCopyMove,
}: CopyMoveDialogProps) => {
  const [targetFolderId, setTargetFolderId] = useState(
    mode === "copy" ? "root" : currentFolderId
  );

  const handleConfirm = () => {
    onCopyMove(targetFolderId);
  };

  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent>
        <DialogHeader>
          <DialogTitle>{mode === "copy" ? "Copy" : "Move"} Item</DialogTitle>
          <DialogDescription>
            {mode === "copy"
              ? `Create a duplicate of "${item.name}" in the selected destination`
              : `Relocate "${item.name}" to a different folder`}
          </DialogDescription>
        </DialogHeader>
        <div className="py-4">
          <div className="space-y-2">
            <Label htmlFor="targetFolder">Destination Folder</Label>
            <select
              id="targetFolder"
              value={targetFolderId}
              onChange={(e) => setTargetFolderId(e.target.value)}
              className="w-full p-2 border rounded-md"
            >
              <option value="root">Root Folder</option>
              {items
                .filter((i) => i.folder && i.id !== item.id)
                .map((folder) => (
                  <option key={folder.id} value={folder.id}>
                    {folder.name}
                  </option>
                ))}
            </select>
            <p className="text-xs text-muted-foreground mt-2">
              {mode === "copy"
                ? "Copy creates a duplicate - the original remains in its current location"
                : "Move relocates the item - it will be removed from its current location"}
            </p>
          </div>
        </div>
        <DialogFooter>
          <Button variant="outline" onClick={() => onOpenChange(false)}>
            Cancel
          </Button>
          <Button onClick={handleConfirm}>
            {mode === "copy" ? "Copy" : "Move"}
          </Button>
        </DialogFooter>
      </DialogContent>
    </Dialog>
  );
};
