import { useState, useEffect } from "react";
import { DriveItem } from "@/services/graphApi";
import { Dialog, DialogContent, DialogDescription, DialogFooter, DialogHeader, DialogTitle } from "@/components/ui/dialog";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";

interface RenameDialogProps {
  open: boolean;
  onOpenChange: (open: boolean) => void;
  item: DriveItem;
  onRename: (name: string) => void;
}

export const RenameDialog = ({
  open,
  onOpenChange,
  item,
  onRename,
}: RenameDialogProps) => {
  const [newName, setNewName] = useState(item.name);

  useEffect(() => {
    setNewName(item.name);
  }, [item]);

  const handleRename = () => {
    onRename(newName);
  };

  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent>
        <DialogHeader>
          <DialogTitle>Rename {item.folder ? "Folder" : "File"}</DialogTitle>
          <DialogDescription>
            Enter a new name for this {item.folder ? "folder" : "file"}
          </DialogDescription>
        </DialogHeader>
        <div className="py-4">
          <div className="space-y-2">
            <Label htmlFor="newName">New Name</Label>
            <Input
              id="newName"
              value={newName}
              onChange={(e) => setNewName(e.target.value)}
              placeholder="Enter new name"
              autoComplete="off"
              spellCheck="false"
            />
          </div>
        </div>
        <DialogFooter>
          <Button variant="outline" onClick={() => onOpenChange(false)}>
            Cancel
          </Button>
          <Button onClick={handleRename}>
            Rename
          </Button>
        </DialogFooter>
      </DialogContent>
    </Dialog>
  );
};
