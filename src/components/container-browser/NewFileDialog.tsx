import { useState } from "react";
import { Dialog, DialogContent, DialogDescription, DialogFooter, DialogHeader, DialogTitle } from "@/components/ui/dialog";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import { Loader2 } from "lucide-react";
import { officeFileTypes } from "@/lib/fileUtils";

interface NewFileDialogProps {
  open: boolean;
  onOpenChange: (open: boolean) => void;
  fileType: string;
  onCreateFile: (name: string) => Promise<void>;
}

export const NewFileDialog = ({
  open,
  onOpenChange,
  fileType,
  onCreateFile,
}: NewFileDialogProps) => {
  const [fileName, setFileName] = useState("");
  const [creating, setCreating] = useState(false);

  const handleCreate = async () => {
    setCreating(true);
    try {
      await onCreateFile(fileName);
      setFileName("");
    } finally {
      setCreating(false);
    }
  };

  const handleClose = (open: boolean) => {
    if (!open) {
      setFileName("");
    }
    onOpenChange(open);
  };

  return (
    <Dialog open={open} onOpenChange={handleClose}>
      <DialogContent className="sm:max-w-md">
        <DialogHeader>
          <DialogTitle>
            Create New {officeFileTypes[fileType]?.displayName}
          </DialogTitle>
          <DialogDescription>
            Enter a name for the new {officeFileTypes[fileType]?.displayName.toLowerCase()}
          </DialogDescription>
        </DialogHeader>
        <div className="py-4">
          <div className="space-y-2">
            <Label htmlFor="newFileName">File Name</Label>
            <div className="flex items-center gap-2">
              <Input
                id="newFileName"
                placeholder="Enter file name"
                value={fileName}
                onChange={(e) => setFileName(e.target.value)}
                onKeyDown={(e) => {
                  if (e.key === "Enter" && !creating) {
                    handleCreate();
                  }
                }}
                disabled={creating}
                autoFocus
                autoComplete="off"
                spellCheck="false"
              />
              <span className="text-sm text-muted-foreground whitespace-nowrap">
                {officeFileTypes[fileType]?.extension}
              </span>
            </div>
          </div>
        </div>
        <DialogFooter>
          <Button
            variant="outline"
            onClick={() => handleClose(false)}
            disabled={creating}
          >
            Cancel
          </Button>
          <Button
            onClick={handleCreate}
            disabled={creating || !fileName.trim()}
          >
            {creating && <Loader2 className="mr-2 h-4 w-4 animate-spin" />}
            Create
          </Button>
        </DialogFooter>
      </DialogContent>
    </Dialog>
  );
};
