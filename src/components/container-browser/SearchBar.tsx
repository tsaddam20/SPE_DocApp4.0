import { Input } from "@/components/ui/input";
import { Button } from "@/components/ui/button";
import { Loader2 } from "lucide-react";

interface SearchBarProps {
  searchQuery: string;
  onSearchChange: (value: string) => void;
  onClearSearch: () => void;
  searching?: boolean;
}

export const SearchBar = ({
  searchQuery,
  onSearchChange,
  onClearSearch,
  searching = false,
}: SearchBarProps) => {
  return (
    <div className="flex flex-1 gap-2 max-w-md">
      <Input
        placeholder="Search files and folders..."
        value={searchQuery}
        onChange={(e) => onSearchChange(e.target.value)}
        className="flex-1"
        autoComplete="off"
      />
      {searching && <Loader2 className="h-4 w-4 animate-spin" />}
      {searchQuery && (
        <Button variant="outline" onClick={onClearSearch}>
          Clear
        </Button>
      )}
    </div>
  );
};
