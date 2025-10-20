import { useState, useEffect } from "react";
import { useDebounce } from "./useDebounce";
import { DriveItem } from "@/services/graphApi";

interface UseFileSearchProps {
  onSearch: (query: string) => Promise<void>;
  onClear: () => void;
}

export const useFileSearch = ({ onSearch, onClear }: UseFileSearchProps) => {
  const [searchQuery, setSearchQuery] = useState("");
  const [searching, setSearching] = useState(false);
  const debouncedSearchQuery = useDebounce(searchQuery, 500);

  useEffect(() => {
    const performSearch = async () => {
      if (debouncedSearchQuery.trim()) {
        setSearching(true);
        await onSearch(debouncedSearchQuery);
        setSearching(false);
      } else if (searchQuery === "") {
        onClear();
      }
    };

    performSearch();
  }, [debouncedSearchQuery, searchQuery, onSearch, onClear]);

  const clearSearch = () => {
    setSearchQuery("");
    onClear();
  };

  return {
    searchQuery,
    setSearchQuery,
    searching,
    clearSearch,
  };
};

export const filterItemsByQuery = (
  items: DriveItem[],
  query: string
): DriveItem[] => {
  const searchLower = query.toLowerCase();
  return items.filter((item) =>
    item.name.toLowerCase().includes(searchLower)
  );
};
