import { useState, useEffect } from "react";

interface PathSegment {
  id: string;
  name: string;
}

export const useContainerNavigation = (containerName: string) => {
  const [path, setPath] = useState<PathSegment[]>([
    { id: "root", name: containerName },
  ]);
  const [currentFolderId, setCurrentFolderId] = useState<string>("root");

  // Handle browser back/forward buttons
  useEffect(() => {
    const handlePopState = (event: PopStateEvent) => {
      if (event.state?.path && event.state?.folderId) {
        setPath(event.state.path);
        setCurrentFolderId(event.state.folderId);
      }
    };

    window.addEventListener("popstate", handlePopState);
    return () => window.removeEventListener("popstate", handlePopState);
  }, []);

  const navigateToFolder = (folderId: string, folderName: string) => {
    const newPath = [...path, { id: folderId, name: folderName }];
    setPath(newPath);
    setCurrentFolderId(folderId);
    // Update browser history for back button support
    window.history.pushState({ path: newPath, folderId }, "");
    return folderId;
  };

  const navigateToPath = (index: number) => {
    const newPath = path.slice(0, index + 1);
    setPath(newPath);
    const targetId = newPath[newPath.length - 1].id;
    setCurrentFolderId(targetId);
    // Update browser history
    window.history.pushState({ path: newPath, folderId: targetId }, "");
    return targetId;
  };

  return {
    path,
    currentFolderId,
    navigateToFolder,
    navigateToPath,
  };
};
