import { ChevronRight } from "lucide-react";

interface PathSegment {
  id: string;
  name: string;
}

interface BreadcrumbProps {
  path: PathSegment[];
  onNavigateHome: () => void;
  onNavigateToPath: (index: number) => void;
}

export const Breadcrumb = ({
  path,
  onNavigateHome,
  onNavigateToPath,
}: BreadcrumbProps) => {
  return (
    <div className="mb-6 flex items-center gap-2 text-sm text-muted-foreground">
      <span
        className="cursor-pointer hover:text-foreground transition-colors"
        onClick={onNavigateHome}
      >
        Home
      </span>
      {path.map((segment, index) => (
        <div key={segment.id} className="flex items-center gap-2">
          <ChevronRight className="h-4 w-4" />
          <span
            className={`${
              index === path.length - 1
                ? "text-foreground font-medium"
                : "cursor-pointer hover:text-foreground transition-colors"
            }`}
            onClick={() => index < path.length - 1 && onNavigateToPath(index)}
          >
            {segment.name}
          </span>
        </div>
      ))}
    </div>
  );
};
