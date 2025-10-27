import { Container } from "@/services/graphApi";
import { formatDateTime } from "@/lib/utils";
import { Checkbox } from "@/components/ui/checkbox";
import { ContainerActionsMenu } from "./ContainerActionsMenu";
import { useContainerRole } from "@/hooks/useContainerRole";

interface ContainerRowProps {
  container: Container;
  isSelected: boolean;
  onToggleSelect: (checked: boolean) => void;
  onOpenContainer: () => void;
  onRename: (e: React.MouseEvent) => void;
  onManagePermissions: (e: React.MouseEvent) => void;
  onDelete: (e: React.MouseEvent) => void;
}

export const ContainerRow = ({
  container,
  isSelected,
  onToggleSelect,
  onOpenContainer,
  onRename,
  onManagePermissions,
  onDelete,
}: ContainerRowProps) => {
  // Fetch role for this specific container
  const { role, canManagePermissions: canManageContainer, canDeleteContainer } = useContainerRole(container.id);

  return (
    <tr
      key={container.id}
      className="border-b last:border-0 hover:bg-muted/30 transition-colors group cursor-pointer"
      onClick={onOpenContainer}
    >
      <td className="py-3 px-4" onClick={(e) => e.stopPropagation()}>
        <Checkbox
          checked={isSelected}
          onCheckedChange={onToggleSelect}
        />
      </td>
      <td className="py-3 px-4">
        <p className="font-medium hover:underline">{container.displayName}</p>
      </td>
      <td className="py-3 px-4 text-sm text-muted-foreground">
        {container.description || "—"}
      </td>
      <td className="py-3 px-4 text-sm text-muted-foreground">
        {formatDateTime(container.createdDateTime)}
      </td>
      <td className="py-3 px-4" onClick={(e) => e.stopPropagation()}>
        <div className="flex items-center gap-2 justify-end">
          <ContainerActionsMenu
            container={container}
            userRole={role}
            canManageContainer={canManageContainer}
            canDeleteContainer={canDeleteContainer}
            onRename={onRename}
            onManagePermissions={onManagePermissions}
            onDelete={onDelete}
          />
        </div>
      </td>
    </tr>
  );
};
