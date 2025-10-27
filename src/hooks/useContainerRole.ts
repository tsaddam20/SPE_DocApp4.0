import { useState, useEffect, useCallback } from 'react';
import { useGraphApi } from '@/hooks/useGraphApi';

export type ContainerRole = 'reader' | 'writer' | 'manager' | 'owner' | 'principalowner' | null;

export interface RoleCapabilities {
  role: ContainerRole;
  loading: boolean;
  canEdit: boolean;
  canManagePermissions: boolean;
  canDeleteContainer: boolean;
  refetch: () => Promise<void>;
}

/**
 * Hook to get user's role in a container
 * Fetches role once and caches it
 */
export const useContainerRole = (containerId: string | undefined): RoleCapabilities => {
  const { getGraphApi, accounts } = useGraphApi();
  const [role, setRole] = useState<ContainerRole>(null);
  const [loading, setLoading] = useState(true);

  const loadRole = useCallback(async () => {
    if (!containerId || !accounts[0]) {
      setRole(null);
      setLoading(false);
      return;
    }

    try {
      setLoading(true);

      const graphApi = await getGraphApi();
      const permissions = await graphApi.listContainerPermissions(containerId);

      const currentUserEmail = accounts[0]?.username?.toLowerCase();
      const userPermission = permissions.find(
        (p) =>
          p.grantedToV2?.user?.email?.toLowerCase() === currentUserEmail ||
          p.grantedToV2?.user?.userPrincipalName?.toLowerCase() === currentUserEmail
      );

      if (userPermission && userPermission.roles.length > 0) {
        setRole(userPermission.roles[0].toLowerCase() as ContainerRole);
      } else {
        setRole(null);
      }
    } catch (error) {
      console.error('Failed to load user role', error);
      setRole(null);
    } finally {
      setLoading(false);
    }
  }, [containerId, accounts, getGraphApi]);

  useEffect(() => {
    loadRole();
  }, [loadRole]);

  // Compute capabilities
  const canEdit = role === 'writer' || role === 'manager' || role === 'owner' || role === 'principalowner';
  const canManagePermissions = role === 'manager' || role === 'owner' || role === 'principalowner';
  const canDeleteContainer = role === 'owner' || role === 'principalowner';

  return {
    role,
    loading,
    canEdit,
    canManagePermissions,
    canDeleteContainer,
    refetch: loadRole,
  };
};
