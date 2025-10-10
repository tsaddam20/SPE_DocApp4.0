import { useMsal } from "@azure/msal-react";
import { GraphApiService } from "@/services/graphApi";
import { graphScopes } from "@/config/msal";
import { useCallback } from "react";

/**
 * Custom hook to get GraphApiService instance with authentication
 * Handles token acquisition and service instantiation
 *
 * @returns Object with getGraphApi function, accounts, and instance
 *
 * @example
 * const { getGraphApi } = useGraphApiService();
 *
 * const loadContainers = async () => {
 *   const graphApi = await getGraphApi();
 *   const containers = await graphApi.listContainers();
 * };
 */
export const useGraphApiService = () => {
  const { instance, accounts } = useMsal();

  const getGraphApi = useCallback(async (): Promise<GraphApiService> => {
    if (!accounts[0]) {
      throw new Error("No authenticated account found");
    }

    // Set active account if not already set
    if (!instance.getActiveAccount() && accounts[0]) {
      instance.setActiveAccount(accounts[0]);
    }

    const response = await instance.acquireTokenSilent({
      scopes: graphScopes.fileStorage,
      account: accounts[0],
    });

    return new GraphApiService(response.accessToken);
  }, [instance, accounts]);

  return { getGraphApi, accounts, instance };
};
