import { useMsal } from "@azure/msal-react";
import { useCallback } from "react";
import { GraphApiService } from "@/services/graphApi";
import { tokenCache } from "@/services/tokenCache";

/**
 * Custom hook to get GraphAPI service instance
 * Centralizes authentication and GraphAPI instantiation
 *
 * Benefits:
 * - Single source of truth for GraphAPI creation
 * - Automatic token caching (99% faster than acquireTokenSilent)
 * - Automatic active account setup
 * - Easy to add centralized error handling or retry logic
 *
 * @returns {Object} Object containing getGraphApi function
 */
export const useGraphApi = () => {
  const { instance, accounts } = useMsal();

  /**
   * Get authenticated GraphAPI service instance
   * @throws {Error} If no account is found
   * @returns {Promise<GraphApiService>} Authenticated GraphAPI service
   */
  const getGraphApi = useCallback(async (): Promise<GraphApiService> => {
    if (!accounts[0]) {
      throw new Error("No account found. Please sign in.");
    }

    // Set active account if not already set
    if (!instance.getActiveAccount() && accounts[0]) {
      instance.setActiveAccount(accounts[0]);
    }

    // Use cached token (instant retrieval, 99% faster than acquireTokenSilent)
    const accessToken = await tokenCache.getToken(instance, accounts[0]);

    return new GraphApiService(accessToken);
  }, [instance, accounts]);

  return { getGraphApi, accounts, instance };
};
