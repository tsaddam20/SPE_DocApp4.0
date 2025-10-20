import { Configuration, PopupRequest } from "@azure/msal-browser";
import { SPE_CONFIG } from "./spe";

export const msalConfig: Configuration = {
  auth: {
    clientId: SPE_CONFIG.CLIENT_ID,
    authority: `https://login.microsoftonline.com/${SPE_CONFIG.TENANT_ID}`,
    redirectUri: window.location.origin,
  },
  cache: {
    cacheLocation: "localStorage",
    storeAuthStateInCookie: false,
  },
};

/**
 * Login request with explicit SharePoint Embedded scope
 * Using FileStorageContainer.Selected instead of .default for better compliance
 * Reference: https://learn.microsoft.com/en-us/sharepoint/dev/embedded/development/auth
 */
export const loginRequest: PopupRequest = {
  scopes: [
    "FileStorageContainer.Selected", // SharePoint Embedded permission
    "offline_access",                 // For refresh tokens
    "openid",                         // For user info
    "profile",                        // For user profile
  ],
};

export const graphScopes = {
  fileStorage: ["FileStorageContainer.Selected"],
};
