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

export const loginRequest: PopupRequest = {
  scopes: ["https://graph.microsoft.com/.default"],
};

export const graphScopes = {
  fileStorage: ["FileStorageContainer.Selected", "Files.ReadWrite.All"],
};
