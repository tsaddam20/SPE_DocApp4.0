import { logger } from "@/lib/logger";

// SharePoint Embedded Configuration
export const SPE_CONFIG = {
  CLIENT_ID: import.meta.env.VITE_CLIENT_ID || "",
  TENANT_ID: import.meta.env.VITE_TENANT_ID || "",
  CONTAINER_TYPE_ID: import.meta.env.VITE_CONTAINER_TYPE_ID || "",
} as const;

// Use v1.0 for production stability. For beta features, override via environment variable.
export const GRAPH_API_BASE = import.meta.env.VITE_GRAPH_API_BASE || "https://graph.microsoft.com/v1.0";

// Validate that all required environment variables are set
export const validateConfig = (): { valid: boolean; missing: string[] } => {
  const missing: string[] = [];

  if (!SPE_CONFIG.CLIENT_ID) missing.push("VITE_CLIENT_ID");
  if (!SPE_CONFIG.TENANT_ID) missing.push("VITE_TENANT_ID");
  if (!SPE_CONFIG.CONTAINER_TYPE_ID) missing.push("VITE_CONTAINER_TYPE_ID");

  if (missing.length > 0) {
    logger.error("Missing required environment variables", { missing });
  }

  return {
    valid: missing.length === 0,
    missing
  };
};
