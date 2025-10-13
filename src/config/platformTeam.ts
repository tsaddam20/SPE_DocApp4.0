import { configurePlatformTeam } from "@/services/platformPermissions";
import { logger } from "@/lib/logger";

/**
 * Platform Team Configuration
 *
 * This file initializes the platform team members who will automatically
 * receive Manager role on all newly created containers.
 *
 * Configuration priority:
 * 1. Environment variable: VITE_PLATFORM_TEAM_EMAILS (recommended for production)
 * 2. Hardcoded array below (for development/testing)
 */

// Parse platform team emails from environment variable
const envEmails = import.meta.env.VITE_PLATFORM_TEAM_EMAILS
  ? (import.meta.env.VITE_PLATFORM_TEAM_EMAILS as string)
      .split(',')
      .map((email: string) => email.trim())
      .filter((email: string) => email.length > 0)
  : [];

// Fallback: Hardcoded platform team emails (for development)
// Replace these with your actual platform team email addresses
const hardcodedEmails: string[] = [
  // Add your platform team email addresses here for development
  // Example: "platform-admin@yourcompany.com",
  // Example: "support-team@yourcompany.com",
];

// Use env emails if available, otherwise use hardcoded
const platformTeamEmails = envEmails.length > 0 ? envEmails : hardcodedEmails;

// Configure platform team
if (platformTeamEmails.length > 0) {
  configurePlatformTeam(platformTeamEmails);
  logger.info(`Platform team configured with ${platformTeamEmails.length} members`, {
    members: platformTeamEmails.map(email => email.replace(/@.*/, '@***')) // Mask domain for security
  });
} else {
  logger.warn('No platform team members configured. Platform team will not be automatically added to containers.');
  logger.info('To configure platform team: Set VITE_PLATFORM_TEAM_EMAILS environment variable or update src/config/platformTeam.ts');
}

export { platformTeamEmails };
