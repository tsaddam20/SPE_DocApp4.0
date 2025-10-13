import { GraphApiService } from "./graphApi";
import { logger } from "@/lib/logger";

/**
 * Configuration for platform team members who should get Manager role on all containers
 * Add your platform team email addresses here
 */
const PLATFORM_TEAM_MANAGERS: string[] = [
  // Add your platform team email addresses here
  // Example: "platform-admin@yourcompany.com",
  // Example: "support-team@yourcompany.com",
];

/**
 * SharePoint Embedded Container Roles
 */
export type ContainerRole = "owner" | "manager" | "writer" | "reader";

/**
 * Add all platform team members as Managers to a newly created container
 * This should be called immediately after container creation
 *
 * @param graphService - Instance of GraphApiService with valid access token
 * @param containerId - The ID of the container to add managers to
 */
export const addPlatformTeamAsManagers = async (
  graphService: GraphApiService,
  containerId: string
): Promise<void> => {
  if (PLATFORM_TEAM_MANAGERS.length === 0) {
    logger.warn("No platform team members configured. Skipping manager assignment.");
    return;
  }

  logger.info(`Adding ${PLATFORM_TEAM_MANAGERS.length} platform team members as Managers...`);

  const results = await Promise.allSettled(
    PLATFORM_TEAM_MANAGERS.map((email) =>
      graphService.addContainerPermission(containerId, email, "manager")
    )
  );

  // Log any failures
  const failures = results.filter((r) => r.status === "rejected");
  if (failures.length > 0) {
    logger.error(`Failed to add ${failures.length} platform team members as Managers`, {
      failures,
      containerId,
    });
  }

  const successes = results.filter((r) => r.status === "fulfilled").length;
  logger.info(`Successfully added ${successes}/${PLATFORM_TEAM_MANAGERS.length} platform team members as Managers`);
};

/**
 * Create container with automatic platform team manager assignment
 * This is a wrapper that combines container creation + platform team assignment
 *
 * @param graphService - Instance of GraphApiService with valid access token
 * @param displayName - Name of the container to create
 * @param description - Optional description for the container
 * @returns The created container object
 */
export const createContainerWithPlatformAccess = async (
  graphService: GraphApiService,
  displayName: string,
  description?: string
): Promise<any> => {
  try {
    // Step 1: Create the container (user becomes Owner automatically)
    logger.info(`Creating container: ${displayName}`);

    const container = await graphService.createContainer(displayName, description);

    logger.info(`Container created successfully`, { containerId: container.id });

    // Step 2: Add platform team as Managers
    await addPlatformTeamAsManagers(graphService, container.id);

    return container;
  } catch (error) {
    logger.error("Failed to create container with platform access", { error });
    throw error;
  }
};

/**
 * Configuration helper: Set platform team members
 * Call this once during app initialization or from admin settings
 *
 * @param emails - Array of email addresses (userPrincipalName) for platform team members
 */
export const configurePlatformTeam = (emails: string[]): void => {
  PLATFORM_TEAM_MANAGERS.length = 0;
  PLATFORM_TEAM_MANAGERS.push(...emails);
  logger.info(`Platform team configured with ${emails.length} members`);
};

/**
 * Get current platform team configuration
 *
 * @returns Array of platform team member emails
 */
export const getPlatformTeamConfig = (): string[] => {
  return [...PLATFORM_TEAM_MANAGERS];
};
