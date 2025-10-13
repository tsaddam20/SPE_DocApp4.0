# Platform Team Manager Access Setup Guide

## Overview

This guide explains how to configure your SharePoint Embedded application so that **Platform Team members automatically get Manager role** on all newly created containers, while end users remain as Owners.

---

## How It Works

### User Flow:
```
1. End User creates container → Automatically becomes Owner ✅
2. Platform Team members → Automatically added as Managers ✅
```

### Roles Explained:

| Role | Permissions | Who Gets It |
|------|-------------|-------------|
| **Owner** | Full control, can delete container | End User (creator) |
| **Manager** | Manage content & permissions, cannot delete | Platform Team |
| **Writer** | Edit content only | Regular collaborators |
| **Reader** | View only | External users |

---

## Step 1: Configure Platform Team Members

Add your platform team email addresses to the configuration file.

### Option A: Using Environment Variable (Recommended for Production)

1. Add to your `.env` file:
```env
# Platform Team Members (comma-separated)
VITE_PLATFORM_TEAM_EMAILS=platform-admin@yourcompany.com,support@yourcompany.com,devops@yourcompany.com
```

2. Add to GitHub Secrets (for deployed version):
   - Go to: https://github.com/tsaddam20/SPE_DocApp/settings/secrets/actions
   - Add new secret: `VITE_PLATFORM_TEAM_EMAILS`
   - Value: `platform-admin@yourcompany.com,support@yourcompany.com`

3. Update the workflow file to pass this secret:

Edit `.github/workflows/azure-static-web-apps-red-tree-099cc7a0f.yml`:

```yaml
env:
  VITE_CLIENT_ID: ${{ secrets.VITE_CLIENT_ID }}
  VITE_TENANT_ID: ${{ secrets.VITE_TENANT_ID }}
  VITE_CONTAINER_TYPE_ID: ${{ secrets.VITE_CONTAINER_TYPE_ID }}
  VITE_PLATFORM_TEAM_EMAILS: ${{ secrets.VITE_PLATFORM_TEAM_EMAILS }}
```

4. Create initialization file `src/config/platformTeam.ts`:

```typescript
import { configurePlatformTeam } from "@/services/platformPermissions";

// Parse platform team emails from environment variable
const platformTeamEmails = import.meta.env.VITE_PLATFORM_TEAM_EMAILS
  ? import.meta.env.VITE_PLATFORM_TEAM_EMAILS.split(',').map((email: string) => email.trim())
  : [];

// Configure platform team
if (platformTeamEmails.length > 0) {
  configurePlatformTeam(platformTeamEmails);
  console.log(`Platform team configured with ${platformTeamEmails.length} members`);
}

export { platformTeamEmails };
```

5. Import in `src/App.tsx` (at the top):

```typescript
import './config/platformTeam'; // Initialize platform team configuration
```

### Option B: Hardcode in Code (For Testing/Development)

Edit `src/services/platformPermissions.ts` (line 8-12):

```typescript
const PLATFORM_TEAM_MANAGERS: string[] = [
  "your-email@yourcompany.com",           // Platform Admin
  "team-member@yourcompany.com",          // Support Team
  "another-admin@yourcompany.com",        // DevOps Team
];
```

---

## Step 2: Update Container Creation Logic

Find where containers are created in your app and update to use the new function.

### Find Your Container Creation Code:

```bash
# Search for container creation
grep -r "createContainer" src/
```

### Update the Code:

**Before (Old Code):**
```typescript
// Old way - only user becomes owner
const container = await graphService.createContainer(displayName, description);
```

**After (New Code):**
```typescript
// New way - user becomes owner, platform team becomes managers
import { createContainerWithPlatformAccess } from "@/services/platformPermissions";

const container = await createContainerWithPlatformAccess(
  graphService,
  displayName,
  description
);
```

---

## Step 3: Example Implementation

Here's a complete example of how to update your container creation component:

```typescript
// src/components/CreateContainerDialog.tsx (or similar)
import { useState } from "react";
import { useMsal } from "@azure/msal-react";
import { GraphApiService } from "@/services/graphApi";
import { createContainerWithPlatformAccess } from "@/services/platformPermissions";
import { loginRequest } from "@/config/msal";

export const CreateContainerDialog = () => {
  const { instance, accounts } = useMsal();
  const [containerName, setContainerName] = useState("");
  const [description, setDescription] = useState("");
  const [loading, setLoading] = useState(false);

  const handleCreateContainer = async () => {
    try {
      setLoading(true);

      // Get access token
      const response = await instance.acquireTokenSilent({
        ...loginRequest,
        account: accounts[0],
      });

      // Initialize Graph API service
      const graphService = new GraphApiService(response.accessToken);

      // Create container with platform team access
      const container = await createContainerWithPlatformAccess(
        graphService,
        containerName,
        description
      );

      console.log("Container created:", container);
      alert(`Container created successfully!\n\nYou: Owner\nPlatform Team: Managers`);

      // Reset form
      setContainerName("");
      setDescription("");
    } catch (error) {
      console.error("Failed to create container:", error);
      alert("Failed to create container. Please try again.");
    } finally {
      setLoading(false);
    }
  };

  return (
    <div>
      <input
        type="text"
        placeholder="Container Name"
        value={containerName}
        onChange={(e) => setContainerName(e.target.value)}
      />
      <textarea
        placeholder="Description (optional)"
        value={description}
        onChange={(e) => setDescription(e.target.value)}
      />
      <button onClick={handleCreateContainer} disabled={loading || !containerName}>
        {loading ? "Creating..." : "Create Container"}
      </button>
    </div>
  );
};
```

---

## Step 4: Verify It Works

### Test Locally:

1. Run your app: `npm run dev`
2. Sign in as a test user
3. Create a new container
4. Check the console logs - you should see:
   ```
   Container created successfully
   Adding 3 platform team members as Managers...
   Successfully added 3/3 platform team members as Managers
   ```

### Verify Permissions:

Use the Graph API service to check permissions:

```typescript
import { GraphApiService } from "@/services/graphApi";

// Get container permissions
const permissions = await graphService.listContainerPermissions(containerId);

console.log("Container Members:", permissions);
// Should show:
// - Creator: Owner role
// - Platform team members: Manager role
```

---

## Step 5: Deploy to Production

1. Add the secret to GitHub:
   - Go to: https://github.com/tsaddam20/SPE_DocApp/settings/secrets/actions
   - Add: `VITE_PLATFORM_TEAM_EMAILS`
   - Value: Comma-separated emails

2. Update workflow file (if using Option A)

3. Commit and push:
   ```bash
   git add .
   git commit -m "Add platform team manager access on container creation"
   git push
   ```

4. Wait for deployment to complete

5. Test in production

---

## Troubleshooting

### Issue: Platform team members not being added

**Solution:**
- Check console logs for errors
- Verify email addresses are correct (must match userPrincipalName in Azure AD)
- Ensure the user creating the container has permission to add members

### Issue: "Permission denied" error

**Solution:**
- Verify your app has `FileStorageContainer.Selected` permission
- Check that the creating user is authenticated properly

### Issue: Some platform members added, others failed

**Solution:**
- Check console logs for specific failures
- Verify all email addresses exist in your Azure AD tenant
- Ensure platform team members have valid Microsoft 365 licenses

---

## Advanced: Custom Roles for Different Teams

You can extend this to support different roles for different teams:

```typescript
// src/config/platformTeam.ts
const TEAM_CONFIGURATIONS = {
  platformAdmins: {
    emails: ["admin1@company.com", "admin2@company.com"],
    role: "manager" as const
  },
  supportTeam: {
    emails: ["support@company.com"],
    role: "writer" as const
  },
  readOnlyAuditors: {
    emails: ["auditor@company.com"],
    role: "reader" as const
  }
};

export const addAllTeamsToContainer = async (
  graphService: GraphApiService,
  containerId: string
) => {
  for (const [teamName, config] of Object.entries(TEAM_CONFIGURATIONS)) {
    for (const email of config.emails) {
      await graphService.addContainerPermission(containerId, email, config.role);
    }
  }
};
```

---

## Security Considerations

✅ **Best Practices:**
- Store platform team emails in environment variables (not hardcoded)
- Use GitHub Secrets for production deployment
- Limit platform team to necessary personnel only
- Regularly audit platform team membership
- Use Manager role (not Owner) to prevent accidental deletion

❌ **Don't:**
- Hardcode emails in production code
- Give Owner role to platform team (users should remain owners)
- Add external email addresses to platform team
- Share platform team credentials

---

## Summary

### What You Implemented:

✅ **Automatic Role Assignment:**
- End User creates container → Gets Owner role
- Platform Team → Automatically gets Manager role
- No manual intervention needed

✅ **Secure Configuration:**
- Platform team emails stored in environment variables
- Deployed via GitHub Secrets
- No secrets in code

✅ **Production Ready:**
- Error handling for failed permissions
- Logging for debugging
- Works with existing authentication flow

---

## Support

If you need help:
1. Check console logs for detailed error messages
2. Verify email addresses in Azure AD
3. Test with a single platform team member first
4. Review Microsoft Graph API permissions

For Microsoft documentation:
- [SharePoint Embedded Permissions](https://learn.microsoft.com/en-us/sharepoint/dev/embedded/development/sharing-and-perm)
- [Graph API - Add Container Permission](https://learn.microsoft.com/en-us/graph/api/filestoragecontainer-post-permissions)
