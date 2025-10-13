# Quick Start: Platform Team Manager Access

## ✅ What's Been Implemented

Your app now automatically adds **Platform Team members as Managers** to all newly created containers!

```
User creates container → User becomes Owner
                      → Platform Team becomes Managers (automatic)
```

---

## 🚀 Quick Setup (3 Steps)

### Step 1: Configure Platform Team Emails

**For Development (Testing):**

Edit `src/config/platformTeam.ts` (line 23-26):

```typescript
const hardcodedEmails: string[] = [
  "your-platform-admin@yourcompany.com",   // Add your email here
  "team-member@yourcompany.com",
];
```

**For Production (Recommended):**

1. Add to `.env`:
   ```env
   VITE_PLATFORM_TEAM_EMAILS=admin@company.com,support@company.com
   ```

2. Add to GitHub Secrets:
   - URL: https://github.com/tsaddam20/SPE_DocApp/settings/secrets/actions
   - Secret Name: `VITE_PLATFORM_TEAM_EMAILS`
   - Secret Value: `admin@company.com,support@company.com`

3. Update `.github/workflows/azure-static-web-apps-red-tree-099cc7a0f.yml`:
   ```yaml
   env:
     VITE_CLIENT_ID: ${{ secrets.VITE_CLIENT_ID }}
     VITE_TENANT_ID: ${{ secrets.VITE_TENANT_ID }}
     VITE_CONTAINER_TYPE_ID: ${{ secrets.VITE_CONTAINER_TYPE_ID }}
     VITE_PLATFORM_TEAM_EMAILS: ${{ secrets.VITE_PLATFORM_TEAM_EMAILS }}  # Add this line
   ```

---

### Step 2: Update Container Creation Code

Find where you create containers and replace:

**Old Code:**
```typescript
const container = await graphService.createContainer(displayName, description);
```

**New Code:**
```typescript
import { createContainerWithPlatformAccess } from "@/services/platformPermissions";

const container = await createContainerWithPlatformAccess(
  graphService,
  displayName,
  description
);
```

---

### Step 3: Test It!

1. **Run locally:**
   ```bash
   npm run dev
   ```

2. **Create a test container**

3. **Check console** - you should see:
   ```
   Platform team configured with 2 members
   Creating container: Test Container
   Container created successfully
   Adding 2 platform team members as Managers...
   Successfully added 2/2 platform team members as Managers
   ```

4. **Verify permissions:**
   ```typescript
   const permissions = await graphService.listContainerPermissions(containerId);
   console.log(permissions);
   // Shows: Creator = Owner, Platform team = Manager
   ```

---

## 📋 What Each Role Can Do

| Role | Can Edit Files | Can Add Members | Can Delete Container |
|------|---------------|-----------------|---------------------|
| **Owner** (User) | ✅ Yes | ✅ Yes | ✅ Yes |
| **Manager** (Platform Team) | ✅ Yes | ✅ Yes | ❌ No |
| **Writer** | ✅ Yes | ❌ No | ❌ No |
| **Reader** | ❌ No | ❌ No | ❌ No |

---

## 🔍 Files Created/Modified

### New Files:
- ✅ `src/services/platformPermissions.ts` - Platform team logic
- ✅ `src/config/platformTeam.ts` - Configuration
- ✅ `PLATFORM_TEAM_SETUP.md` - Detailed guide
- ✅ `QUICK_START_PLATFORM_TEAM.md` - This file

### Modified Files:
- ✅ `src/App.tsx` - Added platform team initialization

---

## 🎯 How It Works

### 1. App Initialization:
```typescript
// App.tsx imports platformTeam.ts
import "@/config/platformTeam";

// platformTeam.ts configures the team
configurePlatformTeam(["admin@company.com", "support@company.com"]);
```

### 2. Container Creation:
```typescript
// User creates container
const container = await createContainerWithPlatformAccess(
  graphService,
  "My Project",
  "Project description"
);

// Behind the scenes:
// 1. Container is created (user becomes Owner)
// 2. Platform team members are added as Managers
//    - Uses Graph API: POST /storage/fileStorage/containers/{id}/permissions
//    - Body: { roles: ["manager"], grantedToV2: { user: { userPrincipalName: "..." }}}
```

### 3. Result:
```json
{
  "container": {
    "id": "abc123",
    "displayName": "My Project",
    "permissions": [
      { "user": "creator@company.com", "role": "owner" },
      { "user": "admin@company.com", "role": "manager" },
      { "user": "support@company.com", "role": "manager" }
    ]
  }
}
```

---

## ⚡ Quick Reference

### Check Current Platform Team:
```typescript
import { getPlatformTeamConfig } from "@/services/platformPermissions";

const team = getPlatformTeamConfig();
console.log("Platform Team:", team);
```

### Add Platform Team to Existing Container:
```typescript
import { addPlatformTeamAsManagers } from "@/services/platformPermissions";

await addPlatformTeamAsManagers(graphService, existingContainerId);
```

### List Container Members:
```typescript
const members = await graphService.listContainerPermissions(containerId);
members.forEach(member => {
  console.log(`${member.grantedToV2.user.email}: ${member.roles[0]}`);
});
```

---

## 🚨 Troubleshooting

### Platform team not being added?

**Check console logs:**
```typescript
// Should see this on app start:
"Platform team configured with X members"

// Should see this on container creation:
"Adding X platform team members as Managers..."
"Successfully added X/X platform team members as Managers"
```

**Common Issues:**

1. **No configuration message?**
   - Check `src/config/platformTeam.ts` has valid emails
   - Verify `.env` file if using `VITE_PLATFORM_TEAM_EMAILS`

2. **"Failed to add X platform team members"?**
   - Verify email addresses exist in your Azure AD
   - Check emails match userPrincipalName (use `user@domain.com`, not display name)
   - Ensure platform team members have M365 licenses

3. **"Permission denied" errors?**
   - Verify your app has `FileStorageContainer.Selected` permission
   - Check the creating user is properly authenticated

---

## 📚 Next Steps

1. **Deploy to Production:**
   - Add `VITE_PLATFORM_TEAM_EMAILS` to GitHub Secrets
   - Update workflow file
   - Push changes
   - Test in production

2. **Monitor Logs:**
   - Watch console for platform team assignment
   - Verify permissions in SharePoint Admin Center

3. **Document for Team:**
   - Share this guide with your team
   - Update internal documentation
   - Train support team on new Manager access

---

## 🎉 Success Criteria

Your implementation is working correctly when:

✅ Console shows "Platform team configured with X members" on app start
✅ Console shows "Successfully added X/X" when creating containers
✅ Platform team members can view and manage all containers
✅ Platform team members cannot delete containers (only Owners can)
✅ End users remain Owners of containers they create

---

## 💡 Pro Tips

1. **Test with one platform member first** before adding the whole team
2. **Use different emails for dev/prod** via environment variables
3. **Regularly audit platform team** membership
4. **Document why each person** has platform access
5. **Use Manager role (not Owner)** to prevent accidental deletion

---

## 📞 Support

Need help? Check:

1. **Detailed Guide:** `PLATFORM_TEAM_SETUP.md`
2. **Code Implementation:** `src/services/platformPermissions.ts`
3. **Configuration:** `src/config/platformTeam.ts`
4. **Microsoft Docs:** https://learn.microsoft.com/en-us/sharepoint/dev/embedded/development/sharing-and-perm

---

**You're all set! 🚀 Platform team will now automatically get Manager access to all new containers.**
