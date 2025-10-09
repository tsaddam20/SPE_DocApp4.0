# Admin Consent Guide for External Users

## The Problem

External users (like Gmail accounts) invited to your organization are getting this error:

```
AADSTS65001: The user or administrator has not consented to use the application
```

## Why This Happens

SharePoint Embedded requires the `FileStorageContainer.Selected` permission, which **requires admin consent** before any user can access it. External users cannot consent to this permission themselves.

## Solution: Admin Must Grant Consent

An administrator in your organization must pre-consent to the application permissions. Here's how:

### Method 1: Azure Portal Admin Consent

1. **Go to Azure Portal**: https://portal.azure.com
2. **Navigate to**: Azure Active Directory → Enterprise Applications
3. **Find your application**: Search for "Sharepoint Embedded 2" (or the app with ID: `faf9bdb1-e471-4226-8ff4-36cd104685a8`)
4. **Click on**: Permissions
5. **Click**: "Grant admin consent for [Your Organization]"
6. **Confirm** the consent dialog

### Method 2: Admin Consent URL

An administrator can visit this URL to grant consent directly:

```
https://login.microsoftonline.com/{TENANT_ID}/adminconsent?client_id=faf9bdb1-e471-4226-8ff4-36cd104685a8
```

Replace `{TENANT_ID}` with your organization's tenant ID: `2d3cef79-9941-40ed-90d5-296c06e4a90a`

Full URL:
```
https://login.microsoftonline.com/2d3cef79-9941-40ed-90d5-296c06e4a90a/adminconsent?client_id=faf9bdb1-e471-4226-8ff4-36cd104685a8
```

### Method 3: PowerShell

```powershell
Connect-AzureAD
New-AzureADServicePrincipal -AppId "faf9bdb1-e471-4226-8ff4-36cd104685a8"
```

## Additional Requirements for External Users

1. **Guest User Setup**: The external user must be properly invited as a guest in your Azure AD tenant
2. **OneDrive License**: External users may need a OneDrive license to list containers (Microsoft limitation)
3. **Container Permissions**: Even with consent, users only see containers they have explicit permissions to access

## After Admin Grants Consent

1. **External user should log out** from the application
2. **Clear browser cache** (or use incognito/private browsing)
3. **Log in again** - access should now work

## Verification

After admin consent is granted, when external users log in:
- They should see a simpler consent prompt (if any)
- They should be able to access the dashboard
- They can view legal cases they have permissions for

## Troubleshooting

If the issue persists after admin consent:
- Verify the user has been added as a guest in Azure AD
- Check if the user has permissions to any containers
- Ensure the user has a OneDrive license (for listing operations)
- Review the app's API permissions in Azure Portal
