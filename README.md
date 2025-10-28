# SharePoint Embedded Document Management App

A modern document management application built with SharePoint Embedded for secure, container-based file storage.

## Tech Stack

### Frontend (React SPA)
- **React** 18.3.1 with TypeScript
- **Vite** 6.4.1 - Build tool and dev server
- **React Router** - Client-side routing
- **Tailwind CSS** + **Radix UI** - Styling and components
- **TanStack Query** - Data fetching and caching

### External APIs
- **Microsoft Graph API** - SharePoint Embedded operations
- **Azure AD / MSAL.js** 4.x - Authentication and authorization
- **OAuth 2.0 PKCE** flow (no client secrets needed)

## Quick Start

### Prerequisites
- Node.js 18+ and npm
- Azure AD Application with SharePoint Embedded permissions
- SharePoint Embedded Container Type configured

### Installation

```bash
# Install dependencies
npm install

# Configure environment variables
cp .env.example .env
# Edit .env with your credentials

# Start development server
npm run dev
```

### Environment Variables

Create a `.env` file in the root directory:

```env
# Required
VITE_CLIENT_ID=your-azure-app-client-id
VITE_TENANT_ID=your-microsoft-365-tenant-id
VITE_CONTAINER_TYPE_ID=your-container-type-id

# Optional (for production monitoring)
VITE_APPINSIGHTS_CONNECTION_STRING=your-application-insights-connection-string
```

See `.env.example` for detailed configuration instructions.

## Project Structure

```
src/
├── components/
│   ├── ui/                           # Reusable UI components (ShadcnUI)
│   ├── container-browser/            # File browser components
│   │   ├── ActionBar.tsx            # Toolbar actions
│   │   ├── Breadcrumb.tsx           # Navigation breadcrumb
│   │   ├── FileList.tsx             # File/folder listing
│   │   ├── SearchBar.tsx            # Search functionality
│   │   ├── FileActionsMenu.tsx      # File context menu
│   │   ├── UploadDialog.tsx         # File upload
│   │   ├── FolderDialog.tsx         # Create folder
│   │   ├── RenameDialog.tsx         # Rename items
│   │   ├── DeleteDialog.tsx         # Delete confirmation
│   │   ├── CopyMoveDialog.tsx       # Copy/move operations
│   │   ├── FileDetailsDialog.tsx    # File properties
│   │   ├── PreviewDialog.tsx        # File preview
│   │   └── NewFileDialog.tsx        # Create new files
│   ├── ContainerRow.tsx             # Container list row component
│   ├── ContainerActionsMenu.tsx     # Container actions dropdown
│   ├── ContainerListSkeleton.tsx    # Loading skeleton for containers
│   ├── FileListSkeleton.tsx         # Loading skeleton for files
│   ├── ErrorBoundary.tsx            # Error handling
│   ├── Header.tsx                   # Navigation header
│   ├── Footer.tsx                   # Footer
│   ├── SkipToContent.tsx            # Accessibility
│   ├── PermissionsDialog.tsx        # Permission management
│   └── RecycleBinDialog.tsx         # Recycle bin management
│
├── config/
│   ├── msal.ts                      # Authentication configuration
│   └── spe.ts                       # SharePoint Embedded settings
│
├── hooks/
│   ├── useDebounce.ts               # Debounce hook for search
│   ├── useFileSearch.ts             # File search functionality
│   ├── useFileOperations.ts         # File operation handlers
│   ├── useContainerNavigation.ts    # Container navigation
│   ├── useContainerRole.ts          # RBAC role management
│   ├── useGraphApi.ts               # Graph API client hook
│   ├── use-toast.ts                 # Toast notifications
│   └── use-mobile.tsx               # Mobile detection
│
├── lib/
│   ├── errorHandler.ts              # Error handling utilities
│   ├── logger.ts                    # Centralized logging
│   ├── utils.ts                     # Utility functions
│   └── fileUtils.ts                 # File-specific utilities
│
├── pages/
│   ├── Login.tsx                    # Login page
│   ├── Dashboard.tsx                # Container management
│   ├── ContainerBrowser.tsx         # File browser
│   ├── NotFound.tsx                 # 404 page
│   └── Index.tsx                    # Landing page
│
├── services/
│   ├── graphApi.ts                  # Microsoft Graph API client
│   └── tokenCache.ts                # Token caching for performance
│
├── App.tsx                          # Main app component
└── main.tsx                         # Entry point
```

## Key Features

- **Container Management** - Create and manage document containers with bulk delete
- **File Operations** - Upload, download, preview, rename, delete, copy, move
- **Bulk Delete** - Select and delete multiple files/folders at once with parallel processing
- **Folder Management** - Create and navigate folder hierarchies
- **Recycle Bin** - Recover deleted files and folders
- **Permissions** - Granular access control (Reader, Writer, Manager, Owner)
- **Search** - Real-time file and folder search with debouncing
- **Office Integration** - Open files in Office Web Apps
- **File Preview** - View documents, images, and PDFs inline
- **Breadcrumb Navigation** - Easy navigation through folder structure
- **Responsive Design** - Works on desktop and mobile
- **Performance Optimized** - Token caching for 99% faster API calls

## Available Scripts

```bash
# Development
npm run dev              # Start development server (http://localhost:8080)
npm run lint             # Run ESLint
npm run preview          # Preview production build

# Production
npm run build            # Build for production
npm run build:dev        # Build in development mode
```

## Required Azure Permissions

Your Azure AD App needs these Microsoft Graph API permissions:
- `FileStorageContainer.Selected` (Delegated) - Required for all SharePoint Embedded operations including containers, files, folders, and permissions

**Note:** Admin consent is required for this permission.

## Common Issues

### Authentication Error
- Verify `VITE_CLIENT_ID` and `VITE_TENANT_ID` are correct
- Ensure admin consent is granted
- Check redirect URIs in Azure AD app registration

### Container Not Found
- Verify `VITE_CONTAINER_TYPE_ID` is correct
- Ensure SharePoint Embedded is properly configured

### Build Errors
- Delete `node_modules` and `package-lock.json`
- Run `npm install` again
- Clear Vite cache: `rm -rf node_modules/.vite`


