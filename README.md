# SharePoint Embedded Document Management App

A modern document management application built with SharePoint Embedded for secure, container-based file storage.

## Tech Stack

### Frontend
- **React** 18.3.1 with TypeScript
- **Vite** - Build tool
- **Tailwind CSS** + **Radix UI** - Styling and components
- **TanStack Query** - Data fetching and caching

### Backend/API
- **Microsoft Graph API** - SharePoint Embedded operations
- **Azure AD** - Authentication and authorization

### Authentication
- **MSAL.js** 4.x - Microsoft Authentication Library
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
VITE_CLIENT_ID=your-azure-app-client-id
VITE_TENANT_ID=your-microsoft-365-tenant-id
VITE_CONTAINER_TYPE_ID=your-container-type-id
```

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
│   ├── use-toast.ts                 # Toast notifications
│   └── use-mobile.tsx               # Mobile detection
│
├── lib/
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

### Development
```bash
npm run dev              # Start development server (http://localhost:8080)
npm run lint             # Run ESLint
npm run preview          # Preview production build
```

### Testing
```bash
npm test                 # Run unit tests
npm run test:ui          # Run unit tests with UI
npm run test:coverage    # Run tests with coverage report
npm run test:e2e         # Run E2E tests with Playwright
npm run test:e2e:ui      # Run E2E tests with Playwright UI
npm run test:e2e:debug   # Debug E2E tests
npm run test:e2e:report  # View E2E test report
```

### Production
```bash
npm run build            # Build for production
npm run build:dev        # Build in development mode
```

## Required Azure Permissions

Your Azure AD App needs these Microsoft Graph API permissions:
- `FileStorageContainer.Selected` (Delegated) - Required for all SharePoint Embedded operations including containers, files, folders, and permissions

**Note:** Admin consent is required for this permission.

## Production Deployment

For comprehensive production deployment guide including:
- Pre-deployment checklist
- Azure Static Web Apps deployment
- Monitoring setup with Application Insights
- Security best practices
- Performance optimization
- Troubleshooting

**See [README_PROD.md](./README_PROD.md) for complete production deployment guide.**

### Quick Build

```bash
# Create optimized build
npm run build

# Output will be in /dist folder
# Deploy /dist to any static hosting service
```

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


