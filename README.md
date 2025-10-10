# ShareP## Key Features

- **Container Management** - Create, manage, and organize document containers
-## Tenant Migration**Advanced Permissions** - Reader, Writer, Manager, and Owner roles with inheritance
- **File Operations** - Upload, download, preview, rename, and organize files
- **Search & Navigation** - Debounced search with breadcrumb navigation
- **Collaboration** - Real-time permission management and user access control
- **Tenant Migration** - Zero-code migration between Microsoft 365 tenants
- **Responsive Design** - Modern UI built with Tailwind CSS and Radix UIdded Document Management

A production-ready React application for enterprise document management using SharePoint Embedded containers with advanced role-based access control and seamless tenant migration support.

## Overview

Modern document management solution built on Microsoft SharePoint Embedded, providing secure container-based file storage with granular permissions, real-time collaboration, and enterprise-grade security.

## Key Features

- ** Container Management** - Create, manage, and organize document containers
- ** Advanced Permissions** - Reader, Writer, Manager, and Owner roles with inheritance
- ** File Operations** - Upload, download, preview, rename, and organize files
- ** Search & Navigation** - Debounced search with breadcrumb navigation
- ** Collaboration** - Real-time permission management and user access control
- ** Tenant Migration** - Zero-code migration between Microsoft 365 tenants
- ** Responsive Design** - Modern UI built with Tailwind CSS and Radix UI

## Quick Start

### Prerequisites

- **Node.js 18+** and npm
- **Azure AD Application** with SharePoint Embedded permissions
- **SharePoint Embedded Container Type** configured
- **Admin Consent** granted for required Graph API permissions

### Installation

```bash
# Clone the repository
git clone https://github.com/tsaddam20/SPE_DocApp.git
cd SPE_DocApp

# Install dependencies
npm install

# Configure environment
cp .env.example .env
# Edit .env with your tenant configuration

# Start development server
npm run dev
```

### Environment Configuration

```bash
# Required environment variables
VITE_CLIENT_ID=your-azure-app-client-id
VITE_TENANT_ID=your-microsoft-365-tenant-id
VITE_CONTAINER_TYPE_ID=your-sharepoint-embedded-container-type-id
```

## Architecture

### Technology Stack

- **Frontend**: React 18.3.1 + TypeScript 5.8.3
- **Build Tool**: Vite 5.4.19 for optimized production builds
- **Authentication**: MSAL.js with OAuth 2.0 PKCE flow
- **API Integration**: Microsoft Graph API for SharePoint Embedded
- **State Management**: TanStack Query for efficient API state management
- **UI Framework**: Tailwind CSS + Radix UI components
- **Error Handling**: React Error Boundaries with centralized logging

### Project Structure

```
src/
├── components/          # Reusable UI components
│   ├── ErrorBoundary.tsx    # Error boundary for crash prevention
│   ├── PermissionsDialog.tsx # Advanced permission management
│   └── ui/              # Shadcn UI components
├── config/              # Application configuration
│   ├── msal.ts          # Authentication configuration
│   └── spe.ts           # SharePoint Embedded settings
├── hooks/               # Custom React hooks
│   ├── useDebounce.ts   # Debounced search optimization
│   └── useGraphApiService.ts # Graph API integration
├── lib/                 # Utility libraries
│   ├── logger.ts        # Production-ready logging
│   └── utils.ts         # Common utilities
├── pages/               # Application pages
│   ├── Dashboard.tsx    # Container management dashboard
│   └── ContainerBrowser.tsx # File browser and operations
└── services/            # API services
    └── graphApi.ts      # Microsoft Graph API client
```

## Security & Compliance

- **OAuth 2.0 PKCE Flow** - No client secrets required for SPA
- **Role-Based Access Control** - Granular permissions at container and file level
- **Environment Validation** - Built-in configuration validation
- **Error Boundaries** - Prevents application crashes
- **Production Logging** - Centralized logging with monitoring hooks
- **Secure Token Management** - Automatic token refresh and storage

## Tenant Migration

Migrate between Microsoft 365 tenants with minimal configuration changes:

### Migration Requirements
1. Azure AD app registration in target tenant
2. SharePoint Embedded container type in target tenant
3. Admin consent for required permissions

### Migration Process
1. Update three environment variables in `.env`
2. Deploy application to target environment
3. No code changes required

See `TENANT_MIGRATION_GUIDE.md` for detailed instructions.

## Production Deployment

### Build for Production

```bash
# Create optimized production build
npm run build

# Preview production build locally
npm run preview
```

### Deployment Options

- **Static Hosting**: Deploy `dist/` folder to any static hosting service
- **CDN**: Upload to Azure Static Web Apps, Netlify, or Vercel
- **Enterprise**: Host on internal web servers with proper SPA routing

### Performance Metrics

- **Bundle Size**: 774KB (223KB gzipped)
- **Build Time**: ~12 seconds
- **Load Time**: <2 seconds on modern connections

## Development

### Available Scripts

```bash
npm run dev          # Start development server
npm run build        # Build for production
npm run preview      # Preview production build
npm run lint         # Run ESLint
```

### Code Quality

- **TypeScript** for type safety
- **ESLint** for code quality
- **Error Boundaries** for runtime safety
- **Production Logging** for monitoring

## API Permissions

Required Microsoft Graph API permissions:

```yaml
Delegated Permissions:
  - FileStorageContainer.Selected
  - Files.ReadWrite.All
  - User.Read
```

## Support

### Documentation
- **Setup Guide**: See installation instructions above
- **Migration Guide**: `TENANT_MIGRATION_GUIDE.md`
- **Environment Template**: `.env.template`

### Troubleshooting
- Verify environment variables are correctly configured
- Ensure admin consent is granted for all required permissions
- Check Azure AD app registration has correct redirect URIs
- Confirm SharePoint Embedded container type is properly configured

**Built with Microsoft SharePoint Embedded** | **Production Ready** | **Enterprise Security**
