import { useEffect, useState, lazy, Suspense } from "react";
import { MsalProvider } from "@azure/msal-react";
import { PublicClientApplication } from "@azure/msal-browser";
import { msalConfig } from "@/config/msal";
import { validateConfig } from "@/config/spe";
import { Toaster } from "@/components/ui/toaster";
import { Toaster as Sonner } from "@/components/ui/sonner";
import { TooltipProvider } from "@/components/ui/tooltip";
import { QueryClient, QueryClientProvider } from "@tanstack/react-query";
import { BrowserRouter, Routes, Route } from "react-router-dom";
import { Card, CardContent, CardDescription, CardHeader, CardTitle } from "@/components/ui/card";
import { AlertCircle } from "lucide-react";
import { ErrorBoundary } from "@/components/ErrorBoundary";

// Lazy load page components for code splitting
const Index = lazy(() => import("./pages/Index"));
const ContainerBrowser = lazy(() => import("./pages/ContainerBrowser"));
const NotFound = lazy(() => import("./pages/NotFound"));

// Configure TanStack Query with sensible defaults
const queryClient = new QueryClient({
  defaultOptions: {
    queries: {
      staleTime: 60000, // 1 minute - data considered fresh for 1 min
      gcTime: 300000, // 5 minutes - cached data kept for 5 min
      retry: 1, // Retry failed requests once
      refetchOnWindowFocus: false, // Don't refetch when window regains focus
    },
  },
});

const msalInstance = new PublicClientApplication(msalConfig);

const App = () => {
  const [initialized, setInitialized] = useState(false);
  const configValidation = validateConfig();

  useEffect(() => {
    const initializeMsal = async () => {
      try {
        await msalInstance.initialize();
        // Handle redirect promise to complete login/logout flow
        await msalInstance.handleRedirectPromise();
        setInitialized(true);
      } catch (error) {
        console.error("MSAL initialization failed:", error);
        setInitialized(true); // Set initialized even on error to show login page
      }
    };

    initializeMsal();
  }, []);

  // Show configuration error if env vars are missing
  if (!configValidation.valid) {
    return (
      <div className="flex items-center justify-center min-h-screen bg-gray-50 p-4">
        <Card className="w-full max-w-lg shadow-xl border-destructive">
          <CardHeader>
            <div className="flex items-center gap-3">
              <div className="h-12 w-12 rounded-full bg-destructive/10 flex items-center justify-center">
                <AlertCircle className="h-6 w-6 text-destructive" />
              </div>
              <div>
                <CardTitle className="text-destructive">Configuration Error</CardTitle>
                <CardDescription>Missing required environment variables</CardDescription>
              </div>
            </div>
          </CardHeader>
          <CardContent className="space-y-4">
            <p className="text-sm text-muted-foreground">
              The following environment variables are missing. Please add them to your <code className="bg-muted px-1 py-0.5 rounded">.env</code> file:
            </p>
            <ul className="list-disc list-inside space-y-2 bg-muted/50 p-4 rounded-lg">
              {configValidation.missing.map((varName) => (
                <li key={varName} className="text-sm font-mono text-foreground">
                  {varName}
                </li>
              ))}
            </ul>
            <p className="text-xs text-muted-foreground">
              Copy <code className="bg-muted px-1 py-0.5 rounded">.env.example</code> to <code className="bg-muted px-1 py-0.5 rounded">.env</code> and fill in your values.
            </p>
          </CardContent>
        </Card>
      </div>
    );
  }

  if (!initialized) {
    return (
      <div className="flex items-center justify-center min-h-screen bg-background">
        <div className="text-center">
          <div className="animate-spin rounded-full h-12 w-12 border-b-2 border-primary mx-auto mb-4"></div>
          <p className="text-muted-foreground">Loading...</p>
        </div>
      </div>
    );
  }

  return (
    <ErrorBoundary>
      <MsalProvider instance={msalInstance}>
        <QueryClientProvider client={queryClient}>
          <TooltipProvider>
            <Toaster />
            <Sonner />
            <BrowserRouter
              future={{
                v7_startTransition: true,
                v7_relativeSplatPath: true,
              }}
            >
              <Suspense fallback={
                <div className="flex items-center justify-center min-h-screen bg-background">
                  <div className="text-center">
                    <div className="animate-spin rounded-full h-12 w-12 border-b-2 border-primary mx-auto mb-4"></div>
                    <p className="text-muted-foreground">Loading...</p>
                  </div>
                </div>
              }>
                <Routes>
                  <Route path="/" element={<Index />} />
                  <Route path="/dashboard" element={<Index />} />
                  <Route path="/container/:containerId" element={<ContainerBrowser />} />
                  {/* ADD ALL CUSTOM ROUTES ABOVE THE CATCH-ALL "*" ROUTE */}
                  <Route path="*" element={<NotFound />} />
                </Routes>
              </Suspense>
            </BrowserRouter>
          </TooltipProvider>
        </QueryClientProvider>
      </MsalProvider>
    </ErrorBoundary>
  );
};

export default App;
