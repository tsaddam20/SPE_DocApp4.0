import { useMsal } from "@azure/msal-react";
import { useNavigate } from "react-router-dom";
import { Button } from "@/components/ui/button";
import { LogOut, Loader2 } from "lucide-react";
import { logger } from "@/lib/logger";
import { tokenCache } from "@/services/tokenCache";
import { useState } from "react";
import {
  DropdownMenu,
  DropdownMenuContent,
  DropdownMenuItem,
  DropdownMenuLabel,
  DropdownMenuSeparator,
  DropdownMenuTrigger,
} from "@/components/ui/dropdown-menu";

export const Header = () => {
  const { instance, accounts } = useMsal();
  const navigate = useNavigate();
  const [isLoggingOut, setIsLoggingOut] = useState(false);

  const handleLogout = async () => {
    try {
      setIsLoggingOut(true);
      const account = accounts[0];

      // Clear token cache before logout
      tokenCache.clearCache();
      logger.info("Token cache cleared on logout");

      // Microsoft recommended approach: Use logoutRedirect
      // This clears both local cache AND server session
      await instance.logoutRedirect({
        account: account,
        postLogoutRedirectUri: window.location.origin,
      });
    } catch (error) {
      logger.error("Logout failed", error);
      setIsLoggingOut(false);
      // Fallback: clear cache and redirect
      tokenCache.clearCache();
      localStorage.clear();
      sessionStorage.clear();
      window.location.href = "/";
    }
  };

  const userEmail = accounts[0]?.username;
  const userName = accounts[0]?.name || userEmail?.split("@")[0] || "User";

  return (
    <header className="border-b bg-white shadow-sm sticky top-0 z-50">
      <div className="container mx-auto px-6 py-4 flex items-center justify-between">
        <h1
          className="text-xl font-semibold text-gray-900 cursor-pointer hover:text-primary transition-colors"
          onClick={() => navigate("/dashboard")}
        >
          SharePoint Embedded App
        </h1>

        <DropdownMenu>
          <DropdownMenuTrigger asChild disabled={isLoggingOut}>
            <Button variant="ghost" className="flex items-center gap-3 hover:bg-gray-100" disabled={isLoggingOut}>
              <span className="text-sm text-gray-700 hidden sm:inline">{userEmail}</span>
              <div className="h-8 w-8 rounded-full bg-primary flex items-center justify-center text-white font-medium">
                {userName.charAt(0).toUpperCase()}
              </div>
            </Button>
          </DropdownMenuTrigger>
          <DropdownMenuContent align="end" className="w-56">
            <DropdownMenuLabel>
              <div className="flex flex-col space-y-1">
                <p className="text-sm font-medium">{userName}</p>
                <p className="text-xs text-muted-foreground">{userEmail}</p>
              </div>
            </DropdownMenuLabel>
            <DropdownMenuSeparator />
            <DropdownMenuItem onClick={handleLogout} disabled={isLoggingOut}>
              {isLoggingOut ? (
                <>
                  <Loader2 className="h-4 w-4 mr-2 animate-spin" />
                  Logging out...
                </>
              ) : (
                <>
                  <LogOut className="h-4 w-4 mr-2" />
                  Logout
                </>
              )}
            </DropdownMenuItem>
          </DropdownMenuContent>
        </DropdownMenu>
      </div>
    </header>
  );
};
