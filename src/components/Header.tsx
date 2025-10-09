import { useMsal } from "@azure/msal-react";
import { Button } from "@/components/ui/button";
import { LogOut, Scale } from "lucide-react";

export const Header = () => {
  const { instance, accounts } = useMsal();

  const handleLogout = () => {
    localStorage.clear();
    instance.logoutPopup();
  };

  const userEmail = accounts[0]?.username;

  return (
    <header className="border-b bg-card shadow-sm sticky top-0 z-50">
      <div className="container mx-auto px-6 py-4 flex items-center justify-between">
        <div className="flex items-center gap-3">
          <Scale className="h-7 w-7 text-primary" />
          <h1 className="text-2xl font-semibold text-foreground">Contoso Legal</h1>
        </div>
        
        <div className="flex items-center gap-4">
          {userEmail && (
            <span className="text-sm text-muted-foreground hidden sm:inline">
              {userEmail}
            </span>
          )}
          <Button variant="outline" size="sm" onClick={handleLogout}>
            <LogOut className="h-4 w-4 mr-2" />
            Logout
          </Button>
        </div>
      </div>
    </header>
  );
};
