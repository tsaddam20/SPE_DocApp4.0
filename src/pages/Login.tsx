import { useMsal } from "@azure/msal-react";
import { loginRequest } from "@/config/msal";
import { Button } from "@/components/ui/button";
import { Card, CardContent, CardDescription, CardHeader, CardTitle } from "@/components/ui/card";
import { Scale } from "lucide-react";
import { Footer } from "@/components/Footer";
import { toast } from "@/hooks/use-toast";

export const Login = () => {
  const { instance } = useMsal();

  const handleLogin = async () => {
    try {
      await instance.loginPopup(loginRequest);
    } catch (error) {
      console.error("Login failed:", error);
      toast({
        variant: "destructive",
        title: "Login Failed",
        description: "Unable to sign in. Please try again.",
      });
    }
  };

  return (
    <div className="min-h-screen flex flex-col bg-gradient-to-br from-background via-accent/30 to-background">
      <div className="flex-1 flex items-center justify-center px-6 py-12">
        <Card className="w-full max-w-md shadow-lg">
          <CardHeader className="text-center space-y-4">
            <div className="mx-auto w-16 h-16 bg-primary/10 rounded-2xl flex items-center justify-center">
              <Scale className="h-9 w-9 text-primary" />
            </div>
            <div>
              <CardTitle className="text-3xl font-semibold">Contoso Legal</CardTitle>
              <CardDescription className="mt-2 text-base">
                Manage your legal cases and documents securely
              </CardDescription>
            </div>
          </CardHeader>
          <CardContent className="space-y-6">
            <Button 
              onClick={handleLogin} 
              className="w-full h-12 text-base"
              size="lg"
            >
              Sign in with Microsoft
            </Button>
            <p className="text-xs text-center text-muted-foreground">
              Use your organizational account to access your legal cases
            </p>
          </CardContent>
        </Card>
      </div>
      <Footer />
    </div>
  );
};
