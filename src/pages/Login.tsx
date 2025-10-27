import { useMsal } from "@azure/msal-react";
import { loginRequest } from "@/config/msal";
import { Button } from "@/components/ui/button";
import { Card, CardContent, CardDescription, CardHeader, CardTitle } from "@/components/ui/card";
import { Footer } from "@/components/Footer";
import { toast } from "@/hooks/use-toast";
import { getFriendlyErrorMessage, logError } from "@/lib/errorHandler";
import { useState } from "react";
import { Loader2 } from "lucide-react";

export const Login = () => {
  const { instance } = useMsal();
  const [isLoggingIn, setIsLoggingIn] = useState(false);

  const handleLogin = async () => {
    try {
      setIsLoggingIn(true);
      await instance.loginRedirect(loginRequest);
    } catch (error) {
      logError("Login failed", error);
      const friendlyError = getFriendlyErrorMessage(error);

      setIsLoggingIn(false);
      toast({
        variant: friendlyError.severity === 'error' ? "destructive" : "default",
        title: friendlyError.title,
        description: friendlyError.message,
      });
    }
  };

  return (
    <div className="min-h-screen flex flex-col bg-gray-50">
      <div className="flex-1 flex items-center justify-center px-6 py-12">
        <Card className="w-full max-w-md shadow-xl border-0">
          <CardHeader className="text-center space-y-6 pt-8">
            <div>
              <CardTitle className="text-2xl font-semibold text-gray-900">
                Sharepoint Embedded App
              </CardTitle>
              <CardDescription className="mt-3 text-base text-gray-600">
                Manage your documents and files securely with SharePoint Embedded
              </CardDescription>
            </div>
          </CardHeader>
          <CardContent className="space-y-6 px-8 pb-8">
            <Button
              onClick={handleLogin}
              className="w-full h-11 text-base font-medium"
              size="lg"
              disabled={isLoggingIn}
            >
              {isLoggingIn ? (
                <>
                  <Loader2 className="mr-2 h-5 w-5 animate-spin" />
                  Signing in...
                </>
              ) : (
                "Sign in"
              )}
            </Button>
            <p className="text-sm text-center text-gray-500">

            </p>
          </CardContent>
        </Card>
      </div>
      <Footer />
    </div>
  );
};
