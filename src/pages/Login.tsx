import { useMsal } from "@azure/msal-react";
import { loginRequest } from "@/config/msal";
import { Button } from "@/components/ui/button";
import { Card, CardContent, CardDescription, CardHeader, CardTitle } from "@/components/ui/card";
import { Footer } from "@/components/Footer";
import { toast } from "@/hooks/use-toast";
import { logger } from "@/lib/logger";

export const Login = () => {
  const { instance } = useMsal();

  const handleLogin = async () => {
    try {
      await instance.loginRedirect(loginRequest);
    } catch (error) {
      logger.error("Login failed", error);
      toast({
        variant: "destructive",
        title: "Login Failed",
        description: "Unable to sign in. Please try again.",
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
                Document Management App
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
            >
              Sign in
            </Button>
            <p className="text-sm text-center text-gray-500">
              Use your organizational account to access your containers
            </p>
          </CardContent>
        </Card>
      </div>
      <Footer />
    </div>
  );
};
