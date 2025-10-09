import { useState, useEffect } from "react";
import { useMsal } from "@azure/msal-react";
import { GraphApiService, Container } from "@/services/graphApi";
import { graphScopes } from "@/config/msal";
import { Header } from "@/components/Header";
import { Footer } from "@/components/Footer";
import { Button } from "@/components/ui/button";
import { Card, CardContent, CardDescription, CardHeader, CardTitle } from "@/components/ui/card";
import { Dialog, DialogContent, DialogDescription, DialogFooter, DialogHeader, DialogTitle, DialogTrigger } from "@/components/ui/dialog";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import { Textarea } from "@/components/ui/textarea";
import { Plus, Folder, Loader2 } from "lucide-react";
import { toast } from "@/hooks/use-toast";
import { useNavigate } from "react-router-dom";

export const Dashboard = () => {
  const { instance, accounts } = useMsal();
  const navigate = useNavigate();
  const [cases, setCases] = useState<Container[]>([]);
  const [loading, setLoading] = useState(true);
  const [creating, setCreating] = useState(false);
  const [dialogOpen, setDialogOpen] = useState(false);
  const [newCase, setNewCase] = useState({ name: "", description: "" });

  const loadCases = async () => {
    try {
      setLoading(true);
      const response = await instance.acquireTokenSilent({
        scopes: graphScopes.fileStorage,
        account: accounts[0],
      });

      const graphApi = new GraphApiService(response.accessToken);
      const containers = await graphApi.listContainers();
      setCases(containers);
    } catch (error: any) {
      console.error("Failed to load cases:", error);
      
      // Check for consent required error
      if (error?.errorCode === "consent_required" || 
          error?.message?.includes("AADSTS65001") ||
          error?.message?.includes("has not consented")) {
        toast({
          variant: "destructive",
          title: "Admin Consent Required",
          description: "An administrator must grant consent to this application before you can access containers. Please contact your IT administrator.",
        });
      } else if (error?.response?.status === 403) {
        toast({
          variant: "destructive",
          title: "Access Denied",
          description: "You may need a OneDrive license or container permissions to view cases. Please contact your administrator.",
        });
      } else {
        toast({
          variant: "destructive",
          title: "Error",
          description: "Failed to load legal cases. Please try again.",
        });
      }
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    loadCases();
  }, []);

  const handleCreateCase = async () => {
    if (!newCase.name.trim()) {
      toast({
        variant: "destructive",
        title: "Error",
        description: "Case name is required",
      });
      return;
    }

    try {
      setCreating(true);
      const response = await instance.acquireTokenSilent({
        scopes: graphScopes.fileStorage,
        account: accounts[0],
      });

      const graphApi = new GraphApiService(response.accessToken);
      await graphApi.createContainer(newCase.name, newCase.description);
      
      toast({
        title: "Success",
        description: "Legal case created successfully",
      });

      setDialogOpen(false);
      setNewCase({ name: "", description: "" });
      loadCases();
    } catch (error: any) {
      console.error("Failed to create case:", error);
      
      // Check for consent required error
      if (error?.errorCode === "consent_required" || 
          error?.message?.includes("AADSTS65001") ||
          error?.message?.includes("has not consented")) {
        toast({
          variant: "destructive",
          title: "Admin Consent Required",
          description: "An administrator must grant consent before you can create cases.",
        });
      } else {
        toast({
          variant: "destructive",
          title: "Error",
          description: "Failed to create legal case. Please try again.",
        });
      }
    } finally {
      setCreating(false);
    }
  };

  const openCase = (caseItem: Container) => {
    navigate(`/case/${caseItem.id}`, { state: { caseName: caseItem.displayName } });
  };

  return (
    <div className="min-h-screen flex flex-col bg-background">
      <Header />
      
      <main className="flex-1 container mx-auto px-6 py-8">
        <div className="mb-8 flex items-center justify-between">
          <div>
            <h2 className="text-3xl font-semibold text-foreground">Legal Cases</h2>
            <p className="text-muted-foreground mt-2">Manage and access your legal case files</p>
          </div>
          
          <Dialog open={dialogOpen} onOpenChange={setDialogOpen}>
            <DialogTrigger asChild>
              <Button size="lg" className="shadow-sm">
                <Plus className="h-5 w-5 mr-2" />
                New Case
              </Button>
            </DialogTrigger>
            <DialogContent>
              <DialogHeader>
                <DialogTitle>Create New Legal Case</DialogTitle>
                <DialogDescription>
                  Enter the details for the new legal case
                </DialogDescription>
              </DialogHeader>
              <div className="space-y-4 py-4">
                <div className="space-y-2">
                  <Label htmlFor="name">Case Name *</Label>
                  <Input
                    id="name"
                    placeholder="e.g., Smith v. Johnson 2024"
                    value={newCase.name}
                    onChange={(e) => setNewCase({ ...newCase, name: e.target.value })}
                  />
                </div>
                <div className="space-y-2">
                  <Label htmlFor="description">Description (Optional)</Label>
                  <Textarea
                    id="description"
                    placeholder="Brief description of the case"
                    value={newCase.description}
                    onChange={(e) => setNewCase({ ...newCase, description: e.target.value })}
                    rows={3}
                  />
                </div>
              </div>
              <DialogFooter>
                <Button variant="outline" onClick={() => setDialogOpen(false)} disabled={creating}>
                  Cancel
                </Button>
                <Button onClick={handleCreateCase} disabled={creating}>
                  {creating && <Loader2 className="mr-2 h-4 w-4 animate-spin" />}
                  Create Case
                </Button>
              </DialogFooter>
            </DialogContent>
          </Dialog>
        </div>

        {loading ? (
          <div className="flex items-center justify-center py-16">
            <Loader2 className="h-8 w-8 animate-spin text-primary" />
          </div>
        ) : cases.length === 0 ? (
          <Card className="border-dashed">
            <CardContent className="flex flex-col items-center justify-center py-16 text-center">
              <Folder className="h-16 w-16 text-muted-foreground mb-4" />
              <CardTitle className="mb-2">No legal cases yet</CardTitle>
              <CardDescription className="mb-6">
                Create your first legal case to get started
              </CardDescription>
              <Button onClick={() => setDialogOpen(true)}>
                <Plus className="h-4 w-4 mr-2" />
                Create First Case
              </Button>
            </CardContent>
          </Card>
        ) : (
          <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-6">
            {cases.map((caseItem) => (
              <Card
                key={caseItem.id}
                className="hover:shadow-md transition-all cursor-pointer group"
                onClick={() => openCase(caseItem)}
              >
                <CardHeader>
                  <div className="flex items-start gap-3">
                    <div className="p-2 bg-primary/10 rounded-lg">
                      <Folder className="h-6 w-6 text-primary" />
                    </div>
                    <div className="flex-1 min-w-0">
                      <CardTitle className="text-lg group-hover:text-primary transition-colors truncate">
                        {caseItem.displayName}
                      </CardTitle>
                      <CardDescription className="text-xs mt-1">
                        Created {new Date(caseItem.createdDateTime).toLocaleDateString()}
                      </CardDescription>
                    </div>
                  </div>
                </CardHeader>
                {caseItem.description && (
                  <CardContent>
                    <p className="text-sm text-muted-foreground line-clamp-2">
                      {caseItem.description}
                    </p>
                  </CardContent>
                )}
              </Card>
            ))}
          </div>
        )}
      </main>

      <Footer />
    </div>
  );
};
