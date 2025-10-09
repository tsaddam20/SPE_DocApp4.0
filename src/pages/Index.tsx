import { useIsAuthenticated } from "@azure/msal-react";
import { Login } from "./Login";
import { Dashboard } from "./Dashboard";

const Index = () => {
  const isAuthenticated = useIsAuthenticated();

  return isAuthenticated ? <Dashboard /> : <Login />;
};

export default Index;
