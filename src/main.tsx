import { createRoot } from "react-dom/client";
import App from "./App.tsx";
import "./index.css";
import { initializeIcons } from "@fluentui/react/lib/Icons";
import { initializeFileTypeIcons } from "@fluentui/react-file-type-icons";

// Initialize Fluent UI icons and file type icons
initializeIcons();
initializeFileTypeIcons();

createRoot(document.getElementById("root")!).render(<App />);
