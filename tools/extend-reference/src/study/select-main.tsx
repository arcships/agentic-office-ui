import "@fontsource-variable/geist";
import "@fontsource-variable/geist-mono";
import "../styles/parity.css";
import "./study.css";

import { createRoot } from "react-dom/client";

import { SelectStudy } from "./SelectStudy";

const theme = new URLSearchParams(window.location.search).get("theme") === "dark" ? "dark" : "light";
// Upstream dark mode is the `.dark` class variant (next-themes attribute="class"),
// applied on <html> exactly like the docs site. Portalled popups inherit it.
document.documentElement.classList.toggle("dark", theme === "dark");
document.documentElement.style.colorScheme = theme;

const container = document.getElementById("select-study-root");
if (!container) throw new Error("#select-study-root is missing");

createRoot(container).render(<SelectStudy />);
