import "@fontsource-variable/geist";
import "@fontsource-variable/geist-mono";
import "../styles/parity.css";
import "./xlsx-study.css";

import { createRoot } from "react-dom/client";

import { XlsxEditorStudy } from "./XlsxEditorStudy";

const theme = new URLSearchParams(window.location.search).get("theme") === "dark" ? "dark" : "light";
// Upstream dark mode is the `.dark` class variant (next-themes attribute="class").
document.documentElement.classList.toggle("dark", theme === "dark");
document.documentElement.style.colorScheme = theme;

const container = document.getElementById("xlsx-study-root");
if (!container) throw new Error("#xlsx-study-root is missing");

createRoot(container).render(<XlsxEditorStudy />);
