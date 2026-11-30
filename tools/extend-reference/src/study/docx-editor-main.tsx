import "@fontsource-variable/geist";
import "@fontsource-variable/geist-mono";
import "../styles/parity.css";
import "./xlsx-study.css";
import "./docx-study.css";

import { createRoot } from "react-dom/client";

import { DocxEditorStudy } from "./DocxEditorStudy";

const theme = new URLSearchParams(window.location.search).get("theme") === "dark" ? "dark" : "light";
document.documentElement.classList.toggle("dark", theme === "dark");
document.documentElement.style.colorScheme = theme;

const container = document.getElementById("docx-study-root");
if (!container) throw new Error("#docx-study-root is missing");

createRoot(container).render(<DocxEditorStudy />);
