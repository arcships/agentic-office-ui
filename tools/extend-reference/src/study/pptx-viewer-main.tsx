import "@fontsource-variable/geist";
import "@fontsource-variable/geist-mono";
import "../styles/parity.css";
import "./xlsx-study.css";
import "./pptx-study.css";

import { createRoot } from "react-dom/client";

import { PptxViewerStudy } from "./PptxViewerStudy";

const theme = new URLSearchParams(window.location.search).get("theme") === "dark" ? "dark" : "light";
document.documentElement.classList.toggle("dark", theme === "dark");
document.documentElement.style.colorScheme = theme;

const container = document.getElementById("pptx-study-root");
if (!container) throw new Error("#pptx-study-root is missing");
createRoot(container).render(<PptxViewerStudy />);
