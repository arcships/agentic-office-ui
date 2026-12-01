import "@fontsource-variable/geist";
import "@fontsource-variable/geist-mono";
import "../styles/parity.css";
import "./csv-study.css";

import { createRoot } from "react-dom/client";
import { CsvParityStudy } from "./CsvParityStudy";

const theme = new URLSearchParams(window.location.search).get("theme") === "dark" ? "dark" : "light";
document.documentElement.classList.toggle("dark", theme === "dark");
document.documentElement.style.colorScheme = theme;
const container = document.getElementById("csv-study-root");
if (!container) throw new Error("#csv-study-root is missing");
createRoot(container).render(<CsvParityStudy />);
