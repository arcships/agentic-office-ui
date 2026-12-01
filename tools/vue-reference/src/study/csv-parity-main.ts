import "@fontsource-variable/geist";
import "@fontsource-variable/geist-mono";
import "@arcships/vue-ui/theme.css";
import "@arcships/vue-ui/style.css";
import "../../../../packages/vue-ui/src/styles/chrome.css";
import "../../../../packages/vue-ui/src/styles/csv.css";
import "../parity.css";
import "./csv-study.css";

import { createApp } from "vue";
import CsvParityStudy from "./CsvParityStudy.vue";

const theme = new URLSearchParams(window.location.search).get("theme") === "dark" ? "dark" : "light";
document.documentElement.dataset.officeTheme = theme;
document.documentElement.classList.toggle("dark", theme === "dark");
const container = document.getElementById("csv-study-root");
if (!container) throw new Error("#csv-study-root is missing");
createApp(CsvParityStudy).mount(container);
