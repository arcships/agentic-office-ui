import "@fontsource-variable/geist";
import "@fontsource-variable/geist-mono";
import "@arcships/vue-ui/theme.css";
import "@arcships/vue-ui/style.css";
import "../parity.css";
import "../../../../packages/vue-ui/src/styles/chrome.css";
import "../../../../packages/vue-pptx/src/style.css";
import "./xlsx-study.css";
import "./pptx-study.css";

import { createApp } from "vue";
import PptxViewerStudy from "./PptxViewerStudy.vue";

const theme = new URLSearchParams(window.location.search).get("theme") === "dark" ? "dark" : "light";
document.documentElement.dataset.officeTheme = theme;
const container = document.getElementById("pptx-study-root");
if (!container) throw new Error("#pptx-study-root is missing");
createApp(PptxViewerStudy).mount(container);
