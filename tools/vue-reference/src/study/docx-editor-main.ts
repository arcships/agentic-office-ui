import "@fontsource-variable/geist";
import "@fontsource-variable/geist-mono";
import "@arcships/vue-ui/theme.css";
import "@arcships/vue-ui/style.css";
import "../parity.css";
import "../../../../packages/vue-ui/src/styles/chrome.css";
import "./xlsx-study.css";
import "./docx-study.css";

import { createApp } from "vue";

import DocxEditorChromeStudy from "./DocxEditorChromeStudy.vue";

const theme = new URLSearchParams(window.location.search).get("theme") === "dark" ? "dark" : "light";
document.documentElement.dataset.officeTheme = theme;

const container = document.getElementById("docx-study-root");
if (!container) throw new Error("#docx-study-root is missing");

createApp(DocxEditorChromeStudy).mount(container);
