import "@fontsource-variable/geist";
import "@fontsource-variable/geist-mono";
import "@arcships/vue-ui/theme.css";
import "@arcships/vue-ui/style.css";
import "../../../../packages/vue-ui/src/styles/chrome.css";
import "./study.css";

import { createApp } from "vue";

import SelectStudy from "./SelectStudy.vue";

// `--office-*` tokens live under [data-office-theme]; a portalled popup keeps
// them only when the attribute is on <html>.
const theme =
  new URLSearchParams(window.location.search).get("theme") === "dark"
    ? "dark"
    : "light";
document.documentElement.dataset.officeTheme = theme;

const container = document.getElementById("select-study-root");
if (!container) throw new Error("#select-study-root is missing");

createApp(SelectStudy).mount(container);
