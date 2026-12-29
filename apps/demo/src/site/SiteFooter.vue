<script setup lang="ts">
import { OfficeIcon } from "@arcships/vue-ui"
import { RELEASES_URL, REPO_URL, SITE_VERSION } from "./site-data"
import { useSiteLocale } from "./site-theme"

const { t } = useSiteLocale()
</script>

<template>
  <footer class="sf">
    <div class="site-frame sf-inner">
      <div class="sf-grid">
        <div class="sf-col">
          <h3>{{ t("使用文档", "Documentation") }}</h3>
          <router-link to="/docs/getting-started">{{ t("快速上手", "Getting Started") }}</router-link>
          <router-link to="/docs/scenarios-recipes">{{ t("常见场景与示例", "Scenarios & Recipes") }}</router-link>
          <router-link to="/docs/architecture">{{ t("整体架构", "Architecture") }}</router-link>
          <router-link to="/docs/docx">DOCX {{ t("文档", "Engine") }}</router-link>
          <router-link to="/docs/xlsx">XLSX {{ t("电子表格", "Spreadsheet") }}</router-link>
          <router-link to="/docs/pptx">PPTX {{ t("演示文稿", "Presentation") }}</router-link>
          <router-link to="/docs/pdf">PDF {{ t("文档", "PDFium") }}</router-link>
          <router-link to="/docs/ofd">OFD {{ t("版式与签章", "Electronic Seals") }}</router-link>
          <router-link to="/docs/rendering-operations">{{ t("渲染与编辑规范", "Rendering & Ops Spec") }}</router-link>
        </div>

        <div class="sf-col">
          <h3>{{ t("在线演示", "Live Demos") }}</h3>
          <router-link to="/agent-workspace">Agent Workspace</router-link>
          <router-link to="/docx-editor">DOCX Editor</router-link>
          <router-link to="/xlsx-editor">XLSX Editor</router-link>
          <router-link to="/pptx-editor">PPTX Editor</router-link>
          <router-link to="/pdf-editor">PDF Editor</router-link>
          <router-link to="/ofd-editor">OFD Editor</router-link>
          <router-link to="/demos">{{ t("全部 9 个演示", "All 9 Demos") }}</router-link>
        </div>

        <div class="sf-col">
          <h3>{{ t("API 与公开包", "API & Packages") }} · {{ SITE_VERSION }}</h3>
          <router-link to="/docs/api-components">Vue {{ t("组件 API", "Component API") }}</router-link>
          <router-link to="/docs/api-composables-runtime">Composables &amp; Runtime</router-link>
          <router-link to="/docs/api-agent-interaction">Agent &amp; {{ t("交互 API", "Interaction API") }}</router-link>
          <router-link to="/docs/api-ui-blocks">UI Blocks API</router-link>
          <router-link to="/docs/agent-tool-schema">Tool Schema {{ t("参考", "Reference") }}</router-link>
          <router-link to="/docs/packages">{{ t("12 个公开包", "12 Public Packages") }}</router-link>
        </div>

        <div class="sf-col">
          <h3>{{ t("社区与源码", "Community") }}</h3>
          <a :href="REPO_URL" target="_blank" rel="noopener noreferrer" class="sf-ext">
            <span>GitHub</span>
            <OfficeIcon name="arrow-up-right" :size="13" />
          </a>
          <a :href="RELEASES_URL" target="_blank" rel="noopener noreferrer" class="sf-ext">
            <span>Releases</span>
            <OfficeIcon name="arrow-up-right" :size="13" />
          </a>
          <router-link to="/docs/benchmarks">{{ t("开源 Benchmark", "Open Benchmarks") }}</router-link>
          <router-link to="/docs/changelog-migration">{{ t("更新日志", "Changelog") }}</router-link>
          <a :href="`${REPO_URL}/issues`" target="_blank" rel="noopener noreferrer" class="sf-ext">
            <span>Issues</span>
            <OfficeIcon name="arrow-up-right" :size="13" />
          </a>
          <a href="https://www.npmjs.com/org/arcships" target="_blank" rel="noopener noreferrer" class="sf-ext">
            <span>npm @arcships</span>
            <OfficeIcon name="arrow-up-right" :size="13" />
          </a>
        </div>
      </div>

      <div class="sf-bottom">
        <span class="sf-copy">© 2026 Arcships · Apache-2.0 License</span>
        <span class="sf-meta">{{ SITE_VERSION }} · Pure-Browser Office &amp; Agent Engine</span>
      </div>
    </div>
  </footer>
</template>

<style scoped>
.sf {
  border-top: 1px solid var(--site-grid-line);
  background: var(--site-bg);
}

.sf-inner {
  padding: 52px 40px 36px;
}

.sf-grid {
  display: grid;
  grid-template-columns: 1fr 1fr 1fr 1.2fr;
  gap: 32px 28px;
  padding-bottom: 40px;
  border-bottom: 1px solid var(--site-grid-line);
}

.sf-col {
  display: flex;
  flex-direction: column;
  gap: 10px;
}

.sf-col h3 {
  font-size: 11.5px;
  font-weight: 500;
  letter-spacing: 0.05em;
  text-transform: uppercase;
  color: var(--site-text-muted);
  margin: 0 0 4px;
}

.sf-col a {
  font-size: 13.5px;
  color: var(--site-text-prose);
  transition: color var(--dur-micro, 130ms) ease;
  width: fit-content;
}

.sf-col a:hover {
  color: var(--site-text);
}

.sf-ext {
  display: inline-flex;
  align-items: center;
  gap: 4px;
}

.sf-bottom {
  padding-top: 20px;
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 16px;
  flex-wrap: wrap;
}

.sf-copy {
  font-size: 12.5px;
  color: var(--site-text-muted);
}

.sf-meta {
  font-family: var(--site-font-mono);
  font-size: 11.5px;
  letter-spacing: 0.01em;
  color: var(--site-text-muted);
  opacity: 0.85;
}

@media (max-width: 900px) {
  .sf-grid {
    grid-template-columns: repeat(2, 1fr);
  }
}

@media (max-width: 560px) {
  .sf-inner {
    padding: 44px 20px 32px;
  }
  .sf-grid {
    grid-template-columns: 1fr;
    gap: 28px;
    padding-bottom: 36px;
  }
}
</style>
