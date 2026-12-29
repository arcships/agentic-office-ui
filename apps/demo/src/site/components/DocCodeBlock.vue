<script setup lang="ts">
import { computed, onBeforeUnmount, ref } from "vue"
import { OfficeIcon } from "@arcships/vue-ui"
import type { FormatAccent } from "../docs/types"
import { useSiteLocale } from "../site-theme"

interface Token {
  kind: "plain" | "kw" | "str" | "com" | "num" | "tag" | "fn" | "punc"
  text: string
}

const props = withDefaults(
  defineProps<{
    code: string
    lang?: string
    title?: string
    accent?: FormatAccent
    bare?: boolean
  }>(),
  {
    lang: "ts",
    title: undefined,
    accent: "neutral",
    bare: false,
  },
)

const { t } = useSiteLocale()
const copied = ref(false)
let copyTimer: ReturnType<typeof setTimeout> | null = null

const KEYWORDS = new Set([
  "import",
  "export",
  "from",
  "const",
  "let",
  "var",
  "function",
  "async",
  "await",
  "return",
  "new",
  "if",
  "else",
  "for",
  "of",
  "in",
  "type",
  "interface",
  "true",
  "false",
  "null",
  "undefined",
  "as",
  "default",
  "satisfies",
  "readonly",
  "boolean",
  "string",
  "number",
  "unknown",
  "void",
])

function tokenizeLine(line: string, lang: string): Token[] {
  const tokens: Token[] = []
  let i = 0
  const n = line.length
  const isMarkup = lang === "vue" || lang === "html" || lang === "xml"
  const isBash = lang === "bash" || lang === "sh" || lang === "shell"

  while (i < n) {
    const ch = line[i]!
    const next = line[i + 1]

    // Comments
    if ((ch === "/" && next === "/") || (isBash && ch === "#" && (i === 0 || /\s/.test(line[i - 1] ?? "")))) {
      tokens.push({ kind: "com", text: line.slice(i) })
      break
    }
    if (isMarkup && line.startsWith("<!--", i)) {
      const end = line.indexOf("-->", i + 4)
      const sliceEnd = end === -1 ? n : end + 3
      tokens.push({ kind: "com", text: line.slice(i, sliceEnd) })
      i = sliceEnd
      continue
    }

    // Strings
    if (ch === '"' || ch === "'" || ch === "`") {
      let j = i + 1
      while (j < n) {
        if (line[j] === "\\") {
          j += 2
          continue
        }
        if (line[j] === ch) {
          j++
          break
        }
        j++
      }
      tokens.push({ kind: "str", text: line.slice(i, j) })
      i = j
      continue
    }

    // Vue/HTML tags
    if (isMarkup && ch === "<" && (next === "/" || /[A-Za-z]/.test(next ?? ""))) {
      let j = i + 1
      if (line[j] === "/") j++
      const nameStart = j
      while (j < n && /[A-Za-z0-9_-]/.test(line[j]!)) j++
      tokens.push({ kind: "punc", text: line.slice(i, nameStart) })
      tokens.push({ kind: "tag", text: line.slice(nameStart, j) })
      i = j
      continue
    }

    // Numbers
    if (/[0-9]/.test(ch) && (i === 0 || !/[A-Za-z0-9_$]/.test(line[i - 1] ?? ""))) {
      let j = i + 1
      while (j < n && /[0-9._]/.test(line[j]!)) j++
      tokens.push({ kind: "num", text: line.slice(i, j) })
      i = j
      continue
    }

    // Identifiers & keywords
    if (/[A-Za-z_$]/.test(ch)) {
      let j = i + 1
      while (j < n && /[A-Za-z0-9_$-]/.test(line[j]!)) {
        if (line[j] === "-" && !isMarkup && !isBash) break
        j++
      }
      const word = line.slice(i, j)
      if (KEYWORDS.has(word)) {
        tokens.push({ kind: "kw", text: word })
      } else if (line[j] === "(") {
        tokens.push({ kind: "fn", text: word })
      } else if (isBash && i === 0) {
        tokens.push({ kind: "kw", text: word })
      } else {
        tokens.push({ kind: "plain", text: word })
      }
      i = j
      continue
    }

    // Punctuation
    if (/[{}()[\].,:;=<>/|&!?+-]/.test(ch)) {
      tokens.push({ kind: "punc", text: ch })
      i++
      continue
    }

    // Plain whitespace/other
    let j = i + 1
    while (j < n && !/[A-Za-z0-9_$"'`<{()[\].,:;=/|&!?+-]/.test(line[j]!)) j++
    tokens.push({ kind: "plain", text: line.slice(i, j) })
    i = j
  }

  return tokens
}

const lines = computed(() =>
  props.code
    .replace(/\r\n/g, "\n")
    .trimEnd()
    .split("\n")
    .map((line) => tokenizeLine(line, (props.lang || "ts").toLowerCase())),
)

const displayLang = computed(() => props.lang?.toLowerCase() || "ts")

async function copyCode() {
  try {
    await navigator.clipboard.writeText(props.code.trimEnd())
  } catch {
    const area = document.createElement("textarea")
    area.value = props.code.trimEnd()
    area.setAttribute("readonly", "")
    area.style.position = "fixed"
    area.style.opacity = "0"
    document.body.appendChild(area)
    area.select()
    document.execCommand("copy")
    document.body.removeChild(area)
  }
  copied.value = true
  if (copyTimer) clearTimeout(copyTimer)
  copyTimer = setTimeout(() => {
    copied.value = false
  }, 1800)
}

onBeforeUnmount(() => {
  if (copyTimer) clearTimeout(copyTimer)
})
</script>

<template>
  <div :class="['dcb', `fmt-accent-${accent}`, { 'is-bare': bare }]">
    <div class="dcb-header">
      <div class="dcb-header-left">
        <span v-if="title" class="dcb-title">{{ title }}</span>
        <span v-else class="dcb-lang">{{ displayLang }}</span>
      </div>
      <div class="dcb-header-right">
        <span v-if="title" class="dcb-lang">{{ displayLang }}</span>
        <button
          type="button"
          class="dcb-copy"
          :aria-label="copied ? t('已复制', 'Copied') : t('复制代码', 'Copy code')"
          :title="copied ? t('已复制', 'Copied') : t('复制代码', 'Copy code')"
          @click="copyCode"
        >
          <Transition name="site-icon-pop" mode="out-in">
            <OfficeIcon :key="copied ? 'check' : 'copy'" :name="copied ? 'check' : 'copy'" :size="14" />
          </Transition>
        </button>
      </div>
    </div>
    <div class="dcb-body">
      <pre class="dcb-pre"><code><template v-for="(tokens, idx) in lines" :key="idx"><span class="dcb-line"><template v-for="(tok, tIdx) in tokens" :key="tIdx"><span v-if="tok.kind !== 'plain'" :class="`tok-${tok.kind}`">{{ tok.text }}</span><template v-else>{{ tok.text }}</template></template></span>
</template></code></pre>
    </div>
  </div>
</template>

<style scoped>
.dcb {
  border: 1px solid var(--site-grid-line);
  border-radius: var(--site-radius-md);
  background: var(--site-code-bg);
  overflow: hidden;
  width: 100%;
  min-width: 0;
}

.dcb.is-bare {
  border: 0;
  border-radius: 0;
  background: transparent;
}

.dcb.is-bare .dcb-header {
  padding: 0 0 10px;
  min-height: 30px;
  border-bottom: 1px solid var(--site-grid-line);
}

.dcb.is-bare .dcb-body {
  padding: 18px 0 6px;
}

.dcb-header {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  min-height: 36px;
  padding: 0 12px 0 16px;
  border-bottom: 1px solid var(--site-grid-line);
}

.dcb-header-left {
  display: flex;
  align-items: center;
  gap: 8px;
  min-width: 0;
}

.dcb-header-right {
  display: flex;
  align-items: center;
  gap: 8px;
  flex-shrink: 0;
}

.dcb-title {
  font-family: var(--site-font-mono);
  font-size: 12px;
  font-weight: 500;
  color: var(--site-text-secondary);
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
}

.dcb-lang {
  font-family: var(--site-font-mono);
  font-size: 11px;
  color: var(--site-text-muted);
  user-select: none;
}

.dcb-copy {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 26px;
  height: 26px;
  border-radius: 6px;
  border: 0;
  background: transparent;
  color: var(--site-text-muted);
  transition: color 140ms ease, background-color 140ms ease;
  flex-shrink: 0;
}

.dcb-copy:hover {
  color: var(--site-text);
  background: var(--site-chip-bg);
}

.dcb-body {
  overflow-x: auto;
  padding: 16px 18px;
}

.dcb-pre {
  margin: 0;
  font-family: var(--site-font-mono);
  font-size: 13px;
  line-height: 1.75;
  color: var(--site-text-prose);
  tab-size: 2;
}

.dcb-line {
  display: inline;
}

.tok-kw {
  color: var(--fmt-docx);
  font-weight: 450;
}

.tok-str {
  color: var(--fmt-xlsx);
  opacity: 0.92;
}

.tok-tag {
  color: var(--fmt-docx);
  font-weight: 500;
}

.tok-fn {
  color: var(--site-text);
}

.tok-num {
  color: color-mix(in srgb, var(--fmt-pptx) 62%, var(--site-text));
}

.tok-com {
  color: var(--site-text-muted);
  font-style: italic;
}

.tok-punc {
  color: var(--site-syntax-punc);
}
</style>
