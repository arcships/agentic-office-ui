// Pinned @pierre/diffs renderer for the SchemaBuilder JSON tab (#299).
import type { Root } from "react-dom/client"

export interface SchemaJsonHandle {
  update(contents: string, theme: "light" | "dark"): void
  destroy(): void
}

export async function mountSchemaJson(
  container: HTMLElement,
  contents: string,
  theme: "light" | "dark",
): Promise<SchemaJsonHandle> {
  const [React, ReactDom, diffs] = await Promise.all([
    import("react"),
    import("react-dom/client"),
    import("@pierre/diffs/react"),
  ])
  const root: Root = ReactDom.createRoot(container)
  const render = (nextContents: string, nextTheme: "light" | "dark") => {
    const file = {
      name: "schema.json",
      contents: nextContents,
      lang: "json" as const,
      cacheKey: nextContents,
    }
    root.render(
      React.createElement(diffs.File as never, {
        className: "sb-json-file",
        file,
        metrics: {
          hunkLineCount: 50,
          lineHeight: 12.8 * 1.625,
          diffHeaderHeight: 44,
          spacing: 8,
          paddingTop: 0,
          paddingBottom: 8,
        },
        style: {
          "--diffs-light-bg": "var(--office-code)",
          "--diffs-dark-bg": "var(--office-code)",
          "--diffs-light": "var(--office-code-foreground)",
          "--diffs-dark": "var(--office-code-foreground)",
          "--diffs-bg-context-override": "var(--office-code)",
          "--diffs-bg-context-gutter-override": "var(--office-code)",
          "--diffs-bg-buffer-override": "var(--office-code)",
          "--diffs-fg-number-override": "var(--office-muted-foreground)",
          "--diffs-font-size": "0.8rem",
          "--diffs-line-height": "1.625",
        },
        options: {
          disableFileHeader: true,
          overflow: "scroll",
          themeType: nextTheme,
          theme: {
            light: "pierre-light-soft",
            dark: "pierre-dark-soft",
          },
        },
      } as never),
    )
  }
  render(contents, theme)
  return {
    update(nextContents, nextTheme) {
      render(nextContents, nextTheme)
    },
    destroy() {
      root.unmount()
    },
  }
}
