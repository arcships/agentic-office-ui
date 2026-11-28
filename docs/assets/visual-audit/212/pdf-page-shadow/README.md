# PDF page drop shadow — L3 audit evidence

- Case: `/pdf-viewer`, 1440x900 light + 390x844 light.
- A = subject (the product), B = reference (the pinned upstream route).
- The subject has `--pdf-page-shadow: 0 3px 14px rgb(0 0 0 / 20%)`; the upstream page edge is flat with only a 1–2px hairline.
- Measured at 1440 light y=300: subject edge `229 → 252` over ~16px; reference `248, 251, 252` over 2px.
- Full audit report: `#212` tracking issue.
