# FileSystem：Finder 风格四视图文件浏览（#300）

> 上游参考：`extend-hq/ui@70fe70c6f1e1eee53954c6923f3d9f583557a57e`
> `apps/v4/components/extend/file-system.tsx`（5,382 行，MIT）。
> 组件入口：`@arcships/vue-ui` 的 `FileSystem`；模型入口：`file-system.ts`。
> 视觉证据：[file-system-parity-study](../testing/file-system-parity-study/README.md)；
> 树/预览决策：[file-system-tree-adr](../design/file-system-tree-adr.md)。

## 1. 默认界面

- 480px 高、12px 圆角、48px 工具栏、28px `aria-live` 状态条。
- 工具栏：前进/后退、当前文件夹标题、四个视图切换（icons/list/columns/
  gallery）、排序、筛选、搜索；760px 以下视图切换折叠为图标选择器，
  560px 以下搜索折叠为图标 + popover。
- **icons**：12px padding、`repeat(auto-fill,minmax(104px,1fr))`、4×12 gap、
  104×102 tile；文件夹使用上游蓝色渐变 SVG，文件使用白色文档卡 + 扩展名。
- **list**：Name / Date Modified / Size 表头，28px 行、文件夹 disclosure、
  祖先缩进；文件夹优先、名称自然排序。
- **columns**：240px 列，点击文件夹追加子列，选中文件显示详情面板。
- **gallery**：296×288 居中舞台、240px 信息栏、80px 底部缩略图条。
- 空 / 加载 / 错误状态替换内容区；搜索/筛选同时显示结果计数。

## 2. 数据模型

保留显式嵌套树（#179），新增缩略图/多页/时间字段：

```ts
type FileSystemView = "icons" | "list" | "columns" | "gallery"

interface FileSystemItem {
  id: string
  name: string
  kind: "folder" | "file"
  children?: FileSystemItem[]
  size?: number
  mime?: string
  thumbnailUrl?: string
  previewImageUrls?: string[]
  previewPageCount?: number
  previewAspectRatio?: number
  url?: string
  createdAt?: string
  updatedAt?: string
}
```

`formatFileSystemSize` 现在使用上游十进制单位（1000）：`999 bytes`、
`2.05 KB`、`1.31 MB`。

## 3. Host 契约

| Prop / emit | 说明 |
|---|---|
| `getFileUrl(item)` | 打开文件时惰性解析 presigned URL；抛错时 URL 为空 |
| `open-file` / `open-folder` | 与内置预览并行发出；宿主可记录/覆盖行为 |
| `#preview="{ item, url }"` | 文件对话框内容；宿主挂载 PDF/DOCX/PPTX/XLSX viewer |
| `items` / `currentFolderId` / `view` / `selectedId` | 受控或非受控 |
| `readOnly` / `loading` / `error` / `emptyMessage` | 宿主状态扩展；上游无对应 UI |

`FileSystemPage` 使用 `FileSystemPreviewHost.vue`：PDF 用 `PdfViewer`；DOCX/
PPTX 先 fetch 为 ArrayBuffer；XLSX 用 `useXlsxViewerController` + `XlsxViewer`。
`vue-ui` 不依赖四个 viewer 包，避免循环依赖。

## 4. 工具栏行为

- 排序：Name / Date Modified / Size，重复选择切换升降序。
- 筛选：File type / Date modified / Date created 三个上游分支；文件类型
  分支勾选扩展名，文件夹仅在包含匹配文件时保留。
- 搜索：名称子串过滤 + `{count} results`；`Ctrl/Cmd+F` 聚焦。
- 键盘：Arrow 键移动 roving selection，Home/End 到首尾，Enter/Space 打开；
  列表 disclosure 可展开/收起。

## 5. 上游没有的能力

在 pinned 源码中检索确认：**没有 rename、new folder/file、delete、drag/drop，
也没有调用 DocumentPreviewCard 的 hover preview card；gallery/columns 只有页码 pager**。这些不加入默认 UI，避免
制造与参考不同的控件；宿主写操作继续通过自己的工具栏/事件完成。

## 6. 与上游的差异

- 用等价 native Vue 树替代 `@pierre/trees@1.0.0-beta.4`（ADR）。
- icons/list/columns/gallery 默认态矩阵为 0.3–0.7% 桌面、0.7–1.5% 390；
  残余是文件类型图标 sprite、文字 AA 与部分 popover 碰撞。
- 四 viewer 通过 host slot 集成；默认 dialog 只显示文件卡。
- FileSystem 没有独立 L1 baseline（`file-system` surface 为 fixtures-only，
  pending #301）。

## 7. 测试

`tests/component/file-system.test.mjs` 14 例：索引/十进制大小、四视图渲染、
视图切换事件、选择/导航/历史、列表展开、columns 子列/详情、gallery 选择、
搜索无结果、筛选分支、排序方向、键盘 roving、空/加载/错误、`getFileUrl` +
四类 viewer slot 路由、native-tree 依赖守卫。
