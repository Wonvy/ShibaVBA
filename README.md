# ShibaVBA

ShibaPPT 官方 PowerPoint VBA 效率脚本库，按 **语言（`zh-CN` / `en-US`）→ 两位编号功能分类** 组织，直接对接 ShibaPPT 云端脚本库（Cloudflare R2 + GitHub 双源回退）。

## 目录结构

```text
ShibaVBA/
├── zh-CN/                  # 简体中文官方脚本库（193 个 .vba）
│   ├── 01_对齐与分布/
│   ├── ...
│   └── 12_幻灯片与导出/
├── en-US/                  # 英文官方脚本库（193 个 .vba）
│   ├── 01_Align_and_Distribute/
│   ├── ...
│   └── 12_Slides_and_Export/
├── scripts/
│   └── lint-vba.ps1        # 全仓库合规性检查脚本
├── CONVENTIONS.md          # 开发与维护规范
└── README.md
```

### 分类对照表

| 编号 | 中文目录 (`zh-CN/`) | 英文目录 (`en-US/`) | 中文脚本数 |
| --- | --- | --- | ---: |
| 01 | `01_对齐与分布` | `01_Align_and_Distribute` | 17 |
| 02 | `02_选择与图层` | `02_Selection_and_Layers` | 24 |
| 03 | `03_组合与布尔` | `03_Group_and_Boolean` | 12 |
| 04 | `04_形状与顶点` | `04_Shapes_and_Vertices` | 17 |
| 05 | `05_文字与排版` | `05_Text_and_Typography` | 34 |
| 06 | `06_字体` | `06_Fonts` | 6 |
| 07 | `07_图片` | `07_Images` | 9 |
| 08 | `08_样式与颜色` | `08_Styles_and_Colors` | 28 |
| 09 | `09_随机分布` | `09_Random_Distribution` | 12 |
| 10 | `10_标注工具` | `10_Annotations` | 14 |
| 11 | `11_动画` | `11_Animation` | 2 |
| 12 | `12_幻灯片与导出` | `12_Slides_and_Export` | 18 |

## 与 ShibaPPT 对接

- **在线订阅**：ShibaPPT 会根据当前界面语言自动对接对应语言源：
  - 中文：`https://dl.shibappt.com/vba/zh-CN/catalog.json`（兼容旧版 `https://dl.shibappt.com/vba/catalog.json`），R2 不可用时自动回退 GitHub `Wonvy/ShibaVBA` 的 `zh-CN` 目录。
  - 英文：`https://dl.shibappt.com/vba/en-US/catalog.json`，R2 不可用时自动回退 GitHub `Wonvy/ShibaVBA` 的 `en-US` 目录。
- **发布清单到 R2**（在 `shibappt` 仓库执行）：
  ```powershell
  # 仅发布中文（同时写入兼容的 vba/catalog.json）
  pwsh -File scripts/publish-vba-catalog.ps1 -SourceDir "D:\Code\ShibaVBA" -Locale zh-CN -WriteCatalogToSource

  # 同时发布中英文全部语言
  pwsh -File scripts/publish-vba-catalog.ps1 -SourceDir "D:\Code\ShibaVBA" -Locale all -WriteCatalogToSource
  ```

## 规范与校验

提交或新增脚本前请阅读 [CONVENTIONS.md](CONVENTIONS.md)，并运行仓库自带的合规检查脚本：

```powershell
pwsh -File scripts/lint-vba.ps1
```
