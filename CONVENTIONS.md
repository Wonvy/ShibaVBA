# ShibaVBA 开发与维护规范

本文档定义 ShibaVBA 仓库的多语言目录组织、元数据格式、VBA 编码风格及提交规范，适用于所有新增与修改的 `.vba` 脚本。

## 1. 目录与文件命名规范

### 1.1 多语言目录结构
- 仓库顶层按 BCP-47 语言目录划分：`zh-CN/`（简体中文）与 `en-US/`（英文），**不在根目录散放 `.vba` 文件**。
- 每个语言目录下按 `两位编号_功能分类` 组织，中英文分类编号一一对应：

| 编号 | `zh-CN/` | `en-US/` |
| --- | --- | --- |
| 01 | `01_对齐与分布` | `01_Align_and_Distribute` |
| 02 | `02_选择与图层` | `02_Selection_and_Layers` |
| 03 | `03_组合与布尔` | `03_Group_and_Boolean` |
| 04 | `04_形状与顶点` | `04_Shapes_and_Vertices` |
| 05 | `05_文字与排版` | `05_Text_and_Typography` |
| 06 | `06_字体` | `06_Fonts` |
| 07 | `07_图片` | `07_Images` |
| 08 | `08_样式与颜色` | `08_Styles_and_Colors` |
| 09 | `09_随机分布` | `09_Random_Distribution` |
| 10 | `10_标注工具` | `10_Annotations` |
| 11 | `11_动画` | `11_Animation` |
| 12 | `12_幻灯片与导出` | `12_Slides_and_Export` |

### 1.2 文件命名与格式
- **文件名**：使用简洁功能名 + `.vba` 扩展名（中文目录用中文，英文目录用英文），**与顶部 `'@name` 保持一致**。
- **避免括号备注**：风险提示（如“会丢失动画”）不要写在文件名中，应写入 `'@desc` 并在执行前通过 `MsgBox` 确认。
- **编码与换行**：统一使用 **UTF-8 with BOM** + **CRLF** 换行 + **4 空格缩进** + 文件末尾保留空行。

---

## 2. 文件头元数据规范

每个脚本必须在**文件最顶部（第 1 行起）**声明标准注释元数据：

```vba
'@id align-middle-vertical
'@name 垂直居中
'@desc 一句话说明功能与修饰键用法，如：【单击】... 【Shift+单击】...
'@author 作者名
'@icon mso:Office内置图标ID
'@version 1.0.0
```

- **`'@id`（推荐）**：同一功能的中英文脚本建议使用相同的英文 kebab-case ID（如 `align-middle-vertical`），便于 ShibaPPT 跨语言识别与同步账本匹配。
- **`'@name` / `'@desc` / `'@author` / `'@icon`（必填）**：用于 ShibaPPT 云端清单与脚本编辑器展示。
- 涉及破坏性或不可逆操作（删除幻灯片、清空动画、拆组重建等），必须在 `'@desc` 中以 `【注意】...`（英文 `[Note] ...`）标明。
- 若包含图标缩略图（`'@thumb` / `'@thumb+`），统一放在文件**最底部**，不得夹杂在代码中。

---

## 3. VBA 编码规范

### 3.1 模块声明
- **强制 `Option Explicit`**：所有脚本顶部必须声明 `Option Explicit`；若依赖 0 基数组，紧随其后声明 `Option Base 0`。
- **32/64 位 Office 兼容**：所有 Win32 API 声明必须使用 `#If VBA7 Then` + `PtrSafe` 条件编译：

```vba
#If VBA7 Then
    Private Declare PtrSafe Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
#Else
    Private Declare Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
#End If
```

### 3.2 过程可见性与命名
- **单入口原则**：新增脚本每个 `.vba` 文件仅暴露 **1 个无参 `Public Sub`** 作为入口，其余辅助 `Sub` / `Function` / `Const` / `Type` 一律显式声明 `Private`。
- **显式类型**：所有变量、参数和函数返回值均应显式声明类型，避免隐式 `Variant`。

---

## 4. 安全、撤销与错误处理规范

修改演示文稿的入口过程推荐遵循以下骨架：

```vba
Public Sub Run_Example()
    On Error GoTo ErrHandler

    ' 1. 环境与选区校验
    If Application.Presentations.Count = 0 Or ActiveWindow Is Nothing Then Exit Sub
    If ActiveWindow.Selection.Type < ppSelectionShapes Then
        MsgBox "请先选择至少一个图形。", vbInformation, "提示"
        Exit Sub
    End If

    ' 2. 开启单步撤销点（支持一次 Ctrl+Z 完整撤销）
    Application.StartNewUndoEntry

    ' 3. 业务逻辑
    ...

    Exit Sub
ErrHandler:
    WriteLog "Run_Example", Err.Number, Err.Description
    MsgBox "执行失败（" & Err.Number & "）：" & Err.Description, vbExclamation, "错误"
End Sub
```

### 4.1 关键约束
- **单步撤销**：所有修改页面/形状的脚本应在修改前调用 `Application.StartNewUndoEntry`。
- **局部容错配对**：`On Error Resume Next` 仅允许包裹最小必要语句块，且必须紧跟 `On Error GoTo 0`（或恢复 `On Error GoTo ErrHandler`）。
- **错误日志回退**：`WriteLog` 在未显式传入 `ErrNumber` 时应自动读取当前 `Err.Number` 与 `Err.Description`，禁止静默吞错。
- **破坏性确认**：删除页面、清空动画、不可逆重建组合等操作，执行前必须使用 `MsgBox(..., vbYesNo + vbQuestion)` 二次确认。

---

## 5. 自动化检查与 Git 提交规范

### 5.1 提交前校验
运行以下命令检查全仓库脚本合规性：

```powershell
pwsh -File scripts/lint-vba.ps1
```

### 5.2 Commit Message（Conventional Commits）
- `feat(zh-CN/图层): 新增版式图层批量重命名脚本`
- `feat(en-US/align): add Align Middle Vertical script`
- `fix(zh-CN/对齐): 修复 WriteLog 未记录错误码的问题`
- `docs: 更新 README 与多语言规范`
