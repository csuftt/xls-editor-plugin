# Lightweight XLS Editor

这是一个独立的 IntelliJ Platform 插件，用于阅读和简单编辑 `.xls`、`.xlsx` 工作簿。

## 能力

- 使用 Apache POI `WorkbookFactory` 读取和写入 `.xls`、`.xlsx`
- 固定浅色 WPS 风格工作区，不跟随 IDE 深色主题；Sheet 标签位于底部
- 工具栏右侧的全屏图标可在当前显示器的独立窗口查看或编辑工作簿；按 Esc 或 Alt+F4 返回，编辑中按 Esc 优先取消输入。切换窗口不会自动保存
- 底部 Sheet 栏固定单行显示，长名称自动截断并显示省略号；点击「…」查看全部工作表并跳转，点击「+」新建工作表，支持删除及撤销/重做
- 多 Sheet 工作表、单元格类型/显示值、公式栏、双击与 F2 编辑
- 公式栏移除冗余 fx 和展开按钮；显示内容会自动增高，最大 140px，超出后可滚动。Enter 提交，Esc 还原，Shift+Enter 换行
- 编辑公式栏后直接点击其他单元格、切换工作表或保存，会先提交到原单元格。Enter 提交，Esc 取消，Shift+Enter 换行
- 网格初始至少显示 100 行、26 列，接近边缘时按格式上限继续扩展。浏览空白区不会在文件里创建空单元格
- 点击行号/列标题选中整行/整列，Shift 正反向连续多选。整行整列范围支持右键批量插入或删除，插入数量默认是选区数量且可在菜单中调整。整批操作可一次撤销和重做
- 插入/删除行列后保留当前首屏单元格及像素偏移；其他 Sheet 的滚动位置单独保存并恢复
- 切回 IDE 或工作簿时检查源文件。有外部修改且本地没有修改时自动加载，有未保存内容时保留当前编辑并提示冲突
- 保留已测试范围内的列宽、行高、合并区域、字体/填充/对齐/边框、换行和数字/日期格式
- 支持自动筛选范围随行列插入/删除调整，并同步 XLSX 筛选条件列编号与 XLS 筛选按钮；筛选范围完全删除时清理筛选元数据
- 支持列宽与行高拖动、自适应、TSV 复制粘贴、撤销/重做及未保存状态
- 工具栏可对当前选中的单元格启用或取消自动换行；样式保留，整批操作可一次撤销和重做。行高和列宽仍可通过双击行号或列标题边界自适应
- 保存前检查外部修改；先同目录临时写入并校验，再尝试原子替换
- 检测到不支持的工作簿特性时转为只读并显示原因；文件系统只读时禁用编辑和保存

## 与官方 XLS Loader 的区别

JetBrains 官方 `grid-loader-xls` 是 Database Data Editor 的只读数据加载器，当前脚本固定使用 `getSheetAt(0)`，只能把第一张 sheet 转成数据行。它没有文件编辑器和工作簿回写接口。本插件注册独立 `FileEditorProvider`，因此维护完整工作簿对象和多个 sheet，并提供保存入口。

## 构建

需要 JDK 17 或更高版本。安装 Gradle 后执行：

```bash
gradle compileJava compileTestJava
gradle buildPlugin
```

本机验证使用 IntelliJ Platform 262（本机 IntelliJ IDEA 2026.1.1/JBR 25）编译；Java 源码目标为 17。插件当前版本为 `0.1.9`。平台路径可以通过 Gradle 属性覆盖：

```bash
gradle buildPlugin -PintellijPlatformPath=D:/JetBrains/pluginVerifier-ides/IC-2024.2
```

生成的插件 ZIP 位于 `build/distributions/`。在 IntelliJ 系列 IDE 中通过 Settings | Plugins | Install Plugin from Disk 安装。当前工程没有 Settings 搜索项，因此构建会跳过可选的 searchable options 生成任务。

本机 Windows 验证需要将 Gradle 构建目录指向 ASCII 路径（例如 `-PbuildDirPath=G:/xls-editor-build`），并将 `compilerJava` 指向 IntelliJ JBR 的 `javac.exe`；否则中文工程路径可能触发 IntelliJ 测试类加载器的 `ClassNotFoundException`。示例：

```bash
gradle test buildPlugin --no-daemon \
  -PbuildDirPath=G:/xls-editor-build \
  -PintellijPlatformPath="D:/Program Files/JetBrains/IntelliJ IDEA 2026.1.1" \
  -PcompilerJava="D:/Program Files/JetBrains/IntelliJ IDEA 2026.1.1/jbr/bin/javac.exe"
```

自动化使用临时文件和 Swing 组件测试编辑、切换、保存重开、行列变更与撤销。测试不要求安装插件。安装后的 IDEA 交互和 Excel/WPS 对照需另行验收。

## 使用限制

- 不支持 `.xlsm`、密码加密或损坏的文件。检测到受保护工作表等不适合安全编辑的特性时，整个工作簿只读
- 计算依赖 Apache POI。无法计算的函数优先展示文件缓存，缓存可能过时。没有可用缓存时会提示
- 工作簿在内存中处理，行列增删会为撤销保留操作前后的工作簿快照。大型文件连续执行结构调整可能需要较多内存
- 主动重新加载会丢弃未保存修改，插件会先询问。检测到外部修改时会阻止覆盖，不支持合并两份修改
- 自动筛选仅支持标准筛选元数据；包含排序状态、扩展信息或非标准 XLS 筛选按钮位置时仍会明确拒绝
