# Word Report Skill

面向技术报告的可移植 Word 生成 Skill。内置最终确认的中文模板，不依赖机器固定路径，不需要 Windows Word COM，也不需要联网服务。

**当前版本为 0.2.0。** 查阅 [测试记录](TEST-RESULTS.md) 和 [GitHub Actions](https://github.com/defini4e/word-report/actions) 查看测试范围与结果。

## 安装

在 [GitHub Releases](https://github.com/defini4e/word-report/releases) 下载版本对应的 ZIP，解压完整的 `word-report/` 文件夹。Codex 用户级安装目录为 `~/.agents/skills/`，项目级目录为 `.agents/skills/`。选择一处安装，保留完整目录结构。新建会话后使用：

> 使用 word-report Skill 生成技术报告，并完成格式与交叉引用检查。

需要 Python 3.10+。建议使用已有的独立 Python 环境或 venv，在 Skill 根目录执行：

```powershell
python -m pip install -r requirements.txt
python scripts/generate.py examples/report.json example.docx
python scripts/validate.py example.docx examples/report.json
python -m unittest discover -s tests -v
```

Linux/macOS 如只有 `python3`，统一换成 `python3`。所有路径可包含中文及空格，命令中带空格路径应加引号。生成器不会覆盖已有文件。

## 设计原则

- 模板负责格式。中文宋体、西文 Times New Roman，不加粗；正文小四、首行缩进2字符、1.25倍行距，表格五号居中单倍行距、白底三线表。一级章标题段前留一行（15 磅），不插空段；二、三级标题不加空。
- AI 只负责内容和对象 ID。固定生成脚本将结构化内容转换为 Word；参考文献、图、表、公式、章节均使用原生交叉引用域；文献引用为上标，文献按首次引用排序。
- 独立校验脚本读取生成的文件，检查模板样式、编号、真实引用域、书签、上标、缓存值、内容顺序及文本。输入错误或验收失败即停止交付。
- 允许替换兼容模板。复制默认模板后调整已有样式，保留样式 ID 和编号关系；使用 `--template 路径` 调用。不能直接套用任意不兼容模板。

输入格式见 [输入规范](references/input.md)，完整示例见 `examples/report.json`。保留 JSON 与图片即可重新生成。示例引用是明确标注的虚构条目，图片使用模拟数据。

## 持续迭代

保留每版 JSON 与图片资源。局部意见由 Agent 理解并定位章节，使用 `scripts/revise.py inspect` 获取目录索引与目标章节、`apply` 提交小范围补丁，不重写完整报告。详见 [增量修改规范](references/revision.md)。程序会检查源文件版本、限制修改范围、保护未修改块并重新计算全篇引用编号。目录仅收录一、二级标题，二级目录编号缩进0.5 cm；正文仍保留三级标题。同一位置连续文献引用按最终编号升序排列，手工在 Word 重排文献后须重新生成才能保证引用组的顺序。

## 使用限制

`PASS_STRUCTURE` 不代表 Microsoft Word 实际排版验收完成。打开 Word 后选择全文，F9 更新域，选择更新整个目录；必要时重复一次，再保存。无排版引擎时目录只显示更新提示，不伪造页码。实际字体依赖系统已安装字体，Word 原生复杂公式可能发生数学字体替换。校验器仅支持程序刚生成的文档，不验证任意手工改动后的 DOCX。暂不支持任意旧文档格式修复、完整 Markdown/LaTeX 导入、任意模板自动映射、复杂表格与分节。程序不联网核实文献，也不自动识别不同 ID 的重复文献。

## 许可证

项目与随附模板采用 [MIT 许可证](LICENSE)。字体由本机系统提供。桌面 Word 验收范围与 LibreOffice 已知目录排版问题见 [测试记录](TEST-RESULTS.md)。
