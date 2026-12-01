# 大创原版 Word Skill

**v1.0.0：保留原 Word 母版，由 agent 填写、Microsoft Word 原生导出。** 适合实验室成员共用同一份大创申报书格式。

[下载 Skill 安装包](https://github.com/zzy825983-web/dachuang-word-kit/releases/download/v1.0.0/dachuang-word-v1.0.0.zip) · [完整项目包](https://github.com/zzy825983-web/dachuang-word-kit/releases/download/v1.0.0/dachuang-word-kit-v1.0.0.zip) · [版本发布页](https://github.com/zzy825983-web/dachuang-word-kit/releases/tag/v1.0.0)

母版沿用原件的纸型、字体、段落、表格边框、列宽、合并单元格和两层预算表头；恢复了负责人科研经历、导师科研课题、导师支持情况三栏。母版已去除旧项目姓名、电话、学号、正文、图片和个人元数据。历史原件只在本地用于核对，不随包分享。

原件实际使用 Letter，本版原样保留；填写说明的 A4 字样也未擅改。新项目须以当年学校要求为准，如需变更母版另行验证。

## 看效果

- [原版样式示例 PDF](examples/demo/示例申报书.pdf)
- [可编辑 Word 示例](examples/demo/示例申报书.docx)
- [验证记录](VALIDATION.md)

人物与项目内容均为虚构。短示例只演示版式、图片、表格和公式，不是满足实际篇幅的申报范文。新增内容会由 Word 自然换行、增高和续页，不能让不同内容拥有原件同一页数。

## 安装与分享

**直接把 `dachuang-word-v1.0.0.zip` 发给成员即可。** 解压后将完整 `dachuang-word` 文件夹放入技能目录，不能只复制 SKILL.md。

| 工具 | 项目级位置 | 用户级位置 | 调用 |
| --- | --- | --- | --- |
| Codex | `.agents/skills/dachuang-word` | `~/.agents/skills/dachuang-word` | `$dachuang-word` |
| Claude Code | `.claude/skills/dachuang-word` | `~/.claude/skills/dachuang-word` | `/dachuang-word` |

部分旧 Codex 客户端使用 `~/.codex/skills`，按客户端支持的目录安装，不在多个位置重复安装。此工作流为普通 SKILL.md 与独立工具，不依赖某个模型的私有接口。

需要示例、源码与完整说明时，下载 `dachuang-word-kit-v1.0.0.zip`。给其他成员分享 [GitHub 仓库](https://github.com/zzy825983-web/dachuang-word-kit) 或 [Release 下载页](https://github.com/zzy825983-web/dachuang-word-kit/releases/tag/v1.0.0) 即可，也可以直接发送 ZIP。安装包和完整项目包的 SHA-256 校验值见同一 Release 的 `SHA256SUMS.txt`。历史原件不属于仓库内容，维护时不要上传上一级目录。

## 使用

环境：Python 3.10+、Windows PowerShell、桌面 Microsoft Word，及原件字体（宋体、黑体、仿宋、Times New Roman、等线）。无需 LaTeX、无需 pip。最终导出需安装 Word 的 Windows；其他系统可填写和检查数据。

```text
python skills/dachuang-word/scripts/project.py init 我的申报书
python 我的申报书/project.py check 我的申报书
python 我的申报书/project.py build 我的申报书
python 我的申报书/project.py check 我的申报书 --final
```

新建后由 agent 按 [写法与篇幅](skills/dachuang-word/references/writing-guide.md) 填 `project.json` 和七个 `sections/*.json`，图片放在 figures，真实文献放 references.json。数据结构见 [接口说明](skills/dachuang-word/references/data.md)。缺失资料标“待补充”，没有相关科研经历时如实填写，不编造。

输出：`build/申报书.docx` 和 `build/申报书.pdf`。导出日志在 `build/export.log`，引擎与页数在 `build/word-report.json`。独立项目包含母版与全部工具，可直接搬迁。不要直接改 template 母版；工具会检查 hash 和几何签名。原件与母版的八个表格、单元格及分节参数已经核对；生成后仍须逐页审阅完整 PDF。

Word 不存在、字体不足或导出错误时会停止，不静默切换渲染器。Word 首次启动可能需要用户完成本机许可或初始化；完成后再运行。不要把“自动检查通过”当作内容真实性或版面审阅已经完成。

## 维护

运行 `python -m unittest discover -s tests -v`。设置 `DAC_TEST_WORD=1` 可执行原生 Word 集成测试；PDF 几何回归需维护环境安装 pdfplumber。普通使用不需要它。

发布前用完整虚构示例导出、逐页检查并核对框线，复制最终 DOCX/PDF 到 examples/demo，更新 VALIDATION.md，再运行 `python tools/package_release.py`，获得两个 ZIP 及 SHA256SUMS.txt。

代码与新文档采用 MIT；源表单及第三方字体保留其原有权属，包内不捆绑商业字体或 Microsoft Word。母版来源和结构签名记录在 manifest.json。
