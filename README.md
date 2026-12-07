# 学术模式

DeepSeek Harness 的本地学术预设。学生从已有题目或专业方向开始，在当前工作区保存论文，一节一节写作并确认。插件沿用会话选择的模型。软件包不包含模型密钥。

## 安装与使用

兼容基线为支持插件包和自定义 Agent 预设的 Harness 0.2.2-rc.5。

- **桌面版**在「插件 → 添加插件」输入 `dsh-xueshu-academic@0.1.4`，或选择本机的 `.tgz`。使用支持国内 npm 镜像的社区市场时，开启「国内镜像」后按包名搜索。
- **Web 版**可在命令行安装。以下命令单次使用国内 npm 镜像。

```powershell
dsh plugin --profile web add dsh-xueshu-academic@0.1.4 --registry=https://registry.npmmirror.com
```

也可在桌面版的「添加插件」粘贴 GitHub 发行版的 `.tgz` 下载地址。[GitHub 发行版](https://github.com/LZL123971/dsh-xueshu-academic/releases)

启用包后，在新建会话时选择 **学术模式**，工作目录选允许保存论文的目录。可沿用自己的 Flash 模型连接和推理设置。原有下一条消息预测插件仍可提供 Tab 建议。Tab 填入草稿后，按回车才发出消息。

1. 从「我想做金融本科论文，帮我找几个可行选题」开始，或直接发已有题目。
2. 发送「确认题目：实际题名」。工具在工作区的 `学术论文` 目录建立 Word 和写作记录。看过提纲后发送「确认提纲」。
3. 发送「写 1.1 研究背景 600 字」，把编号改成自己提纲里的编号。阅读预览，发送「采纳 1.1」后程序才写 Word。
4. 修改已保存的小节时，先请求写新版，再按节号采纳。离开会话后，可以在使用同一目录的学术会话中继续。

目前提纲调整在采纳正文前进行。采用学校 Word 底稿时，在要插入论文的地方留一个独立的 `{{正文}}` 段落，可以另留 `{{题目}}`。程序沿用底稿的字号、样式和页面定义。复杂模板的目录、分页和页眉页脚在交稿前用 Word 或 WPS 检查。通用排版可在已保存论文上发送「生成通用排版副本」，使用 PATH 中的 Python 调用第三方排版脚本。它生成独立文件，供比较和交稿。

## 公开文献来源

- 中文社科、经管和教育优先检索国家哲学社会科学文献中心。中文医学检索中华医学期刊和维普期刊 OA。英文优先 Crossref。检索无需登录或专属 API Key，默认范围是近三个日历年，优先返回带摘要的期刊记录。来源公布的范围和网络状态决定实际覆盖。
- 返回题名、作者、期刊、年份、摘要和来源，可用时也给 DOI、卷期和页码。只有题录的候选用于初筛。引用判断以已核对的摘要或全文为准。此处只查公开题录和摘要。
- 国家哲社中心和中华医学期刊检索参考 [paper-search-pro](https://github.com/O0000-code/paper-search-pro) 和 [Chinese-Literature-Skill](https://github.com/MartyYao/Chinese-Literature-Skill)。维普 OA 的公开检索入口参考 [cn-med-oa](https://github.com/docsor1212/dsh-scholar-suite/tree/main/skills/cn-med-oa)。这些检索的本地实现使用 Node.js。
- [dsh-academic 0.5.4](https://github.com/copylee711/dsh-academic) 提供补充检索、开放全文阅读和引用核验。
- [word-docx-writer](https://github.com/RempleXI/word-docx-writer/tree/d9a24c9bed53b14e760e9ab736caaf44dca4342b) 提供通用版式整理，许可证随包保存。主流程用 Node 直接生成和按节更新 Word。

学术检索和论文工具注册在学术预设。学术规则随包分发，论文状态保存在选定的本地目录。Stata、SPSS 和全篇生成保留为独立能力。

## 打包

在独立发布仓库的根目录用 `npm pack` 生成安装包。开发总仓库可用下列命令将项目中的写作 Skill 装进可独立安装的压缩包。

```powershell
./academic-plugin/build.ps1
```

用 `npm publish` 发布已验证的 `.tgz`。Harness 也支持通过「自定义插件索引」订阅公开的 HTTPS 索引文件，适合管理一组插件。 [Harness 自定义插件索引](https://github.com/deepseek-ai/deepseek-harness/blob/master/docs/user/guide/plugin-market.md)
