# pptx-editability

让 AI 制作的 PPT 在 PowerPoint 里更好改。如果点击中文文本框后出现红色波浪线，或多选对象后“组合”按钮变灰，可以用这个工具检查并修复。

可以作为 **Codex 技能**使用，也可以独立运行 **Python 命令行工具**。修复只写入新的 `.pptx` 文件，原稿和 Office 全局设置保持不变。

## 生图与可编辑性可以兼顾

导览界面、效果图或插画可以直接用生图工具制作，作为独立图片插入 PPT。整张图片可以移动、替换，也可以和文字一起组合。图片内部的按钮和文字仍是像素，只有需要单独调整的部分才需要分层。

例如，制作一张景区全景导览图时，可以用实景和模型作为生图参考。需要准确定位时，保留真实底图，把地点名称、定位点和路线做成可编辑标注。只需要一张演示图时，可以直接在对话中生成。修复脚本只处理 PPTX 对象和文字属性，不调用生图服务。

## 快速开始

推荐 Python 3.10 或更高版本。以下命令在仓库根目录执行。

```bash
git clone https://github.com/thebsf/pptx-editability.git
cd pptx-editability
python -m pip install -r requirements.txt
```

将示例中的文件名换成自己的路径。第一次检查只读文件，第二次生成修复稿，第三次复核结果。

```bash
python -X utf8 scripts/repair_pptx.py "原稿.pptx"
python -X utf8 scripts/repair_pptx.py "原稿.pptx" -o "修复稿.pptx"
python -X utf8 scripts/repair_pptx.py "修复稿.pptx"
```

只检查时发现问题会返回退出码 `2`。可以查看输出中的 `review` 再决定修复范围。输出文件已存在时，脚本会停止，请使用新文件名。

## 作为 Codex 技能使用

将整个仓库克隆到用户技能目录。已安装过同名技能时，直接更新原有仓库。

```bash
git clone https://github.com/thebsf/pptx-editability.git "$HOME/.agents/skills/pptx-editability"
python -m pip install -r "$HOME/.agents/skills/pptx-editability/requirements.txt"
```

也可以将前面下载的整个目录放到 `~/.agents/skills/pptx-editability/`，确保 `SKILL.md` 位于该目录的第一层。

在新会话中可以这样调用。

> 请用 $pptx-editability 检查这份 PPT，修复中文红色波浪线和组合问题，保留原生表格，另存并验证。

如需在所有项目中默认启用，可将下面一句加入 Codex 用户级 `AGENTS.md`（通常位于 `~/.codex/AGENTS.md`）。

```text
制作、修改、转换或导出 PPT（含单页）时，自动调用 pptx-editability 技能，交付前执行修复和验收。
```

## 修复范围

| 场景 | 处理方式 |
| --- | --- |
| 中文点击后出现拼写红线 | 为含中文的 DrawingML 文字段和字段写入校对语言及 `noProof="1"`，清除旧错误标记。覆盖幻灯片、表格、图表、SmartArt、母版、版式和备注内可识别的文字段。 |
| 对象无法选择、移动或组合 | 递归检查幻灯片对象和嵌套组合，清理 `noGrp`、`noUngrp`、`noSelect` 等常见限制。 |
| 标题或正文占位符妨碍组合 | 从版式与母版解析位置和样式，转为普通对象。无法可靠解析时保留并报告。 |
| 静态表格需要与其他图形一起组合 | 显式指定 `--static-tables`，将支持的表格转成可拆分的矩形单元格组合，保留文字、边线和填色。 |
| 需要保留表格原生功能、动画或数据链接 | 默认保留原生表格。对图表、SVG、媒体和嵌入对象等给出复核提示。 |

中文免校对属性随文字保存在文件内。纯英文段落维持原来的校对设置。混合在同一个文字段里的中英文会一起免校对，如需英文拼写检查，请在制作时拆成独立文字段。

## 常用选项

将下列选项放在修复命令末尾即可。

| 参数 | 适用场景 |
| --- | --- |
| `--proof-only` | 仅处理中文校对，保留对象锁及占位符。适合已有模板含有意设置的锁时使用。 |
| `--keep-placeholders` | 需要保留占位符与版式的绑定，同时清理对象限制。 |
| `--slides "2,4"` | 只处理实际顺序中的第 2、4 页。其他页及共享的母版、版式、图表等部件保持不变。 |
| `--static-tables` | 只在表格用于静态展示时启用。转换后的单元格可分别编辑，无法再用原生表格工具插入和删除行列。合并单元格、复杂主题和动画等不支持的情况会保留并报告。 |
| `--fallback-ea "微软雅黑"` | 修改语言后，缺少明确东亚字体的文本可能改用主题字体。确认原稿使用的字体后再指定此项，必要时配合选页。 |

例如，原稿中只有第 3、5 页的表格用于静态展示，可以单独处理这两页。

```bash
python -X utf8 scripts/repair_pptx.py "原稿.pptx" -o "展示稿.pptx" --slides "3,5" --static-tables
```

## 在 PowerPoint 中验收

这一步需要 Windows 和已安装的桌面版 Microsoft PowerPoint。可选依赖为 pywin32 和 Pillow。

```powershell
python -m pip install pywin32 Pillow
python -X utf8 scripts/verify_powerpoint.py "修复稿.pptx" --compare "原稿.pptx"
```

脚本在临时副本中测试整页组合、取消组合、再次组合、代表性局部混选和子组。加上 `--compare` 后，会在组合测试前逐页比较文字，并以 1600 像素宽度渲染检查。可用 `--slides "1,3"` 指定页码。

- `full`、`pair`、`subgroup` 分别统计通过相应测试的页数。少于两个顶层对象的页面列入 `skipped_full`。
- `failures` 标出组合测试失败的页码和原因。`differences` 标出文字或画面差异。即使只是表格转图形时的边缘抗锯齿变化，也会记录。
- 只检查 XML 无法确认实际显示效果。若经常跨文件复用单页，建议再试“使用目标主题”和“保留源格式”两种粘贴方式，保存重开后复查。

两个脚本都输出 JSON。退出码 `0` 表示此次检查通过，`2` 表示有项目需要复核，`1` 表示执行失败。命令行参数错误也可能由 Python 返回 `2`，此时请查看帮助。

## 使用边界

- 面向标准 Transitional OOXML 格式的 `.pptx`。旧版 `.ppt`、严格格式、加密或受密码保护的文件需在 Office 中另存为合适的副本。修复脚本拒绝改写检测到的带签名或宏的文件。
- 解除对象锁可能改变原有编辑限制。已有模板建议先只读检查，确认哪些限制需要保留。原生表格、占位符等限制详见 [Microsoft 组合说明](https://support.microsoft.com/zh-cn/office/graphics-visuals/group-or-ungroup-shapes-pictures-or-other-objects)。
- 文字识别按汉字及语言标记判断。日文、韩文或多地区中文混排时，请核对结果。软件转换、替换文字和重新保存可能重写属性，应以最终文件复查为准。

## 运行测试

```bash
python -m unittest discover -s tests -v
```

单元测试使用合成的 XML 夹具，无需真实演示文稿。桌面 PowerPoint 的组合和渲染检查由上面的验收脚本完成。
