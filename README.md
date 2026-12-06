# ppt-report

把论文或长文档做成**能讲**的 16:9 PPT，不是把原文念一遍。

核心约束一句话：**可以删，不可以改**。保留下来的每一句正文，都必须在原文里能原样搜到——不合并、不拆句、不同义替换、不丢限定词。

## 三步走

```bash
# 1. 文章 → 源文稿：把 PPT源文稿生成提示词.md 连同文章一起交给大模型
# 2. 校验
python pptgen/pptgen.py 文稿.txt --check-only
# 3. 生成
python pptgen/pptgen.py 文稿.txt -o 汇报.pptx
# 4. 预览（没有 PowerPoint 时看版式）
python pptgen/preview.py 汇报.pptx 预览目录
```

## 安装到 DSH

Windows 双击 `install.bat`，或者：

```bash
python install.py
```

装到 `%USERPROFILE%\.dsh\skills\ppt-report\`，不写注册表。Linux / 手机用 `python3 install.py`。
详见 [导入说明.md](导入说明.md)。

## 依赖

- Python 3.9+
- `python-pptx`、`pillow`

## 文档

| 文件 | 内容 |
|---|---|
| [源文稿语法.md](源文稿语法.md) | 源文稿写法规范，最该先看 |
| [PPT源文稿生成提示词.md](PPT源文稿生成提示词.md) | 文章转源文稿的提示词 |
| [pptgen/README.md](pptgen/README.md) | 脚本的完整说明 |
| [pptgen/SKILL.md](pptgen/SKILL.md) | 给 AI 用的操作流程 |

## 能力与边界

**支持**：封面／目录／章节／正文／封底五种页面、图片与图注、Markdown 表格、三套配色、演讲者备注、自动字号收敛、PNG 预览、**外部模板作底板**（继承母版装饰、主题色、主题字体）。

**不支持**：模板占位符对位（模板里的版式不会被使用）、合并单元格、跨行跨列、动画与切换效果。

表格上限 8 列 10 行（含表头），且只能放正文页、不能和图片同页——装不下会直接报错让你拆页，不会偷偷压缩。

## 示例

`pptgen/test/` 下有 `demo.txt`（纯图文）和 `table.txt`（含 Markdown 表格）两份源文稿，以及生成好的 pptx 和预览图。

## 许可证

[MIT](LICENSE)
