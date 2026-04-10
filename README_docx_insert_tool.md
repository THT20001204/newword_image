<!-- 详细设计说明：业务规则、输入输出与 Dify 插件目录映射 -->
# DOCX 自动插图插件说明

> 说明：本项目已从“单文件脚本”重构为 Dify `Tool Plugin` 项目。本文保留原有业务规则说明，同时补充插件化后的输入、输出与目录结构映射。

## 一、插件用途

该插件用于将本地图片或网络图片，按照 Word 文档中的预设位置，自动插入到 `.docx` 文档中，并输出新的带图 Word 文件。

该脚本特别适合以下场景：

- 专利申报文件自动插图
- 说明书附图自动排版
- 摘要图与正文附图分区插入
- 已有纯文本 Word 文档的二次富文档加工

脚本当前针对专利类文档的结构做了专门适配，能够识别：

- `摘要`
- `权利要求书`
- `说明书`
- `说明书附图`

并根据这些区段，实现摘要图与正文附图的分区插入。

---

## 二、脚本已实现的功能

### 1. 自动识别摘要区与说明书附图区

脚本并不是简单地全文搜索，而是先对 Word 文档进行逻辑分区：

- **摘要区**：`摘要` 之后，到 `权利要求书` 之前
- **说明书附图区**：`说明书附图` 之后，到文档结尾

这样可以避免把图插入错误区域。

---

### 2. 摘要图只插入摘要区

当图片对象的 `image_name` 以 `摘要图-` 开头时，脚本会：

- 只在摘要区查找锚点
- 优先匹配类似  
  `摘要附图：脑干PFFs造模及吞咽障碍表型评估图`
- 如果摘要区后面存在分页符，则将摘要图插入到**分页符之前**

这保证摘要图不会被插到权利要求书后面，或落入错误页面。

---

### 3. 图1、图2、图3……只插入说明书附图区

当图片对象的 `image_name` 以 `图1-`、`图2-`、`图3-` 等形式开头时，脚本会：

- 只在说明书附图区查找
- 优先匹配图号段落，例如：
  - `图1`
  - `图2`
  - `图3`
- 同时结合上一段标题进行校验，例如：
  - `脑干特异性α-syn注射诱导小鼠进行性吞咽障碍`
  - `图1`

这样可以适配专利 Word 常见的“标题一行 + 图号一行”的附图结构。

---

### 4. 支持本地文件路径、网络 URL 与 Dify 文件路径

脚本的输入文件来源支持三种形式：

- 本地文件路径  
  例如：
  - `D:\newword_image\files\图1.jpg`
  - `D:\newword_image\files\专利申报文件.docx`

- 网络 URL  
  例如：
  - `http://.../xxx.jpg`
  - `http://.../xxx.docx`

- Dify 文件相对路径  
  例如：
  - `/files/xxxxxxxx`

因此既可用于本地 Python 调试，也可扩展到在线工作流系统。

当传入的是 Dify 工作流里的 `/files/...` 相对路径时，插件会自动按以下顺序读取基地址并拼接成完整 URL：

- `FILES_BASE_URL`
- `INTERNAL_FILES_URL`
- `FILES_URL`
- `APP_WEB_URL`
- `CONSOLE_WEB_URL`
- `PLUGIN_DIFY_INNER_API_URL`

建议配置：

- 本地 Docker Dify：`FILES_BASE_URL=http://localhost`
- 服务器部署：`FILES_BASE_URL=https://你的域名`

这样切换环境时只需要改配置，不需要改工作流代码。

---

### 5. 自动防止重复插图

脚本会检查插图目标位置附近是否已经存在同名 caption。  
如果已经插入过同一张图，则会自动跳过，避免重复插图。

---

### 6. 自动处理输出文件被占用的情况

如果目标输出文件已经被 Word/WPS 打开，导致无法覆盖保存，脚本会自动改名保存为：

- `xxx_new.docx`

避免因为文件占用而直接报错中断。

---

## 三、当前脚本的输入

### 1. 输入一：Word 文档来源 `word_source`

类型：

- 本地路径字符串
- 或网络 URL 字符串
- 或 Dify 文件相对路径（如 `/files/...`）

示例：

```python
word_source = r"D:\newword_image\files\专利申报文件.docx"
```

或者：

```python
word_source = "http://example.com/files/patent.docx"
```

或者：

```python
word_source = "/files/patent-doc-id"
```

---

### 2. 输入二：图片对象数组 `images`

类型：

* `List[Dict]`

每个图片对象至少包含：

* `url` 或 `file`
* `image_name`

示例：

```python
images = [
    {
        "url": r"D:\newword_image\files\图1-脑干特异性α-syn注射诱导小鼠进行性吞咽障碍.jpg",
        "image_name": "图1-脑干特异性α-syn注射诱导小鼠进行性吞咽障碍"
    },
    {
        "url": r"D:\newword_image\files\图2-多重荧光揭示病理负荷与局部去抑制及应激偶联.jpg",
        "image_name": "图2-多重荧光揭示病理负荷与局部去抑制及应激偶联"
    },
    {
        "url": r"D:\newword_image\files\摘要图-脑干特异性α-syn注射诱导小鼠进行性吞咽障碍.jpg",
        "image_name": "摘要图-脑干PFFs造模及吞咽障碍表型评估图"
    }
]
```

字段说明：

#### `url` / `file`

图片来源，支持：

* 本地路径
* 网络 URL

为了兼容不同系统，脚本允许使用：

* `url`
* `file`

二者任取其一即可。

#### `image_name`

图片逻辑名称，用于在 Word 中匹配插图位置。

例如：

* `图1-脑干特异性α-syn注射诱导小鼠进行性吞咽障碍`
* `图2-多重荧光揭示病理负荷与局部去抑制及应激偶联`
* `摘要图-脑干PFFs造模及吞咽障碍表型评估图`

脚本会自动解析出：

* 图号：`图1` / `图2` / `摘要图`
* 标题：后面的中文标题部分

---

### 3. 输入三：输出文件名 `output_filename`

类型：

* 字符串

示例：

```python
output_path = r"D:\newword_image\files\专利申报文件_插图版.docx"
```

如果文件名没有 `.docx` 后缀，脚本会自动补上。

---

### 4. 输入四：图片宽度 `width_cm`

类型：

* `float`

默认值：

```python
14.0
```

表示插入图片时宽度为 14 cm。

---

## 四、当前脚本的输出

脚本返回两个主要结果：

### 1. 输出文件路径

即最终保存的 Word 文件路径，例如：

```python
D:\newword_image\files\专利申报文件_插图版.docx
```

如果原文件被占用，可能变成：

```python
D:\newword_image\files\专利申报文件_插图版_new.docx
```

---

### 2. 执行报告 `report`

类型：

```python
Dict
```

结构示例：

```python
{
  "total": 5,
  "inserted": [
    {
      "image_name": "图1-脑干特异性α-syn注射诱导小鼠进行性吞咽障碍",
      "matched_paragraph": "图1",
      "status": "inserted"
    }
  ],
  "unmatched": [],
  "errors": []
}
```

字段说明：

* `total`：图片总数
* `inserted`：成功插入的图片列表
* `unmatched`：未找到锚点的图片列表
* `errors`：执行失败的图片列表

---

## 五、脚本的匹配逻辑

### 1. 摘要图匹配逻辑

当 `image_name` 以 `摘要图-` 开头时：

* 只在摘要区内查找
* 优先匹配标题
* 其次匹配包含 `摘要附图` 的段落
* 如果摘要附图后、权利要求书前存在分页符，则将摘要图插到分页符前

---

### 2. 图1、图2、图3……匹配逻辑

当 `image_name` 以 `图N-` 开头时：

* 只在说明书附图区内查找
* 优先找图号段落，如 `图1`
* 若图号上一段的标题与 `image_name` 标题部分接近，则优先匹配成功
* 若只找到图号，也允许匹配
* 若先找到标题，则检查下一段是否为图号

---

## 六、本地运行方式

### 方式一：直接在 `__main__` 中写死参数运行

示例：

```python
if __name__ == "__main__":
    word_source = r"D:\newword_image\files\专利申报文件.docx"
    output_path = r"D:\newword_image\files\专利申报文件_插图版.docx"

    images = [
        {
            "url": r"D:\newword_image\files\图1-脑干特异性α-syn注射诱导小鼠进行性吞咽障碍.jpg",
            "image_name": "图1-脑干特异性α-syn注射诱导小鼠进行性吞咽障碍"
        }
    ]

    final_path, report = process_docx(
        word_source=word_source,
        images=images,
        output_filename=output_path,
        width_cm=14.0,
        debug=True
    )
```

适合在 PyCharm 中直接点击运行。

---

### 方式二：命令行方式运行

脚本也保留了 `main()` 入口，支持命令行传参：

```bash
python insert_images_to_docx.py --word-source "D:\newword_image\files\专利申报文件.docx" --images-json "D:\newword_image\images.json" --output "D:\newword_image\files\专利申报文件_插图版.docx"
```

---

## 七、重构后的 Dify 工作流插件设计

本项目现已按 Dify 官方规范重构为一个 **Tool Plugin**。

核心思路是：

* Dify 上游节点先生成纯文本 `.docx`
* 再调用本插件
* 插件根据图片数组和 Word 文件来源，输出最终带图 `.docx`

---

## 八、Dify 插件版的输入设计

### 输入参数一：`word_source`

类型：

* `string`

说明：

* 上游生成的 Word 文件下载地址
* 也可以是 Dify 文件对象对应的可访问地址
* 同时兼容本地调试时使用本地路径

示例：

```json
{
  "word_source": "http://example.com/files/patent.docx"
}
```

---

### 输入参数二：`images_json`

类型：

* `string(JSON)`

每个对象包含：

* `url`
* `image_name`

示例：

```json
[
  {
    "url": "http://example.com/files/fig1.jpg",
    "image_name": "图1-脑干特异性α-syn注射诱导小鼠进行性吞咽障碍"
  },
  {
    "url": "http://example.com/files/fig2.jpg",
    "image_name": "图2-多重荧光揭示病理负荷与局部去抑制及应激偶联"
  },
  {
    "url": "http://example.com/files/abstract.jpg",
    "image_name": "摘要图-脑干PFFs造模及吞咽障碍表型评估图"
  }
]
```

重构后的工具实现采用 JSON 字符串输入，在工具内部执行 `json.loads()` 解析。

---

### 输入参数三：`output_filename`

类型：

* `string`

说明：

* 最终导出的 docx 文件名

示例：

```json
{
  "output_filename": "专利申报文件_插图版.docx"
}
```

---

### 插件内部固定参数

当前插件不再暴露 `width_cm` 和 `debug` 作为工作流输入参数。

工具内部固定使用：

* `width_cm = 14.0`
* `debug = false`

---

## 九、Dify 插件版的输出设计

当前插件输出两部分：

### 1. 文件输出

输出一个新的 `.docx` 文件对象。
这才是用户真正下载和使用的结果。

在 Dify Tool 中通过文件 Blob 返回 `.docx`，并指定：

* `save_as`
* `mime_type = application/vnd.openxmlformats-officedocument.wordprocessingml.document`

---

### 2. 文本 / JSON 报告输出

同时输出一个结构化结果，便于工作流后续节点继续处理。

建议格式：

```json
{
  "message": "DOCX插图完成",
  "report": {
    "total": 5,
    "inserted": [
      {
        "image_name": "图1-脑干特异性α-syn注射诱导小鼠进行性吞咽障碍",
        "matched_paragraph": "图1",
        "status": "inserted"
      }
    ],
    "unmatched": [],
    "errors": []
  }
}
```

这样在 Dify 中既可以给用户下载带图 Word，也可以在后续节点判断哪些图插入失败。

---

## 十、Dify 工作流中的推荐调用方式

推荐工作流结构如下：

### 方案一：纯文本 Word 生成后再插图

1. **LLM 节点**
   输出专利文档正文

2. **Word 生成工具**
   生成纯文本 `.docx`

3. **DOCX 插图插件**
   输入：

   * `word_url`
   * `images`
   * `output_filename`

4. **结束节点**
   输出：

   * 最终带图 docx
   * 执行报告

---

### 方案二：图片由上游统一准备后再批量插入

1. **文件上传节点**
   用户上传图片

2. **LLM 或代码节点**
   组织成图片数组：

   * `url`
   * `image_name`

3. **DOCX 插图插件**
   批量插图

---

## 十一、将脚本改造成 Dify 插件时要注意的点

### 1. 本地路径不能直接用于云端 Dify

本地测试时可以写：

```python
D:\newword_image\files\图1.jpg
```

但 Dify 云端运行时，工具容器通常拿不到你本机磁盘路径。
因此在线版本一般都应使用：

* 文件 URL
* Dify 文件对象上传后的下载地址

---

### 2. 复杂数组建议用 JSON 字符串输入

Dify 工作流里复杂对象数组有时传递不稳定。
最稳的方式通常是：

* `images_json` 作为字符串输入
* 工具内部执行 `json.loads(images_json)`

---

### 3. 输出文件建议同时返回文本状态

因为文件只是最终产物，工作流通常还需要知道：

* 哪些图成功插入
* 哪些图未匹配
* 哪些图出错

所以建议保留 `report` 结构化输出。

---

## 十二、适用范围

该脚本当前最适合以下文档结构：

* 摘要有明确标题 `摘要`
* 权利要求书有明确标题 `权利要求书`
* 说明书附图有明确标题 `说明书附图`
* 附图区采用：

  * 标题一行
  * 图号一行

例如：

```text
脑干特异性α-syn注射诱导小鼠进行性吞咽障碍
图1

多重荧光揭示病理负荷与局部去抑制及应激偶联
图2
```

如果文档结构差异较大，例如所有图题都被合并到同一段落中，则需进一步调整匹配逻辑。

---

## 十三、总结

该脚本本质上是一个面向专利/科研 Word 文档的 **自动插图引擎**。
它已经实现了从纯文本 `.docx` 到带图 `.docx` 的自动后处理能力，特别适合放在 Dify 工作流中，作为“文档成品加工”的最后一步。

一句话概括：

> 先生成纯文本 Word，再由本脚本按摘要图和说明书附图规则自动插图，最终输出可直接交付的带图 Word 文档。
