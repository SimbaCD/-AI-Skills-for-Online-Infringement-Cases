# 第三方工具和资料

本仓库只提供套件本身的文件和依赖说明。下列软件、模型、数据库、平台表单和原始资料未随本版本分发。项目许可不替代各自的许可或服务条款。制作安装包、镜像或托管服务时，应分别核对所用版本、二进制组件、模型权重及再分发条件。

## 本地运行环境

- 检查版本和安装更新使用本机 [Git](https://git-scm.com/) 和 Python 标准库。可选的定期检查使用 Windows 任务计划程序、Windows PowerShell 和桌面提示框。

- 文书和证据册使用 [python-docx](https://github.com/python-openxml/python-docx)、[lxml](https://lxml.de/)、[pypdf](https://github.com/py-pdf/pypdf)、[ReportLab](https://pypi.org/project/reportlab/) 和 [Pillow](https://python-pillow.org/)。
- PDF 文字提取和页面渲染使用 [pypdfium2](https://github.com/pypdfium2-team/pypdfium2#licensing)。安装包内的 PDFium 及其组成部分另有许可，见相应版本附带的声明。
- 视频与音频处理可调用 [FFmpeg 和 FFprobe](https://ffmpeg.org/legal.html)。图片文字识别使用 [RapidOCR](https://github.com/RapidAI/RapidOCR) 和 [ONNX Runtime](https://onnxruntime.ai/)。语音转写使用 [Whisper](https://github.com/openai/whisper) 和 [PyTorch](https://pytorch.org/)。识别模型须另行取得。
- 公开页面读取可能调用 [curl](https://curl.se/docs/copyright.html)。按实际授权、平台规则和适用法律使用。能够访问网页，不代表获准自动下载或对外传播内容。

## 在线服务和引用资料

首次配置可沿用已有检索工具，或按需接入[北大法宝](https://mcp.pkulaw.com/)和[元典](https://open.chineselaw.com/mcp-config/)。套件不提供数据库账号或检索额度。检索接口、访问权限、数据留存及处理范围以各服务条款和所在机构要求为准。

参考文档中的法律法规、案例、专业文章及平台指引均标示来源或提供检索线索。办理具体案件时应核对原始出处和有效版本。官方表单由使用者从[相应平台](skills/net-notice/references/平台入口与官方模板.md)获取。随附的通用 Word 模板供起草使用，不代表任何法院、平台或律师事务所的指定格式。


## 参考文章

下列资料供读者查阅。本文档和套件中的案例概述、归纳及办案建议均不取代原始资料，相关作品的权利由各权利人享有。

- 赵刚、王叶子，[《从明星互联网名誉维权看“饭圈”如何建立有序生态》](https://www.zhonglun.com/upload/file/20230920/1695209764369024392.pdf#page=174)，中伦律师事务所。参阅该文有关披露诉讼的讨论。
- 刘迎，[《企业网络名誉侵权维权指南》](https://www.kingandwood.com/cn/zh/insights/latest-thinking/a-guide-for-enterprises-to-protect-their-rights-in-cases-of-online-reputation-infringement.html)，金杜律师事务所。
- 任菲菲，[《涉企网络侵权信息处置：取证、投诉与救济》](https://adarenlaw.com/insights/china-online-corporate-infringement-information-notice-2026)。

案例检索链接可能要求登录。不得据本套件的许可复制数据库提供的加工内容、成批下载文献或公开他人账号及案件数据。
