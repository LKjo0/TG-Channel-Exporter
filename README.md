# 🚀 Telegram 频道与群组导出工具 (TG-Channel-Exporter)

这是一个简单强大的 Python 小工具，可以一键导出你 Telegram 账号加入的所有 **频道 (Channels)**、**群组 (Groups)** 以及 **机器人 (Bots)**。

它会自动生成一份排版精美的 Word 文档 (.docx)，并完美支持按 **文件夹 (Folders)** 分组整理。

## ✨ 核心亮点 (Features)

* **⚡️ 开箱即用**：内置通用接口，**无需申请 API Key**，下载即可运行。
* **💻 独立运行**：**不需要**安装 Telegram 桌面端，不需要任何官方客户端配合。
* **📂 智能分组**：完美同步你的 Telegram 文件夹设置，按分类导出清单。
* **🔗 深度链接识别**：
    * 支持公开链接 (`t.me/google`)
    * 支持私有群组内部跳转链接 (`t.me/c/xxxx/1`)
    * **独家支持** Fragment 收藏版用户名识别。
* **🛡️ 隐私安全**：代码完全开源，所有数据仅在本地处理，不会上传任何第三方服务器。

## 📦 安装说明 (Installation)

无需下载复杂的配置文件，你只需要确保电脑上安装了 Python 3.x。

**1. 下载本项目**
点击右上角的 `Code` -> `Download ZIP` 下载并解压（或直接下载 `main.py`）。

**2. 安装依赖库**
在终端 (Terminal/CMD) 中运行下面这一行命令即可：

```
pip install telethon python-docx pysocksl
```
telethon: 连接 Telegram 核心库

python-docx: 生成 Word 文档

pysocks: 网络连接支持

⚙️ 使用方法 (Usage)
填写账号信息 用记事本或代码编辑器打开 main.py，修改最上方的配置：

Python

phone_number = '+8613800000000'  # 换成你的手机号

password = ''                    # 如果没开两步验证，留空即可
运行程序

```
python main.py
```
登录导出

程序启动后，查看你的 Telegram 手机 App，输入收到的官方验证码。

导出完成后，当前目录下会生成一份 Word 文档：我的Telegram清单.docx。