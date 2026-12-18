
---

### 2. 中文版：`README_zh.md`

```markdown
# Beltrix

**一款轻量、免安装的 Windows 桌面小工具，专为自行车 / 电助力自行车（E-bike）皮带传动系统计算中心距（RC）与推荐皮带长度。**

[English](README.md) | [简体中文](README_zh.md)

[![Release](https://img.shields.io/github/v/release/hdannadH/Beltrix?color=E5C52F&label=%E4%B8%8B%E8%BD%BD)](https://github.com/hdannadH/Beltrix/releases)
![Platform](https://img.shields.io/badge/Platform-Windows-102538)
![Version](https://img.shields.io/badge/Version-v1.0.0-102538)

---

## 为什么做 Beltrix？

在设计、选型或维修皮带传动自行车与 E-bike（如 **Gates Carbon Drive CDX** 等常见 11mm 截距碳带系统）时，每次打开 Excel 表格算中心距或查网页计算器既慢又打断思路。

**Beltrix** 可常驻 Windows 系统托盘，通过全局快捷键随时秒开、离线可用，适合车架设计师、传动工程师、车店技师以及 DIY 玩家日常快速核对参数。

## 核心功能

- **中心距计算 (RC)**
  - 输入前带轮齿数 (`F`)、后带轮齿数 (`R`)、皮带齿数 (`T`) 及全局同步的皮带截距（默认 `11.0 mm`，可自由修改）。
  - 实时输出**理论中心距 (RC)**、**最小安装中心距 (`-10 mm`)**、**张紧调节中心距 (`+2 mm`)**、前后轮节圆直径及皮带节线长度。
- **皮带长度智能推荐 (Top 4)**
  - 输入车架后下叉可调范围（最小 / 最大中心距），自动筛选并排序最合适的 **4 个推荐方案**。
  - 综合考虑安装余量（`中心距 - 10 ≥ 最小中心距`）与张紧上限（`中心距 + 2 ≤ 最大中心距`），优先推荐张紧后位于调节范围居中或略微靠后的规格。
  - 内置 **仅看 Gates 标准齿数** 过滤开关（覆盖 `108T`–`183T` 常用规格）。
- **高效桌面体验**
  - **免安装绿色版**：单个 `.exe` 文件，双击即用，完全离线。
  - **后台托盘 + 全局快捷键**：默认按 `Alt + B` 瞬间呼出/隐藏，支持在设置中自定义快捷键与开机自启。
  - **窗口置顶锁定 (Pin)**：可悬浮在 CAD 软件上方边看图边算数据。
  - **一键截图**：直接将当前计算结果窗口复制到剪贴板，方便发邮件或聊天软件。
  - **一键导出**：支持将当前结果导出为 **Excel (`.xlsx`)** 或 **PDF** 报告。
  - **中英双语 & 深浅主题**：右上角一键切换 **中文 / English** 以及 **深色 / 浅色模式**。

## 下载与使用

1. 前往 [Releases](https://github.com/hdannadH/Beltrix/releases) 页面。
2. 下载 `Beltrix.exe`（免安装版）。
3. 双击即可运行。
   > *提示：由于是个人开源工具且未购买数字签名，首次运行时 Windows SmartScreen 可能会弹窗拦截，点击 **“更多信息 → 仍要运行”** 即可。*
4. 默认按 `Alt + B` 呼出或隐藏窗口。

*(建议不要放在 `C:\Program Files` 等需要管理员权限的目录，以便程序正常保存配置文件 `beltrix_config.json`。)*

## 计算说明

适用于无张紧轮的开式同步带传动系统：

- **前后带轮节圆直径**：$D = \frac{N \times P}{\pi}$
- **皮带节线长度**：$L_p = T \times P$
- **中心距公式**：采用行业通用的标准同步带中心距近似公式，结果与常见在线计算器保持一致。
- **默认余量**：最小安装 = `RC - 10 mm`；张紧调节 = `RC + 2 mm`。

## 从源码运行（可选）

需要安装 Windows 版 Python 3：

```bash
pip install PySide6 openpyxl pyinstaller
python beltrix.py
