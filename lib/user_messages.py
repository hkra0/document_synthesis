# -*- coding: utf-8 -*-
"""面向普通用户的自然语言状态、报错与可信度结论翻译层。

原则：
1. 不隐藏真实技术原因（原始错误保留在 raw_detail 供展开/排障），但首页展示
   必须让不会命令行的用户立刻看懂“发生了什么”和“下一步怎么做”。
2. 严守精确结果（exact）与草稿（draft）的界限：未通过本地 Microsoft Word 精确
   分页与交付核验前，绝不把结果表述为“页码已核验”。
"""

from __future__ import annotations

from dataclasses import asdict, dataclass
import platform
import re
from typing import Any, Dict, List, Optional, Sequence, Tuple


@dataclass(frozen=True)
class UserGuidance:
    """给普通用户展示的结构化说明。"""

    title: str
    summary: str
    steps: Tuple[str, ...] = ()
    severity: str = "error"  # "ok" | "warning" | "error" | "info"
    category: str = "general"
    raw_detail: str = ""
    culprit_file: str = ""

    def to_dict(self) -> Dict[str, Any]:
        data = asdict(self)
        data["steps"] = list(self.steps)
        return data


def _extract_docx_filename(raw: str) -> str:
    match = re.search(r"([^\s/\\:*?\"<>|]+\.docx)\b", raw, flags=re.IGNORECASE)
    return match.group(1) if match else ""


def _is_mac() -> bool:
    return platform.system() == "Darwin"


def _is_windows() -> bool:
    return platform.system() == "Windows"


def draft_update_steps(has_cross_file_toc: bool = False) -> List[str]:
    """返回草稿模式下打开 Word 更新目录页码的准确操作步骤。"""
    if _is_mac():
        select_all = "Command + A"
        f9_hint = "F9（部分 Mac 笔记本需同时按 fn + F9）"
    else:
        select_all = "Ctrl + A"
        f9_hint = "F9"

    steps = [
        "用 Microsoft Word 打开生成的“*_draft.docx”文件。",
        "先等待几秒，观察 Word 左下角状态栏的总页数，直到页数不再跳动（表示排版完成）。",
        f"按 {select_all} 全选全文，再按 {f9_hint} 更新域，目录里的“?”就会填入真实页码，最后保存文档。",
        "如果更新后目录页码全变成“1”，说明还没排完页就按了快捷键，稍等几秒再按一次 F9 即可。",
    ]
    if has_cross_file_toc:
        steps.append(
            "注意：当前拆分交付中的独立《封面+目录》文件因为与正文分开，无法通过 F9 跨文件自动更新页码，"
            "页码会保持为“?”；如需拆分打印版精确目录，请在安装了 Microsoft Word 的电脑上使用精确模式生成。"
        )
    return steps


def translate_office_status(
    available: bool,
    fidelity: str,
    reason: str,
    backend_name: str,
    details: Optional[Dict[str, Any]] = None,
) -> UserGuidance:
    """把 Office 后端探测结果转成普通用户一眼看懂的环境提示。"""
    details = details or {}
    raw = (reason or "").strip()
    lower = raw.lower()

    if available and fidelity == "exact":
        return UserGuidance(
            title="精确模式已就绪（Microsoft Word 已连接）",
            summary="本机 Microsoft Word 自动化正常，生成时会自动核对每一页版式并写入真实目录页码。",
            steps=(
                "生成过程中 Word 可能在后台短暂打开，请不要手动强行关闭它。",
                "若首次导出时 Word 弹出文件夹访问授权提示（Grant File Access），请点击“允许/授予访问权限”。",
            ) if _is_mac() else (
                "生成过程中会在后台自动调用独立 Word 实例，不会影响你正在编辑的其他 Word 文档。",
            ),
            severity="ok",
            category="office_ready",
            raw_detail=raw,
        )

    if "-1743" in raw or "尚未获准控制" in raw or "未获准控制" in raw or "not authorized" in lower:
        return UserGuidance(
            title="需要授予控制 Microsoft Word 的系统权限",
            summary="电脑已安装 Microsoft Word，但 macOS 暂时阻止了本工具调用 Word，因此目前只能生成草稿。",
            steps=(
                "打开“系统设置” → “隐私与安全性” → “自动化”。",
                "在列表中找到你用来启动本工具的应用（如“终端”），打开其下方的“Microsoft Word”开关。",
                "注意：“完全磁盘访问权限”不能替代“自动化”权限。",
                "开启后回到本页面点击“重新检查环境”；若暂不授权，也可以先使用草稿模式生成文档。",
            ),
            severity="warning",
            category="macos_automation_permission",
            raw_detail=raw,
        )

    if "受限上下文" in raw or "图形自动化" in raw:
        return UserGuidance(
            title="当前启动环境无法连接 Microsoft Word",
            summary="程序运行在受限的后台会话中，无法联系桌面图形界面的 Word。",
            steps=(
                "请改为直接双击仓库中的启动脚本，或在本机“终端”应用中运行 python3 synthesize.py --ui。",
                "如果暂时不切换环境，也可以直接使用草稿模式合并排版。",
            ),
            severity="warning",
            category="restricted_context",
            raw_detail=raw,
        )

    if "模态" in raw or "超时" in raw or "正忙" in raw or "对话框阻塞" in raw:
        return UserGuidance(
            title="Microsoft Word 正被弹窗卡住",
            summary="Word 当前有未关闭的提示框、授权框或首次运行向导，导致无法响应。",
            steps=(
                "切换到 Microsoft Word 窗口，关闭所有弹出的提示框或登录/激活窗口。",
                "确认 Word 能正常新建空白文档后，回到本页面点击“重新检查环境”。",
            ),
            severity="warning",
            category="word_modal_blocked",
            raw_detail=raw,
        )

    if "无法启动" in raw or "0x80080005" in lower:
        return UserGuidance(
            title="暂时无法启动 Microsoft Word",
            summary="Windows 未能正常拉起 Word，通常是首次运行未完成或权限级别不一致。",
            steps=(
                "请先手动打开一次 Microsoft Word，完成首次登录、激活或隐私提示。",
                "请勿以“管理员身份”运行本工具（普通双击启动即可），否则与普通权限的 Word 无法通信。",
                "完成后回到本页面点击“重新检查环境”。",
            ),
            severity="warning",
            category="win_word_launch",
            raw_detail=raw,
        )

    if "未激活" in raw or "功能受限" in raw:
        return UserGuidance(
            title="Microsoft Word 尚未激活",
            summary="未激活的 Word 处于只读/功能受限模式，无法导出 PDF 核验页码。",
            steps=(
                "先打开 Microsoft Word 完成账户登录与产品激活。",
                "激活后点击“重新检查环境”；或先使用草稿模式生成文档。",
            ),
            severity="warning",
            category="word_unlicensed",
            raw_detail=raw,
        )

    if "未在 /applications 找到" in raw or "未检测到已注册的" in raw or backend_name == "none":
        return UserGuidance(
            title="当前为草稿模式（未检测到可用的 Microsoft Word）",
            summary="本机未检测到可调用的桌面版 Microsoft Word（或已手动关闭 Word 后端），暂时无法自动计算精确页码，但仍可合并排版并生成草稿文档。",
            steps=(
                "你现在就可以直接生成“草稿版”文档（文件名带 _draft，正文排版与合并照常完成）。",
                "拿到草稿后，在装有 Microsoft Word 的电脑上打开，等排完页后全选按 F9 即可一键补全真实目录页码。",
                "如需直接生成“页码已核验”的精确版，请在安装了桌面版 Microsoft Word 的 macOS 或 Windows 电脑上运行。",
            ),
            severity="warning",
            category="draft_only",
            raw_detail=raw,
        )

    return UserGuidance(
        title="当前无法使用 Microsoft Word 精确分页（可改用草稿模式）",
        summary="环境检查未能连通本机 Microsoft Word，暂不能输出精确核验页码；可按下方提示排查，或先使用草稿模式生成。",
        steps=(
            "确认电脑已安装桌面版 Microsoft Word（WPS 或网页版 Office 暂不支持自动页码核验）。",
            "手动打开一次 Word 确认无弹窗后，点击“重新检查环境”。",
            "若仅需先合并排版，可直接使用草稿模式生成文档。",
        ),
        severity="warning",
        category="office_unavailable",
        raw_detail=raw,
    )


def translate_error(exc_or_message: Any) -> UserGuidance:
    """把引擎、配置、Office 或文件系统异常转成普通用户可执行的排障指引。"""
    raw = str(exc_or_message or "").strip()
    lower = raw.lower()

    # 1. 目标文件正被 Word/WPS 打开占用
    if "目标文件可能正在" in raw or "被其他进程占用" in raw or "permissionerror" in lower or "无法替换交付文件" in raw:
        return UserGuidance(
            title="目标 Word 文件正被占用，无法覆盖保存",
            summary="上一份生成的文档可能正在 Word、WPS 或 PDF 阅读器中打开，系统阻止了写入。",
            steps=(
                "请先关闭正在查看的旧版输出 Word 或 PDF 文件。",
                "回到本页面重新点击生成即可（原始材料和旧版文档都没有损坏）。",
            ),
            severity="error",
            category="file_locked",
            raw_detail=raw,
        )

    # 2. macOS Grant File Access (-1708)
    if "-1708" in raw or "grant file access" in lower:
        return UserGuidance(
            title="Word 需要文件夹访问授权（Grant File Access）",
            summary="macOS 版 Word 导出 PDF 时需要你点击允许访问临时工作目录，未授权导致本次导出中断。",
            steps=(
                "重新点击“开始生成”，注意留意屏幕或程序坞里的 Microsoft Word 图标是否弹出了授权窗口。",
                "看到“Grant File Access / 授予文件访问权限”提示时，点击“选择”并确认授权该目录。",
                "如果反复弹窗，请先检查 Word 是否已更新，并确保没有其他弹窗挡住它。",
            ),
            severity="error",
            category="grant_file_access",
            raw_detail=raw,
        )

    # 3. macOS 自动化权限 (-1743)
    if "-1743" in raw or "尚未获准控制" in raw or "未获准控制" in raw:
        return translate_office_status(False, "unsupported", raw, "mac-word")

    # 4. Windows 受保护视图
    if "受保护视图" in raw or "protected view" in lower:
        return UserGuidance(
            title="Word 以“受保护视图”拦截了文件",
            summary="从微信、邮箱或网页下载的 Word 文件带有网络来源标记，Word 拒绝自动排版。",
            steps=(
                "右键点击对应源材料文件 → “属性” → 勾选底部的“解除锁定” → 确定。",
                "或在 Word 的“文件 → 选项 → 信任中心 → 信任中心设置 → 受保护的视图”中临时调整后重试。",
            ),
            severity="error",
            category="protected_view",
            raw_detail=raw,
        )

    # 5. Word 超时 / 卡住
    if "超时" in raw or "timeout" in lower:
        return UserGuidance(
            title="等待 Microsoft Word 响应超时",
            summary="Word 处理时间过长或被弹窗卡住，本次构建已安全停止，原有文件未被修改。",
            steps=(
                "切到 Microsoft Word 窗口，检查是否弹出了修复提示、密码框、字体提示或登录窗口，关闭它们。",
                "若在 Windows 上频繁超时，可在 Word 的“文件 → 选项 → 加载项 → COM 加载项”中禁用 iSlide、Acrobat PDFMaker 等第三方插件。",
                "排查后重新点击生成。",
            ),
            severity="error",
            category="office_timeout",
            raw_detail=raw,
        )

    # 6. 损坏或 0 字节 DOCX
    if (
        "0 字节" in raw
        or "损坏的 docx" in lower
        or "badzipfile" in lower
        or "无法作为有效 docx" in lower
        or "package not found" in lower
        or ("不是有效的" in raw and "docx" in lower)
    ):
        culprit = _extract_docx_filename(raw)
        title = f"Word 文件“{culprit}”为空文件或已损坏" if culprit else "有 Word 材料文件损坏或为空文件"
        summary = (
            f"检测到“{culprit}”是 0 字节占位文件、已损坏，或只是把其他格式直接改了 .docx 后缀名，暂时无法合并。"
            if culprit
            else "检测到至少一份 .docx 文件是 0 字节占位文件、被损坏，或实际只是把其他格式强行改了后缀名。"
        )
        return UserGuidance(
            title=title,
            summary=summary,
            steps=(
                f"如果“{culprit}”只是空白占位文件，直接点击下方“排除该问题文件”按钮（或在目录列表中取消勾选）即可继续生成。"
                if culprit
                else "如果它只是无用的占位文件，可以在步骤 2 的目录列表中取消勾选排除它，再重新生成。",
                "如果这份文件里确实有正文内容，请在电脑上用 Microsoft Word 打开它，选择“另存为”新的 .docx 文件后重新放入。",
            ),
            severity="error",
            category="corrupt_docx",
            raw_detail=raw,
            culprit_file=culprit,
        )

    # 7. PPTX / DOC 转换失败
    if "pptx" in lower and ("转换" in raw or "powerpoint" in lower or "找不到 pptx 对应的 pdf" in lower):
        return UserGuidance(
            title="无法自动转换 PPT 演示文稿",
            summary="合并 .pptx 需要本机安装并允许调用 Microsoft PowerPoint；如果本机没有 PowerPoint，需先转为 PDF。",
            steps=(
                "在 WPS 或 PowerPoint 中打开该 .pptx 文件，导出为同名的 .pdf 文件。",
                "把导出的 .pdf 放到材料中（或在步骤 2 取消勾选 .pptx、改传 .pdf），再重新生成。",
            ),
            severity="error",
            category="pptx_conversion",
            raw_detail=raw,
        )

    if ".doc " in lower or "转换 doc" in lower:
        return UserGuidance(
            title="无法自动转换旧版 .doc 文件",
            summary="旧版 Word 97-2003（.doc）文件需要通过本机 Microsoft Word 转为 .docx 后才能排版。",
            steps=(
                "请用 Word 或 WPS 打开该 .doc 文件，选择“另存为 .docx 格式”。",
                "用新的 .docx 文件替换旧的 .doc 后重新拖入生成。",
            ),
            severity="error",
            category="doc_conversion",
            raw_detail=raw,
        )

    # 8. 无材料 / 空目录
    if "没有生成任何可合成节点" in raw or "未找到有效输入材料" in raw or "没有可用于内容完整性核验" in raw:
        return UserGuidance(
            title="没有识别到可以合并的材料文件",
            summary="当前选择的材料里没有支持的文档（Word / PDF / 图片 / PPT），或所有条目都被取消勾选了。",
            steps=(
                "确认已放入 .docx、.doc、.pdf、.pptx、.jpg 或 .png 文件。",
                "如果材料还在 .zip 压缩包里，请先点击上方的“一键安全解压”。",
                "检查步骤 2 的材料列表，确保至少勾选了一项材料。",
            ),
            severity="error",
            category="empty_materials",
            raw_detail=raw,
        )

    # 9. 无标题但要求生成目录
    if "未包含各级标题" in raw and "目录" in raw:
        return UserGuidance(
            title="文档里没有识别到章节标题，暂时无法生成目录",
            summary="你勾选了“生成目录”，但这篇单独的 Word 文档中没有使用标题样式（如标题 1 / 标题 2），也没有明显的章节编号。",
            steps=(
                "如果这篇文档不需要目录，请在右侧设置中取消勾选“包含自动目录”，再点生成。",
                "如果需要目录，可以在 Word 中把各章标题设为“标题 1 / 标题 2”样式后重新放入，或改选“整份文档作为一章”模式。",
            ),
            severity="error",
            category="no_headings_for_toc",
            raw_detail=raw,
        )

    # 10. 字体回退候选缺失
    if "回退字体" in raw or "字体" in raw and ("缺失" in raw or "都没有安装" in raw):
        return UserGuidance(
            title="缺少排版所需的字体",
            summary="所选版式指定的字体及备选字体在当前电脑上都没有安装。",
            steps=(
                "建议切换为“通用简洁版式”（仅使用系统自带的宋体/黑体/楷体），或取消开启字体回退让 Word 自动替代。",
                "如需严格公文字体（如仿宋_GB2312、方正小标宋简体），请向单位信息化部门获取正版字体后安装到系统字体库。",
            ),
            severity="error",
            category="font_missing",
            raw_detail=raw,
        )

    # 11. 输出路径与输入路径冲突 / 路径过长
    if "输出目录不能位于输入材料目录内" in raw:
        return UserGuidance(
            title="输出位置不能放在原始材料文件夹里面",
            summary="为了防止生成的文件混进原始材料造成重复合并，请把输出目录选在材料文件夹之外。",
            steps=(
                "保持默认输出位置（自动保存在工具输出目录），或另选桌面/文档中的其他空文件夹。",
            ),
            severity="error",
            category="output_inside_input",
            raw_detail=raw,
        )

    if "路径过长" in raw or "max_path" in lower:
        return UserGuidance(
            title="文件夹路径太长，可能超过系统限制",
            summary="Windows 对超过 240 个字符的深层文件夹路径容易报错。",
            steps=(
                "请把材料文件夹复制到更浅的位置（例如 D:\\材料汇编\\）后再选择。",
            ),
            severity="error",
            category="path_too_long",
            raw_detail=raw,
        )

    # 12. 项目名称 / 文件名不合法
    if "project_name" in raw or "非法字符" in raw or "保留设备名称" in raw:
        return UserGuidance(
            title="文档名称包含系统不允许的字符",
            summary="文档名称同时会用作保存文件名，不能包含 / \\ : * ? \" < > | 等符号，也不能以点号或空格开头结尾。",
            steps=(
                "请把右侧的“文档名称”修改为普通的中文、字母或数字组合（例如“2026年度申报材料”），然后重试。",
            ),
            severity="error",
            category="invalid_name",
            raw_detail=raw,
        )

    # 13. 逐页版式 QA 拦截（空白页 / 孤行 / 单标题页）
    if any(kw in raw for kw in ("空白页", "单标题页", "孤行", "逐页断言", "版式检查")):
        return UserGuidance(
            title="质检发现版面异常，已自动拦截防止导出残次文档",
            summary="系统在最终核对时发现某页出现空白页、孤立标题或异常尾行，因此没有覆盖旧成果。",
            steps=(
                "展开下方“技术详情”查看具体是第几页出现问题。",
                "检查对应源 Word 文档末尾是否有多余的连续回车空行或手动分页符，删掉多余空行后重试。",
                "若源材料里有纯白扫描图，请先在材料列表中排除空白图片或先用“散页图片合成 PDF（自动去白页）”。",
            ),
            severity="error",
            category="layout_qa_failed",
            raw_detail=raw,
        )

    # 14. 内容或格式完整性门禁拦截
    if "交付门禁未通过" in raw or "格式核验" in raw or "完整性" in raw:
        return UserGuidance(
            title="核验门禁拦截了本次发布（为保证内容与格式准确）",
            summary="系统在发布前自动核对文字完整性或格式规范时发现了偏差，已停止发布并保留原有文件不动。",
            steps=(
                "如果刚才选择了“学术论文规范”重排，可先切换为兼容性最广的“公文标准版式”或“通用简洁版式”重试。",
                "展开下方“技术详情”查看具体差异；如仍需排查，可将详情复制给技术支持。",
            ),
            severity="error",
            category="gate_failed",
            raw_detail=raw,
        )

    # 15. 没有可用的 Word 且未允许草稿
    if "无法取得精确页码" in raw or "没有可用的 microsoft word" in lower or "无法使用本地 word" in lower:
        return UserGuidance(
            title="当前没有可用的 Microsoft Word，无法执行精确模式",
            summary="本机暂时无法调用 Microsoft Word 核对真实页码。",
            steps=(
                "若你需要先合并文档内容，请使用界面提供的“草稿模式”按钮生成草稿（打开后按 F9 即可更新目录页码）。",
                "若你需要直接产出页码已核验的最终版，请先按顶部环境检查提示配置好 Microsoft Word。",
            ),
            severity="error",
            category="needs_word_or_draft",
            raw_detail=raw,
        )

    # 兜底：保留原始信息但给出通用安全说明
    return UserGuidance(
        title="本次操作未能完成",
        summary="程序已自动中止本次发布，你的原始材料和此前已生成的合格文档均未被修改。",
        steps=(
            "请展开下方“技术详情”核对具体原因。",
            "先检查材料文件是否能被 Word 正常打开、输出文件是否正在被占用，或尝试先运行“重新检查环境”。",
        ),
        severity="error",
        category="unknown",
        raw_detail=raw or "未返回详细错误信息",
    )


def translate_diagnostic_finding(finding: Dict[str, Any]) -> Dict[str, Any]:
    """把 lib/source_diagnostics.py 的单条检测结果转成普通用户易懂的卡片信息。"""
    category = str(finding.get("category") or "")
    file_name = str(finding.get("file") or "")
    short_file = file_name.replace("\\", "/").rsplit("/", 1)[-1] or file_name
    severity = str(finding.get("severity") or "info")
    raw_detail = str(finding.get("detail") or "")
    raw_suggestion = str(finding.get("suggestion") or "")

    friendly_map = {
        "empty_docx_file": (
            f"空文件：{short_file}",
            "这份 Word 文档是 0 字节空文件，直接合并会报错。",
            "请补齐内容，或在下方目录列表中取消勾选排除它。",
        ),
        "corrupt_docx_file": (
            f"损坏文档：{short_file}",
            "这份 Word 文档格式异常，无法正常读取。",
            "请用 Word 打开后“另存为”新文档再放入，或先取消勾选排除它。",
        ),
        "mirror_margins_setting": (
            f"自动优化提示：{short_file}",
            "该文档开启了“对称页边距”，工具会在合并时自动处理，防止多出空白页。",
            "无需手动处理，系统会自动规避。",
        ),
        "orphan_bookmarks": (
            f"残留书签标记：{short_file}",
            "文档里含有复制粘贴遗留的不完整书签，少数情况下可能影响目录跳转。",
            "若生成正常可忽略；若目录报错，可在 Word 中重新另存该文件。",
        ),
        "excessive_empty_paragraphs": (
            f"多余连续空行：{short_file}",
            "文中有多处连续空行，排版后可能会出现大片空白或多余空白页。",
            "建议在源文档中删掉用来凑页数的连续空行。",
        ),
        "garbled_text": (
            f"疑似编码乱码：{short_file}",
            "文内检测到无法识别的替换符号（乱码），可能是从其他软件复制时编码损坏。",
            "请检查原稿对应段落并重新输入乱码文字。",
        ),
        "typo_or_stray_text": (
            f"疑似误敲单字母：{short_file}",
            "检测到图片旁或单独成行的单个孤立英文字母，常见于排版时不小心碰到了键盘。",
            "建议抽查原稿对应位置，确认是否需要删掉多余字母。",
        ),
        "numbering_gap": (
            f"章节编号可能跳号：{short_file}",
            raw_detail,
            "请核对原稿章节序号是否漏编，避免打印后才发现跳号。",
        ),
        "numbering_duplicate": (
            f"章节编号重复：{short_file}",
            raw_detail,
            "请核对原稿相邻同级章节序号是否写重。",
        ),
        "mixed_auto_and_manual_numbering": (
            f"自动编号提醒：{short_file}",
            "文档部分标题使用了 Word 自动编号，若与手打序号（如“一、”“二、”）混用，合并后序号容易错位。",
            "生成完成后建议重点核对这份材料的章节序号是否连续。",
        ),
        "keep_next_missing": (
            f"表题/图题可能与图表分开：{short_file}",
            "部分表格标题或图片标题未设为“与下段同页”，跨页时可能标题留在上一页、图表掉到下一页。",
            "如需避免拆散，可在 Word 里选中该表题/图题，右键“段落 → 换行和分页”勾选“与下段同页”。",
        ),
        "heading_keep_next_missing": (
            f"小标题可能落到页底：{short_file}",
            "文档内有小标题未设为“与下段同页”，若刚好排到页面最底部，可能出现页底单独一行标题的情况。",
            "一般可先生成查看效果；若确实落底，在 Word 段落设置中为该标题勾选“与下段同页”即可。",
        ),
        "signature_keep_next_missing": (
            f"文末落款与日期可能被分页拆开：{short_file}",
            "末尾落款单位和日期之间未设为“与下段同页”，跨页时可能单位在一页末尾、日期单独落到下一页。",
            "建议在 Word 中给落款单位那一行勾选“与下段同页”，保证落款和日期始终在一起。",
        ),
    }

    if category in friendly_map:
        title, summary, action = friendly_map[category]
    else:
        title = f"文档提醒：{short_file}"
        summary = raw_detail or "检测到可复核项。"
        action = raw_suggestion or "可按需复核原稿。"

    return {
        "file": short_file,
        "category": category,
        "severity": severity,
        "title": title,
        "summary": summary,
        "action": action,
        "raw_detail": raw_detail,
    }


def build_delivery_verdict(
    *,
    fidelity: str,
    smoke_passed: bool,
    smoke_message: str = "",
    font_record: Optional[Dict[str, Any]] = None,
    has_cross_file_toc: bool = False,
    body_paragraphs_checked: Optional[int] = None,
) -> Dict[str, Any]:
    """构造交付结果的诚实可信度结论卡片，绝不把草稿说成精确核验版。"""
    font_record = font_record or {}
    substitutions = list(font_record.get("substitutions") or [])
    missing_unreplaced = list(font_record.get("missing_unreplaced") or [])

    font_notes: List[str] = []
    if substitutions:
        pairs = "、".join(f"{item['requested']} → {item['used']}" for item in substitutions)
        font_notes.append(f"已启用本机相近字体替代：{pairs}。")
    if missing_unreplaced:
        font_notes.append(
            f"本机缺少以下字体（未开启替代）：{'、'.join(missing_unreplaced)}。"
            "Word 打开时会自动替换它们，分页可能与安装了正版字体的电脑不同。"
        )
    if fidelity == "exact":
        font_notes.append("说明：精确页码仅对当前电脑的 Word 版本与字体环境有效；换到字体不同的电脑上打印前建议再核对一次。")

    if not smoke_passed:
        return {
            "level": "warning",
            "badge": "已生成，但自动核验发现问题",
            "headline": "文档已生成，但交付核验未完全通过，请勿直接对外提交",
            "verified_page_numbers": False,
            "is_draft": fidelity == "draft",
            "checks": [
                {"label": "自动交付核验", "passed": False, "detail": smoke_message or "核验返回未通过"},
            ],
            "next_steps": [
                "请展开下方“技术详情”查看具体未通过的核验项。",
                "修复问题后重新生成，直到自动核验显示全部通过。",
            ],
            "font_notes": font_notes,
        }

    if fidelity == "draft":
        checks = [
            {
                "label": "正文合并与结构核验",
                "passed": True,
                "detail": (
                    f"已核对 {body_paragraphs_checked} 段正文文字无遗漏，文档结构完整。"
                    if body_paragraphs_checked is not None
                    else "文档结构与正文文字完整性核验通过。"
                ),
            },
            {
                "label": "目录页码与逐页版式核验",
                "passed": False,
                "detail": "草稿模式未调用 Microsoft Word，目录页码当前显示为“?”，尚未核验。",
            },
        ]
        return {
            "level": "draft",
            "badge": "草稿文档 · 页码未经核验",
            "headline": "草稿已生成！拿到文件后，必须在 Word 中手动更新一次目录页码",
            "verified_page_numbers": False,
            "is_draft": True,
            "checks": checks,
            "next_steps": draft_update_steps(has_cross_file_toc=has_cross_file_toc),
            "font_notes": font_notes,
        }

    # exact + smoke passed
    checks = [
        {
            "label": "正文合并与内容完整度",
            "passed": True,
            "detail": (
                f"已逐段核对 {body_paragraphs_checked} 段正文文字，无遗漏或错乱。"
                if body_paragraphs_checked is not None
                else "所有源材料文字完整性核验通过。"
            ),
        },
        {
            "label": "Microsoft Word 目录页码与版式核验",
            "passed": True,
            "detail": "已由本机 Microsoft Word 实际排版核验，目录页码与正文一致，无空白页、单标题页或孤行异常。",
        },
    ]
    return {
        "level": "exact",
        "badge": "精确交付 · 页码已由 Word 核验",
        "headline": "文档已生成并通过自动核验，可以直接打开查看或打印提交",
        "verified_page_numbers": True,
        "is_draft": False,
        "checks": checks,
        "next_steps": [
            "点击下方“下载文档”或“打开所在文件夹”获取最终 Word 文档。",
            "如需微调章节顺序或封面文字，直接修改上方选项再次生成即可；旧材料始终保持原样不会被改动。",
        ],
        "font_notes": font_notes,
    }
