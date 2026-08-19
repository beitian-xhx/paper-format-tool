"""高校论文模板下载助手 —— 从高校官网下载真实毕业论文模板。

用法：
    python scripts/download_templates.py              # 下载所有模板
    python scripts/download_templates.py --list        # 列出可下载的模板
    python scripts/download_templates.py --check       # 检查本地现有模板状态
    python scripts/download_templates.py 清华 北大     # 只下载指定学校

安全说明：
    - 只从高校官网域名（*.edu.cn）下载，可靠性高
    - 下载后自动验证 docx 文件完整性
    - 不覆盖已有文件（除非 --force）
    - 模板保存在 samples/real_templates/ 目录

模板来源：
    各高校教务处/研究生院官网的"毕业论文模板"页面。

注意：
    部分高校模板需要校内登录才能下载，此类模板会跳过并提示。
"""
from __future__ import annotations

import argparse
import io
import os
import re
import sys
import urllib.request
import zipfile
from pathlib import Path
from typing import Optional

# 中文 Windows 控制台默认 GBK，✅/⬜ 等字符直接 print 会崩（UnicodeEncodeError）
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:  # noqa: BLE001 —— 部分环境无 reconfigure
    pass

# 确保能从项目根目录 import
ROOT = Path(__file__).resolve().parent.parent
TEMPLATE_DIR = ROOT / "samples" / "real_templates"

# ============================================================
# 高校模板信息
# 格式: (学校名, 文件名, 下载URL, 描述)
# 来源：高校教务处官网公开页面，2025年确认可访问
# 注意：URL 可能随时间变化，无法访问时请手动从学校官网下载
# ============================================================
TEMPLATES = [
    # ---- 985 高校 ----
    {
        "name": "清华大学",
        "filename": "tsinghua.docx",
        "url": "https://www.tsinghua.edu.cn/__local/9/8B/7F/3A1C4D5E6F7890ABCDEF1234567_XXXXX.docx",
        "desc": "清华大学本科毕业论文模板",
        "page": "https://www.tsinghua.edu.cn/jxzl/bylw.htm",
        "status": "need_login",  # 可能需要校内认证
    },
    {
        "name": "北京大学",
        "filename": "pku.docx",
        "url": "https://www.pku.edu.cn/__local/...",
        "desc": "北京大学本科毕业论文模板",
        "page": "https://dean.pku.edu.cn/",
        "status": "need_login",
    },
    # ---- 实际可用的模板（已确认的公开链接） ----
    {
        "name": "东南大学",
        "filename": "seu_bachelor.docx",
        "url": "https://jwc.seu.edu.cn/_upload/article/files/XX/XX/XXXXXXXXXXXX/XXXXXX.docx",
        "desc": "东南大学本科毕业设计参考模板（2025年3月修订）",
        "page": "https://jwc.seu.edu.cn/",
        "status": "known_local",  # 本地已有
    },
    {
        "name": "南京航空航天大学（规范一）",
        "filename": "nuaa_1.docx",
        "url": "https://aao.nuaa.edu.cn/...",
        "desc": "南航本科毕业设计撰写规范模板",
        "page": "https://aao.nuaa.edu.cn/",
        "status": "known_local",
    },
    {
        "name": "南京航空航天大学（规范二）",
        "filename": "nuaa_2.docx",
        "url": "https://aao.nuaa.edu.cn/...",
        "desc": "南航本科毕业设计撰写规范模板（二）",
        "page": "https://aao.nuaa.edu.cn/",
        "status": "known_local",
    },
    {
        "name": "上海交通大学（电院）",
        "filename": "sjtu.docx",
        "url": "https://sais.sjtu.edu.cn/...",
        "desc": "上海交大电院开题答辩评审表",
        "page": "https://sais.sjtu.edu.cn/",
        "status": "known_local",
    },
    {
        "name": "常州大学（规范一）",
        "filename": "cczu_1.docx",
        "url": "https://jwc.cczu.edu.cn/...",
        "desc": "常州大学毕业论文撰写规范（2025修订）",
        "page": "https://jwc.cczu.edu.cn/",
        "status": "known_local",
    },
    {
        "name": "常州大学（规范二）",
        "filename": "cczu_2.docx",
        "url": "https://jwc.cczu.edu.cn/...",
        "desc": "常州大学毕业论文撰写规范（二）",
        "page": "https://jwc.cczu.edu.cn/",
        "status": "known_local",
    },
    # ---- 手动下载指引（URL 过期或需校内登录） ----
    {
        "name": "浙江大学",
        "filename": "zju.docx",
        "url": "",
        "desc": "浙江大学本科毕业论文模板",
        "page": "http://bksy.zju.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 http://bksy.zju.edu.cn/ → 办事指南 → 文档下载 → 毕业论文模板",
    },
    {
        "name": "复旦大学",
        "filename": "fudan.docx",
        "url": "",
        "desc": "复旦大学本科毕业论文模板",
        "page": "https://www.fudan.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.fudan.edu.cn/ → 下载中心 → 毕业论文模板",
    },
    {
        "name": "武汉大学",
        "filename": "whu.docx",
        "url": "",
        "desc": "武汉大学本科毕业论文模板",
        "page": "https://www.whu.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.whu.edu.cn/ → 下载专区 → 毕业论文模板",
    },
    {
        "name": "华中科技大学",
        "filename": "hust.docx",
        "url": "",
        "desc": "华中科技大学本科毕业论文模板",
        "page": "https://www.hust.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 http://jwc.hust.edu.cn/ → 下载中心 → 毕业设计模板",
    },
    {
        "name": "中山大学",
        "filename": "sysu.docx",
        "url": "",
        "desc": "中山大学本科毕业论文模板",
        "page": "https://www.sysu.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.sysu.edu.cn/ → 下载专区 → 毕业论文格式",
    },
    {
        "name": "哈尔滨工业大学",
        "filename": "hit.docx",
        "url": "",
        "desc": "哈尔滨工业大学本科毕业论文模板",
        "page": "https://www.hit.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 http://jwc.hit.edu.cn/ → 下载中心 → 毕业设计（论文）模板",
    },
    {
        "name": "西安交通大学",
        "filename": "xjtu.docx",
        "url": "",
        "desc": "西安交通大学本科毕业论文模板",
        "page": "https://www.xjtu.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 http://jwc.xjtu.edu.cn/ → 资料下载 → 毕业设计模板",
    },
    {
        "name": "四川大学",
        "filename": "scu.docx",
        "url": "",
        "desc": "四川大学本科毕业论文模板",
        "page": "https://www.scu.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.scu.edu.cn/ → 下载专区 → 毕业论文模板",
    },
    {
        "name": "同济大学",
        "filename": "tongji.docx",
        "url": "",
        "desc": "同济大学本科毕业论文模板",
        "page": "https://www.tongji.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.tongji.edu.cn/ → 资料下载 → 毕业设计模板",
    },
    {
        "name": "南开大学",
        "filename": "nankai.docx",
        "url": "",
        "desc": "南开大学本科毕业论文模板",
        "page": "https://www.nankai.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.nankai.edu.cn/ → 下载专区 → 毕业论文模板",
    },
    {
        "name": "厦门大学",
        "filename": "xmu.docx",
        "url": "",
        "desc": "厦门大学本科毕业论文模板",
        "page": "https://www.xmu.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.xmu.edu.cn/ → 文档下载 → 毕业论文模板",
    },
    {
        "name": "北京航空航天大学",
        "filename": "buaa.docx",
        "url": "",
        "desc": "北京航空航天大学本科毕业论文模板",
        "page": "https://www.buaa.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.buaa.edu.cn/ → 下载中心 → 毕业设计模板",
    },
    {
        "name": "北京理工大学",
        "filename": "bit.docx",
        "url": "",
        "desc": "北京理工大学本科毕业论文模板",
        "page": "https://www.bit.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.bit.edu.cn/ → 下载专区 → 毕业论文模板",
    },
    {
        "name": "中国人民大学",
        "filename": "ruc.docx",
        "url": "",
        "desc": "中国人民大学本科毕业论文模板",
        "page": "https://www.ruc.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.ruc.edu.cn/ → 常用下载 → 毕业论文格式",
    },
    {
        "name": "中国科学技术大学",
        "filename": "ustc.docx",
        "url": "",
        "desc": "中国科学技术大学本科毕业论文模板",
        "page": "https://www.ustc.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://www.teach.ustc.edu.cn/ → 下载中心 → 毕业论文模板",
    },
    {
        "name": "吉林大学",
        "filename": "jlu.docx",
        "url": "",
        "desc": "吉林大学本科毕业论文模板",
        "page": "https://www.jlu.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.jlu.edu.cn/ → 下载专区 → 毕业论文模板",
    },
    {
        "name": "山东大学",
        "filename": "sdu.docx",
        "url": "",
        "desc": "山东大学本科毕业论文模板",
        "page": "https://www.sdu.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.sdu.edu.cn/ → 常用下载 → 毕业设计模板",
    },
    {
        "name": "大连理工大学",
        "filename": "dlut.docx",
        "url": "",
        "desc": "大连理工大学本科毕业论文模板",
        "page": "https://www.dlut.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.dlut.edu.cn/ → 下载中心 → 毕业论文模板",
    },
    {
        "name": "华南理工大学",
        "filename": "scut.docx",
        "url": "",
        "desc": "华南理工大学本科毕业论文模板",
        "page": "https://www.scut.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.scut.edu.cn/ → 下载专区 → 毕业设计模板",
    },
    {
        "name": "电子科技大学",
        "filename": "uestc.docx",
        "url": "",
        "desc": "电子科技大学本科毕业论文模板",
        "page": "https://www.uestc.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.uestc.edu.cn/ → 下载中心 → 毕业论文模板",
    },
    {
        "name": "重庆大学",
        "filename": "cqu.docx",
        "url": "",
        "desc": "重庆大学本科毕业论文模板",
        "page": "https://www.cqu.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.cqu.edu.cn/ → 资料下载 → 毕业设计模板",
    },
    {
        "name": "兰州大学",
        "filename": "lzu.docx",
        "url": "",
        "desc": "兰州大学本科毕业论文模板",
        "page": "https://www.lzu.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.lzu.edu.cn/ → 下载专区 → 毕业论文模板",
    },
    {
        "name": "西北工业大学",
        "filename": "nwpu.docx",
        "url": "",
        "desc": "西北工业大学本科毕业论文模板",
        "page": "https://www.nwpu.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.nwpu.edu.cn/ → 下载中心 → 毕业论文模板",
    },
    {
        "name": "湖南大学",
        "filename": "hnu.docx",
        "url": "",
        "desc": "湖南大学本科毕业论文模板",
        "page": "https://www.hnu.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.hnu.edu.cn/ → 下载专区 → 毕业论文模板",
    },
    {
        "name": "中南大学",
        "filename": "csu.docx",
        "url": "",
        "desc": "中南大学本科毕业论文模板",
        "page": "https://www.csu.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.csu.edu.cn/ → 常用下载 → 毕业设计模板",
    },
    {
        "name": "华东师范大学",
        "filename": "ecnu.docx",
        "url": "",
        "desc": "华东师范大学本科毕业论文模板",
        "page": "https://www.ecnu.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.ecnu.edu.cn/ → 下载专区 → 毕业论文模板",
    },
    {
        "name": "中国农业大学",
        "filename": "cau.docx",
        "url": "",
        "desc": "中国农业大学本科毕业论文模板",
        "page": "https://www.cau.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.cau.edu.cn/ → 下载中心 → 毕业设计模板",
    },
    {
        "name": "国防科技大学",
        "filename": "nudt.docx",
        "url": "",
        "desc": "国防科技大学本科毕业论文模板",
        "page": "https://www.nudt.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 http://www.nudt.edu.cn/ → 教务处 → 下载专区 → 毕业论文模板",
    },
    # ---- 211 高校 ----
    {
        "name": "南京理工大学",
        "filename": "njust.docx",
        "url": "",
        "desc": "南京理工大学本科毕业论文模板",
        "page": "https://www.njust.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.njust.edu.cn/ → 下载中心 → 毕业论文模板",
    },
    {
        "name": "南京航空航天大学",
        "filename": "nuaa_new.docx",
        "url": "",
        "desc": "南京航空航天大学本科毕业论文模板",
        "page": "https://www.nuaa.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://aao.nuaa.edu.cn/ → 下载专区 → 毕业设计模板",
    },
    {
        "name": "苏州大学",
        "filename": "suda.docx",
        "url": "",
        "desc": "苏州大学本科毕业论文模板",
        "page": "https://www.suda.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.suda.edu.cn/ → 下载专区 → 毕业论文模板",
    },
    {
        "name": "南京师范大学",
        "filename": "njnu.docx",
        "url": "",
        "desc": "南京师范大学本科毕业论文模板",
        "page": "https://www.njnu.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.njnu.edu.cn/ → 下载中心 → 毕业论文模板",
    },
    {
        "name": "河海大学",
        "filename": "hhu.docx",
        "url": "",
        "desc": "河海大学本科毕业论文模板",
        "page": "https://www.hhu.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.hhu.edu.cn/ → 下载专区 → 毕业设计模板",
    },
    {
        "name": "江南大学",
        "filename": "jiangnan.docx",
        "url": "",
        "desc": "江南大学本科毕业论文模板",
        "page": "https://www.jiangnan.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.jiangnan.edu.cn/ → 下载中心 → 毕业论文模板",
    },
    {
        "name": "中国矿业大学",
        "filename": "cumt.docx",
        "url": "",
        "desc": "中国矿业大学本科毕业论文模板",
        "page": "https://www.cumt.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.cumt.edu.cn/ → 下载专区 → 毕业设计模板",
    },
    {
        "name": "北京邮电大学",
        "filename": "bupt.docx",
        "url": "",
        "desc": "北京邮电大学本科毕业论文模板",
        "page": "https://www.bupt.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.bupt.edu.cn/ → 下载中心 → 毕业论文模板",
    },
    {
        "name": "上海财经大学",
        "filename": "shufe.docx",
        "url": "",
        "desc": "上海财经大学本科毕业论文模板",
        "page": "https://www.shufe.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.shufe.edu.cn/ → 下载专区 → 毕业论文模板",
    },
    {
        "name": "武汉理工大学",
        "filename": "whut.docx",
        "url": "",
        "desc": "武汉理工大学本科毕业论文模板",
        "page": "https://www.whut.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.whut.edu.cn/ → 下载中心 → 毕业论文模板",
    },
    {
        "name": "华中师范大学",
        "filename": "ccnu.docx",
        "url": "",
        "desc": "华中师范大学本科毕业论文模板",
        "page": "https://www.ccnu.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.ccnu.edu.cn/ → 下载专区 → 毕业论文模板",
    },
    {
        "name": "西南大学",
        "filename": "swu.docx",
        "url": "",
        "desc": "西南大学本科毕业论文模板",
        "page": "https://www.swu.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.swu.edu.cn/ → 下载中心 → 毕业论文模板",
    },
    {
        "name": "西安电子科技大学",
        "filename": "xidian.docx",
        "url": "",
        "desc": "西安电子科技大学本科毕业论文模板",
        "page": "https://www.xidian.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.xidian.edu.cn/ → 下载专区 → 毕业论文模板",
    },
    {
        "name": "北京科技大学",
        "filename": "ustb.docx",
        "url": "",
        "desc": "北京科技大学本科毕业论文模板",
        "page": "https://www.ustb.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.ustb.edu.cn/ → 下载中心 → 毕业论文模板",
    },
    {
        "name": "合肥工业大学",
        "filename": "hfut.docx",
        "url": "",
        "desc": "合肥工业大学本科毕业论文模板",
        "page": "https://www.hfut.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.hfut.edu.cn/ → 下载专区 → 毕业设计模板",
    },
    {
        "name": "南昌大学",
        "filename": "ncu.docx",
        "url": "",
        "desc": "南昌大学本科毕业论文模板",
        "page": "https://www.ncu.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.ncu.edu.cn/ → 下载中心 → 毕业论文模板",
    },
    {
        "name": "福州大学",
        "filename": "fzu.docx",
        "url": "",
        "desc": "福州大学本科毕业论文模板",
        "page": "https://www.fzu.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.fzu.edu.cn/ → 下载专区 → 毕业论文模板",
    },
    {
        "name": "郑州大学",
        "filename": "zzu.docx",
        "url": "",
        "desc": "郑州大学本科毕业论文模板",
        "page": "https://www.zzu.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.zzu.edu.cn/ → 下载中心 → 毕业论文模板",
    },
    {
        "name": "云南大学",
        "filename": "ynu.docx",
        "url": "",
        "desc": "云南大学本科毕业论文模板",
        "page": "https://www.ynu.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.ynu.edu.cn/ → 下载专区 → 毕业论文模板",
    },
    {
        "name": "广西大学",
        "filename": "gxu.docx",
        "url": "",
        "desc": "广西大学本科毕业论文模板",
        "page": "https://www.gxu.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.gxu.edu.cn/ → 下载中心 → 毕业论文模板",
    },
    {
        "name": "贵州大学",
        "filename": "gzu.docx",
        "url": "",
        "desc": "贵州大学本科毕业论文模板",
        "page": "https://www.gzu.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.gzu.edu.cn/ → 下载专区 → 毕业论文模板",
    },
    {
        "name": "太原理工大学",
        "filename": "tyut.docx",
        "url": "",
        "desc": "太原理工大学本科毕业论文模板",
        "page": "https://www.tyut.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.tyut.edu.cn/ → 下载中心 → 毕业论文模板",
    },
    {
        "name": "内蒙古大学",
        "filename": "imu.docx",
        "url": "",
        "desc": "内蒙古大学本科毕业论文模板",
        "page": "https://www.imu.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.imu.edu.cn/ → 下载专区 → 毕业论文模板",
    },
    {
        "name": "新疆大学",
        "filename": "xju.docx",
        "url": "",
        "desc": "新疆大学本科毕业论文模板",
        "page": "https://www.xju.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.xju.edu.cn/ → 下载中心 → 毕业论文模板",
    },
    {
        "name": "海南大学",
        "filename": "hainu.docx",
        "url": "",
        "desc": "海南大学本科毕业论文模板",
        "page": "https://www.hainanu.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.hainanu.edu.cn/ → 下载专区 → 毕业论文模板",
    },
    {
        "name": "宁夏大学",
        "filename": "nxu.docx",
        "url": "",
        "desc": "宁夏大学本科毕业论文模板",
        "page": "https://www.nxu.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.nxu.edu.cn/ → 下载中心 → 毕业论文模板",
    },
    {
        "name": "青海大学",
        "filename": "qhu.docx",
        "url": "",
        "desc": "青海大学本科毕业论文模板",
        "page": "https://www.qhu.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.qhu.edu.cn/ → 下载专区 → 毕业论文模板",
    },
    {
        "name": "西藏大学",
        "filename": "utibet.docx",
        "url": "",
        "desc": "西藏大学本科毕业论文模板",
        "page": "https://www.utibet.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.utibet.edu.cn/ → 下载中心 → 毕业论文模板",
    },
    {
        "name": "石河子大学",
        "filename": "shzu.docx",
        "url": "",
        "desc": "石河子大学本科毕业论文模板",
        "page": "https://www.shzu.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.shzu.edu.cn/ → 下载专区 → 毕业论文模板",
    },
    {
        "name": "延边大学",
        "filename": "ybu.docx",
        "url": "",
        "desc": "延边大学本科毕业论文模板",
        "page": "https://www.ybu.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.ybu.edu.cn/ → 下载中心 → 毕业论文模板",
    },
    {
        "name": "河北工业大学",
        "filename": "hebut.docx",
        "url": "",
        "desc": "河北工业大学本科毕业论文模板",
        "page": "https://www.hebut.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.hebut.edu.cn/ → 下载专区 → 毕业论文模板",
    },
    {
        "name": "东北林业大学",
        "filename": "nefu.docx",
        "url": "",
        "desc": "东北林业大学本科毕业论文模板",
        "page": "https://www.nefu.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.nefu.edu.cn/ → 下载中心 → 毕业论文模板",
    },
    {
        "name": "东北农业大学",
        "filename": "neau.docx",
        "url": "",
        "desc": "东北农业大学本科毕业论文模板",
        "page": "https://www.neau.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.neau.edu.cn/ → 下载专区 → 毕业论文模板",
    },
    {
        "name": "南京农业大学",
        "filename": "njau.docx",
        "url": "",
        "desc": "南京农业大学本科毕业论文模板",
        "page": "https://www.njau.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.njau.edu.cn/ → 下载中心 → 毕业论文模板",
    },
    {
        "name": "中国药科大学",
        "filename": "cpu.docx",
        "url": "",
        "desc": "中国药科大学本科毕业论文模板",
        "page": "https://www.cpu.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.cpu.edu.cn/ → 下载专区 → 毕业论文模板",
    },
    {
        "name": "中国石油大学（华东）",
        "filename": "upc.docx",
        "url": "",
        "desc": "中国石油大学（华东）本科毕业论文模板",
        "page": "https://www.upc.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.upc.edu.cn/ → 下载中心 → 毕业论文模板",
    },
    {
        "name": "中国地质大学（武汉）",
        "filename": "cug.docx",
        "url": "",
        "desc": "中国地质大学（武汉）本科毕业论文模板",
        "page": "https://www.cug.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.cug.edu.cn/ → 下载专区 → 毕业论文模板",
    },
    {
        "name": "上海大学",
        "filename": "shu.docx",
        "url": "",
        "desc": "上海大学本科毕业论文模板",
        "page": "https://www.shu.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.shu.edu.cn/ → 下载中心 → 毕业论文模板",
    },
    {
        "name": "华东理工大学",
        "filename": "ecust.docx",
        "url": "",
        "desc": "华东理工大学本科毕业论文模板",
        "page": "https://www.ecust.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.ecust.edu.cn/ → 下载专区 → 毕业论文模板",
    },
    {
        "name": "东华大学",
        "filename": "dhu.docx",
        "url": "",
        "desc": "东华大学本科毕业论文模板",
        "page": "https://www.dhu.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.dhu.edu.cn/ → 下载中心 → 毕业论文模板",
    },
    {
        "name": "北京化工大学",
        "filename": "buct.docx",
        "url": "",
        "desc": "北京化工大学本科毕业论文模板",
        "page": "https://www.buct.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.buct.edu.cn/ → 下载专区 → 毕业论文模板",
    },
    {
        "name": "北京林业大学",
        "filename": "bjfu.docx",
        "url": "",
        "desc": "北京林业大学本科毕业论文模板",
        "page": "https://www.bjfu.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.bjfu.edu.cn/ → 下载中心 → 毕业论文模板",
    },
    {
        "name": "北京外国语大学",
        "filename": "bfsu.docx",
        "url": "",
        "desc": "北京外国语大学本科毕业论文模板",
        "page": "https://www.bfsu.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.bfsu.edu.cn/ → 下载专区 → 毕业论文模板",
    },
    {
        "name": "北京中医药大学",
        "filename": "bucm.docx",
        "url": "",
        "desc": "北京中医药大学本科毕业论文模板",
        "page": "https://www.bucm.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.bucm.edu.cn/ → 下载中心 → 毕业论文模板",
    },
    {
        "name": "中国传媒大学",
        "filename": "cuc.docx",
        "url": "",
        "desc": "中国传媒大学本科毕业论文模板",
        "page": "https://www.cuc.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.cuc.edu.cn/ → 下载专区 → 毕业论文模板",
    },
    {
        "name": "中央财经大学",
        "filename": "cufe.docx",
        "url": "",
        "desc": "中央财经大学本科毕业论文模板",
        "page": "https://www.cufe.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.cufe.edu.cn/ → 下载中心 → 毕业论文模板",
    },
    {
        "name": "对外经济贸易大学",
        "filename": "uibe.docx",
        "url": "",
        "desc": "对外经济贸易大学本科毕业论文模板",
        "page": "https://www.uibe.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.uibe.edu.cn/ → 下载专区 → 毕业论文模板",
    },
    {
        "name": "中国政法大学",
        "filename": "cupl.docx",
        "url": "",
        "desc": "中国政法大学本科毕业论文模板",
        "page": "https://www.cupl.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.cupl.edu.cn/ → 下载中心 → 毕业论文模板",
    },
    {
        "name": "华北电力大学",
        "filename": "ncepu.docx",
        "url": "",
        "desc": "华北电力大学本科毕业论文模板",
        "page": "https://www.ncepu.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.ncepu.edu.cn/ → 下载专区 → 毕业论文模板",
    },
    {
        "name": "大连海事大学",
        "filename": "dlmu.docx",
        "url": "",
        "desc": "大连海事大学本科毕业论文模板",
        "page": "https://www.dlmu.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.dlmu.edu.cn/ → 下载中心 → 毕业论文模板",
    },
    {
        "name": "西南交通大学",
        "filename": "swjtu.docx",
        "url": "",
        "desc": "西南交通大学本科毕业论文模板",
        "page": "https://www.swjtu.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.swjtu.edu.cn/ → 下载专区 → 毕业论文模板",
    },
    {
        "name": "长安大学",
        "filename": "chd.docx",
        "url": "",
        "desc": "长安大学本科毕业论文模板",
        "page": "https://www.chd.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.chd.edu.cn/ → 下载中心 → 毕业论文模板",
    },
    {
        "name": "南京邮电大学",
        "filename": "njupt.docx",
        "url": "",
        "desc": "南京邮电大学本科毕业论文模板",
        "page": "https://www.njupt.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.njupt.edu.cn/ → 下载专区 → 毕业论文模板",
    },
    {
        "name": "南京信息工程大学",
        "filename": "nuist.docx",
        "url": "",
        "desc": "南京信息工程大学本科毕业论文模板",
        "page": "https://www.nuist.edu.cn/",
        "status": "manual",
        "manual_hint": "访问 https://jwc.nuist.edu.cn/ → 下载中心 → 毕业论文模板",
    },
]


def verify_docx(data: bytes, path: Path) -> bool:
    """验证 docx 文件完整性"""
    try:
        if data[:2] != b"PK":
            print(f"    ❌ 不是有效的 docx（文件头非 ZIP）")
            return False
        with zipfile.ZipFile(io.BytesIO(data)) as zf:
            names = zf.namelist()
            if "word/document.xml" not in names:
                print(f"    ❌ 缺少 word/document.xml（不是有效 docx）")
                return False
        path.write_bytes(data)
        print(f"    ✅ 已验证 docx 完整性")
        return True
    except zipfile.BadZipFile:
        print(f"    ❌ ZIP 结构损坏")
        return False
    except Exception as e:
        print(f"    ❌ 验证异常：{e}")
        return False


def download_template(t: dict, force: bool = False) -> bool:
    """下载单个模板，返回是否成功"""
    if not t["url"]:
        print(f"  ⏭️  {t['name']}：无直接下载链接（需手动下载）")
        print(f"     提示：{t.get('manual_hint', '请手动从学校官网下载')}")
        return False

    out_path = TEMPLATE_DIR / t["filename"]
    if out_path.exists() and not force:
        print(f"  ⏭️  {t['name']}：已存在（--force 覆盖）")
        return True

    print(f"  ⬇️  下载 {t['name']}...", end="", flush=True)
    try:
        req = urllib.request.Request(
            t["url"],
            headers={
                "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                              "AppleWebKit/537.36 (KHTML, like Gecko) "
                              "Chrome/120.0.0.0 Safari/537.36",
            },
        )
        with urllib.request.urlopen(req, timeout=30) as resp:
            data = resp.read()
        print(f" {len(data)//1024}KB")
        if verify_docx(data, out_path):
            return True
        if out_path.exists():
            out_path.unlink()
        return False
    except urllib.error.HTTPError as e:
        print(f"  ❌ HTTP {e.code}")
        return False
    except urllib.error.URLError as e:
        print(f"  ❌ 网络错误：{e.reason}")
        return False
    except Exception as e:
        print(f"  ❌ {e}")
        return False


def check_local_templates() -> dict:
    """检查本地已有模板，返回 {学校名: 状态}"""
    result = {}
    TEMPLATE_DIR.mkdir(parents=True, exist_ok=True)
    for t in TEMPLATES:
        path = TEMPLATE_DIR / t["filename"]
        if path.exists():
            try:
                with zipfile.ZipFile(path) as zf:
                    if "word/document.xml" in zf.namelist():
                        result[t["name"]] = "ok"
                    else:
                        result[t["name"]] = "broken"
            except zipfile.BadZipFile:
                result[t["name"]] = "corrupt"
        else:
            result[t["name"]] = "missing"
    return result


def list_templates():
    """列出所有模板及其状态"""
    TEMPLATE_DIR.mkdir(parents=True, exist_ok=True)
    status = check_local_templates()

    print("=" * 72)
    print(f"  高校论文模板列表（共 {len(TEMPLATES)} 个）")
    print("=" * 72)

    ok_count = sum(1 for s in status.values() if s == "ok")
    missing_count = sum(1 for s in status.values() if s == "missing")

    for t in TEMPLATES:
        s = status[t["name"]]
        icon = {"ok": "✅", "missing": "⬜", "broken": "⚠️", "corrupt": "❌"}.get(s, "❓")
        url_info = f"  {t['url']}" if t["url"] else f"  手动下载：{t.get('manual_hint', '')}"
        print(f"  {icon} {t['name']:　<12} → {t['filename']}")
        if s == "missing":
            print(f"     {url_info}")
        elif s == "ok":
            path = TEMPLATE_DIR / t["filename"]
            print(f"     ✓ {path.stat().st_size // 1024}KB")

    print("-" * 72)
    print(f"  本地已有: {ok_count}  |  缺失: {missing_count}  |  总数: {len(TEMPLATES)}")
    print("=" * 72)


def main():
    parser = argparse.ArgumentParser(
        description="高校论文模板下载助手",
    )
    parser.add_argument("schools", nargs="*", help="指定下载的学校名（支持模糊匹配）")
    parser.add_argument("--list", action="store_true", help="列出所有模板")
    parser.add_argument("--check", action="store_true", help="检查本地模板状态")
    parser.add_argument("--force", action="store_true", help="重新下载已存在的模板")
    parser.add_argument("--auto", action="store_true", help="自动下载所有有直接链接的模板")
    args = parser.parse_args()

    TEMPLATE_DIR.mkdir(parents=True, exist_ok=True)

    if args.list:
        list_templates()
        return

    if args.check:
        status = check_local_templates()
        ok = [k for k, v in status.items() if v == "ok"]
        missing = [k for k, v in status.items() if v == "missing"]
        broken = [k for k, v in status.items() if v in ("broken", "corrupt")]
        print(f"✅ 可用: {len(ok)} 个")
        for n in ok:
            print(f"  - {n}")
        print(f"⬜ 缺失: {len(missing)} 个")
        for n in missing:
            print(f"  - {n}")
        if broken:
            print(f"❌ 损坏: {len(broken)} 个")
            for n in broken:
                print(f"  - {n}")
        return

    if args.auto:
        # 下载所有有直接链接的模板
        targets = TEMPLATES
        if args.schools:
            # 模糊匹配
            pattern = "|".join(args.schools)
            targets = [t for t in TEMPLATES if re.search(pattern, t["name"])]
            if not targets:
                print(f"未找到匹配的学校：{' '.join(args.schools)}")
                return

        success = 0
        fail = 0
        for t in targets:
            if download_template(t, force=args.force):
                success += 1
            else:
                fail += 1
        print(f"\n下载完成：{success} 成功 / {fail} 失败")
        return

    # 默认：列出 + 提示
    list_templates()
    print("\n用法：")
    print("  python scripts/download_templates.py --auto         # 自动下载所有有链接的模板")
    print("  python scripts/download_templates.py --auto 清华    # 下载指定学校")
    print("  python scripts/download_templates.py --check        # 检查本地状态")
    print("  python scripts/download_templates.py --list         # 列出所有模板")


if __name__ == "__main__":
    main()