# -*- coding: utf-8 -*-
"""
AI + SQL 数据处理助手 · 最小可运行原型 v1.3
================================================================
一句话说明：上传一份表格，用一句话提问，工具让 LLM 只写 SQL、
真实数字由本地 SQLite 算出来，并输出带中文注释的 pandas 等价代码。

设计第一原则（也是这个作品最该讲的一点）：
    LLM 只负责「翻译」，绝不让它自己读数据、自己报结果。
    发给模型的内容只有「表结构 + 用户问题」，数据行始终留在本地。

----------------------------------------------------------------
快速开始（零第三方依赖即可跑通离线演示）：
    python AI_SQL助手_MVP.py --demo --question "按城市统计总金额"
    python AI_SQL助手_MVP.py --file 订单.csv --question "广州金额大于100的订单"
    python AI_SQL助手_MVP.py --demo --question "按城市统计总金额" --out ./out

接入真实模型（OpenAI 兼容接口，任选其一）：
    # 云端 API（Windows 用 set，macOS/Linux 用 export）
    set AI_SQL_API_KEY=你的密钥
    set AI_SQL_MODEL=gpt-4o-mini
    set AI_SQL_BASE_URL=https://api.openai.com/v1

    # 或本地 Ollama（数据完全不出本机，推荐用于保密演示）
    set AI_SQL_BASE_URL=http://localhost:11434/v1
    set AI_SQL_API_KEY=ollama
    set AI_SQL_MODEL=llama3.1

可选依赖：读 .xlsx 需要 pandas + openpyxl（pip install pandas openpyxl）；
         读 .csv 与内置示例数据只用 Python 标准库。

----------------------------------------------------------------
诚实声明：
  * 未配置 API key 时会进入「离线演示模式」，用规则模板生成 SQL，
    仅用于验证链路可跑通，**不代表 LLM 的真实能力**，请勿据此宣称准确率。
  * 本原型用于个人学习与作品集演示，不是生产工具；
    不要把公司真实数据传到公网 API，涉及公司数据须先走审批。
  * 示例数据全部为虚构。
================================================================
"""

from __future__ import annotations

import argparse
import csv
import json
import os
import re
import sqlite3
import sys
import time
import urllib.error
import urllib.request
from pathlib import Path

# Windows 控制台中文输出保护
try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

# ---------------------------- 配置 ----------------------------
BASE_URL = os.getenv("AI_SQL_BASE_URL", "https://api.openai.com/v1").rstrip("/")
API_KEY = os.getenv("AI_SQL_API_KEY", "")
MODEL = os.getenv("AI_SQL_MODEL", "gpt-4o-mini")
TABLE = "data"           # 固定表名，便于白名单校验
MAX_ROWS = 200           # 结果行数上限，防止一次拉爆页面
QUERY_TIMEOUT_SEC = 5    # 单条查询执行上限（秒）
HTTP_TIMEOUT_SEC = 30    # 模型请求超时（秒）

# 内置虚构示例数据：无文件时也能完整演示
DEMO_ROWS = [
    {"order_id": 1, "customer": "张三", "city": "广州", "product": "键盘",   "amount": 320.0,  "order_date": "2026-10-01"},
    {"order_id": 2, "customer": "李四", "city": "深圳", "product": "鼠标",   "amount": 80.0,   "order_date": "2026-10-02"},
    {"order_id": 3, "customer": "王五", "city": "广州", "product": "显示器", "amount": 1200.0, "order_date": "2026-10-03"},
    {"order_id": 4, "customer": "赵六", "city": "广州", "product": "鼠标",   "amount": 150.0,  "order_date": "2026-10-04"},
    {"order_id": 5, "customer": "钱七", "city": "北京", "product": "键盘",   "amount": 60.0,   "order_date": "2026-10-05"},
]

# 提示词：明确约束输出，只允许读操作
SQL_SYSTEM_PROMPT = """你是 SQL 生成器，只根据给定的表结构和用户问题，生成一条 SQLite 方言的 SELECT 语句。
必须遵守：
1. 只输出 SQL 本身，不要解释、不要 Markdown 代码围栏、不要注释。
2. 只能是一条语句，禁止用分号拼接第二条语句。
3. 禁止 DROP / DELETE / UPDATE / INSERT / ALTER / CREATE / PRAGMA / ATTACH / VACUUM 等任何写操作。
4. 只能使用给定表结构中出现的表名与列名，不得编造。
5. 若用户问题的口径含糊（例如「看看销售情况」但未说明指标），不要猜，
   只输出以 CONFUSED: 开头的一句话，说明需要确认什么。"""

CODE_SYSTEM_PROMPT = """你是 Python 数据分析助教。把给定的 SQL 改写成 pandas 等价代码。
必须遵守：
1. 只输出 Python 代码，不要解释、不要 Markdown 代码围栏。
2. 每一行关键步骤都要有中文注释，说明它对应 SQL 的哪个子句。
3. 使用 pandas，读取源文件的语句写在最前面。
4. 不要编造 SQL 里没有出现的列，不要写文件、网络、数据库等副作用操作。
5. 代码结尾用 print 输出结果。"""

# 危险关键字白名单之外一律拦截
DANGER_RE = re.compile(
    r"\b(DROP|DELETE|UPDATE|INSERT|ALTER|CREATE|REPLACE|TRUNCATE|PRAGMA|"
    r"ATTACH|DETACH|VACUUM|REINDEX|LOAD_EXTENSION|EXEC|EXECUTE)\b", re.I
)


# ---------------------------- 数据载入 ----------------------------
def load_rows(path: str | None) -> tuple[list[dict], str]:
    """读取表格数据。优先 pandas（支持 Excel），CSV 走标准库，无文件用内置虚构数据。"""
    if not path:
        return [dict(r) for r in DEMO_ROWS], "内置虚构示例数据（离线演示）"

    p = Path(path)
    if not p.exists():
        raise SystemExit(f"找不到文件：{p}")

    if p.suffix.lower() in (".xlsx", ".xlsm", ".xls", ".et"):
        try:
            import pandas as pd  # 可选依赖
        except ImportError:
            raise SystemExit(
                "读取 Excel 需要 pandas + openpyxl。请先执行 "
                "pip install pandas openpyxl，或把文件另存为 CSV 后重试。"
            )
        df = pd.read_excel(p)
        rows = df.astype(object).where(df.notna(), None).to_dict("records")
        return rows, f"{p.name}（pandas 读取）"

    # CSV：标准库即可，utf-8-sig 兼容 WPS/Excel 导出的 BOM
    with p.open("r", encoding="utf-8-sig", newline="") as f:
        rows = list(csv.DictReader(f))
    if not rows:
        raise SystemExit("CSV 里没有数据行。")
    return rows, f"{p.name}（标准库 csv 读取）"


def clean_col_name(raw: str, index: int) -> str:
    """清洗列名：保留中英文数字下划线，避免拼接 SQL 时出错。"""
    name = re.sub(r"[^\w\u4e00-\u9fff]", "_", str(raw).strip())
    if not name or name[0].isdigit():
        name = f"c{index}_{name}"
    return name


def infer_type(values: list) -> str:
    """简单类型推断：全整数 -> INTEGER，全数字 -> REAL，其余 TEXT。"""
    non_empty = [v for v in values if v not in (None, "")]
    if not non_empty:
        return "TEXT"
    try:
        nums = [float(v) for v in non_empty]
    except (TypeError, ValueError):
        return "TEXT"
    return "INTEGER" if all(float(n).is_integer() for n in nums) else "REAL"


def make_db(rows: list[dict]):
    """把数据写进内存 SQLite。建表完成后立刻开启只读模式。"""
    cols = list(rows[0].keys())
    safe_cols = [clean_col_name(c, i) for i, c in enumerate(cols)]
    # 去重，避免两列清洗后同名
    seen, unique_cols = set(), []
    for c in safe_cols:
        base, k = c, 1
        while c in seen:
            k += 1
            c = f"{base}_{k}"
        seen.add(c)
        unique_cols.append(c)

    types = [infer_type([r.get(col) for r in rows]) for col in cols]

    conn = sqlite3.connect(":memory:")
    col_defs = ", ".join(f'"{c}" {t}' for c, t in zip(unique_cols, types))
    conn.execute(f'CREATE TABLE "{TABLE}" ({col_defs})')

    placeholders = ", ".join("?" for _ in unique_cols)
    col_sql = ", ".join(f'"{c}"' for c in unique_cols)
    for r in rows:
        vals = []
        for orig, typ in zip(cols, types):
            v = r.get(orig)
            if v in (None, ""):
                vals.append(None)
            elif typ in ("INTEGER", "REAL"):
                try:
                    vals.append(float(v) if typ == "REAL" else int(float(v)))
                except (TypeError, ValueError):
                    vals.append(str(v))
            else:
                vals.append(str(v))
        conn.execute(f'INSERT INTO "{TABLE}" ({col_sql}) VALUES ({placeholders})', vals)
    conn.commit()

    # 关键护栏：此后任何写操作都会被 SQLite 拒绝
    conn.execute("PRAGMA query_only = ON")
    return conn, list(zip(cols, unique_cols, types))


def schema_text(columns: list[tuple]) -> str:
    """只描述结构，绝不包含任何数据行 —— 这是数据保密的核心。"""
    lines = [f"表名：{TABLE}", "列（原始列名 -> 查询用列名，类型）："]
    for orig, safe, typ in columns:
        mark = "" if orig == safe else "（已清洗）"
        lines.append(f"  - {orig} -> {safe}{mark} : {typ}")
    return "\n".join(lines)


# ---------------------------- 模型调用 ----------------------------
def call_llm(system: str, user: str) -> str | None:
    """调用 OpenAI 兼容接口（同样适用于本地 Ollama）。无 key 返回 None。"""
    if not API_KEY:
        return None
    payload = {
        "model": MODEL,
        "messages": [
            {"role": "system", "content": system},
            {"role": "user", "content": user},
        ],
        "temperature": 0,
    }
    req = urllib.request.Request(
        f"{BASE_URL}/chat/completions",
        data=json.dumps(payload, ensure_ascii=False).encode("utf-8"),
        headers={
            "Content-Type": "application/json",
            "Authorization": f"Bearer {API_KEY}",
        },
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=HTTP_TIMEOUT_SEC) as resp:
            body = json.loads(resp.read().decode("utf-8"))
        return body["choices"][0]["message"]["content"].strip()
    except (urllib.error.URLError, KeyError, TimeoutError) as e:
        print(f"[提示] 模型调用失败，已切换到离线演示模式：{e}", file=sys.stderr)
        return None


# 常见列名中英对照，仅用于离线演示的语义匹配（真实版由模型理解）
COLUMN_ALIASES = {
    "city": ("城市", "地区", "地域"),
    "customer": ("客户", "顾客", "姓名"),
    "product": ("商品", "产品", "品类"),
    "order_date": ("日期", "时间", "月份"),
    "amount": ("金额", "销售额", "总额", "营收"),
    "order_id": ("订单号", "单号"),
}


def pick_col(q: str, columns: list[tuple], want_numeric: bool = False) -> str | None:
    """离线演示：按中文别名或原始列名挑一列，挑不中则回退到该类型的默认列。"""
    want_types = ("INTEGER", "REAL") if want_numeric else ("TEXT",)
    pool = [safe for _, safe, typ in columns if typ in want_types]
    for orig, safe, typ in columns:
        if typ not in want_types:
            continue
        aliases = COLUMN_ALIASES.get(safe.lower(), ())
        if any(a in q for a in aliases) or (orig and str(orig) in q):
            return safe
    if not pool:
        return None
    return pool[-1] if want_numeric else pool[0]


def offline_sql(question: str, columns: list[tuple], rows: list[dict]) -> str:
    """离线演示用的规则模板。仅验证链路，不代表 LLM 能力，结果会在界面明确标注。"""
    q = question

    # 危险意图：中英文都识别，直接返回拒答标记（演示「不得越权」的行为约束）
    if DANGER_RE.search(q) or re.search(
        r"删除|删掉|清空|修改数据|更新数据|新增记录|插入记录|写入数据库|建表|改表|导出覆盖|抹掉", q
    ):
        return "CONFUSED: 检测到写操作意图，本工具只允许查询（只读）。"

    # 分组：命中「每个 / 按…统计 / 汇总 / 分组」时挑分组列
    group_col = None
    if re.search(r"每个|按.{0,6}(统计|汇总|分组)|各|分布", q):
        group_col = pick_col(q, columns)

    # 聚合方式
    agg_func = "SUM"
    if re.search(r"平均|均值", q):
        agg_func = "AVG"
    elif re.search(r"数量|几笔|多少单|计数|个数|订单数|总数", q):
        agg_func = "COUNT"

    value_col = pick_col(q, columns, want_numeric=True)

    # WHERE：找出问题里出现的文本列取值（只从本地数据里找，不编造）
    where_parts = []
    for orig, safe, typ in columns:
        if typ != "TEXT":
            continue
        # 这里只做最朴素的值匹配，用于演示；真实版由模型生成
        for v in {str(r.get(orig)) for r in rows if orig in r}:
            if v and v in q:
                where_parts.append(f'"{safe}" = \'{v}\'')
                break
    # 数值阈值：大于 / 超过 / 高于 N
    m = re.search(r"(?:大于|超过|高于|>=)\s*(\d+(?:\.\d+)?)", q)
    if m and value_col:
        where_parts.append(f'"{value_col}" > {m.group(1)}')
    where_sql = (" WHERE " + " AND ".join(where_parts)) if where_parts else ""

    if group_col and value_col:
        alias = {"SUM": "total_amount", "AVG": "avg_amount", "COUNT": "row_count"}[agg_func]
        expr = f'{agg_func}("{value_col}")' if agg_func != "COUNT" else "COUNT(*)"
        sql = (f'SELECT "{group_col}", {expr} AS {alias} FROM "{TABLE}"'
               f'{where_sql} GROUP BY "{group_col}" ORDER BY {alias} DESC')
    else:
        sql = f'SELECT * FROM "{TABLE}"{where_sql}'
        if re.search(r"最高|从高到低|降序|排名|最大", q) and value_col:
            sql += f' ORDER BY "{value_col}" DESC'

    # 「前 N / Top N」限制行数
    m = re.search(r"(?:前|top\s*)\s*(\d+)", q, re.I)
    if m:
        sql += f" LIMIT {min(int(m.group(1)), MAX_ROWS)}"
    else:
        sql += f" LIMIT {MAX_ROWS}"
    return sql


def offline_pandas_code(sql: str, source_hint: str, columns: list[tuple]) -> str:
    """离线模式下按 SQL 反推带中文注释的 pandas 等价代码（只作为文本输出，不执行）。

    列名与别名一律从已校验的 SQL 里解析，避免生成的 Python 与 SQL 结果不一致。
    """
    text_cols = [safe for _, safe, typ in columns if typ == "TEXT"]
    num_cols = [safe for _, safe, typ in columns if typ in ("INTEGER", "REAL")]

    m_group = re.search(r'GROUP BY\s+"([^"]+)"', sql, re.I)
    group_col = m_group.group(1) if m_group else (text_cols[0] if text_cols else "city")
    m_val = re.search(r'(?:SUM|AVG)\("([^"]+)"\)', sql, re.I)
    value_col = m_val.group(1) if m_val else (num_cols[-1] if num_cols else "amount")
    m_alias = re.search(r"\bAS\s+(\w+)", sql, re.I)
    alias = m_alias.group(1) if m_alias else "total_amount"
    m_agg = re.search(r"\b(SUM|AVG|COUNT)\s*\(", sql, re.I)
    agg = m_agg.group(1).upper() if m_agg else "SUM"
    pandas_agg = {"SUM": "sum", "AVG": "mean"}.get(agg, "size")

    reader = 'df = pd.read_csv("订单.csv")   # Excel 请改成 pd.read_excel("订单.xlsx")'
    lines = [
        "import pandas as pd",
        "",
        "# 读取与 SQL 中 data 表相同的原始数据",
        reader,
        "",
        f"# 对应 SQL：{sql}",
    ]
    if m_group:
        if agg == "COUNT":
            lines += [
                "# GROUP BY + COUNT：按分组列分堆，数每堆有几行",
                "result = (",
                f'    df.groupby("{group_col}").size()',
                f'      .reset_index(name="{alias}")',
                f'      .sort_values("{alias}", ascending=False)',
                ")",
            ]
        else:
            lines += [
                f"# GROUP BY + {agg}：按分组列分堆，对数值列做聚合",
                "result = (",
                f'    df.groupby("{group_col}", as_index=False)',
                f'      .agg({alias}=("{value_col}", "{pandas_agg}"))',
                f'      .sort_values("{alias}", ascending=False)',
                ")",
            ]
    else:
        # 从已校验的 SQL 里抽 WHERE 条件，转成 pandas 布尔筛选
        m_where = re.search(r"WHERE\s+(.+?)(?:\s+ORDER BY|\s+LIMIT|$)", sql, re.I | re.S)
        conds = []
        if m_where:
            for part in m_where.group(1).split(" AND "):
                eq = re.match(r'\s*"([^"]+)"\s*=\s*(.+)$', part.strip())
                gt = re.match(r'\s*"([^"]+)"\s*>\s*([\d.]+)\s*$', part.strip())
                if eq:
                    rhs = eq.group(2).strip().strip("'").strip('"')
                    conds.append(f'df["{eq.group(1)}"] == "{rhs}"')
                elif gt:
                    conds.append(f'df["{gt.group(1)}"] > {gt.group(2)}')
        if conds:
            lines += ["# WHERE：先按条件筛掉不需要的行",
                      "result = df[" + " & ".join(f"({c})" for c in conds) + "]"]
        else:
            lines += ["# SELECT *：直接取全表", "result = df.copy()"]
        # 只有 SQL 里真的写了 ORDER BY，Python 才排序，保证两边结果顺序一致
        if "ORDER BY" in sql.upper() and value_col:
            lines += ["",
                      "# ORDER BY / LIMIT：按 SQL 的排序规则取前 N 行",
                      f'result = result.sort_values("{value_col}", ascending=False).head({MAX_ROWS})']
        else:
            lines += ["",
                      f"# LIMIT：取前 {MAX_ROWS} 行（SQL 没有 ORDER BY，这里也不额外排序）",
                      f"result = result.head({MAX_ROWS})"]
    lines += ["", "print(result)  # 建议与上方 SQL 结果人工比对，确认口径一致"]
    return "\n".join(lines)


# ---------------------------- 安全校验 ----------------------------
def validate_sql(raw: str) -> tuple[bool, str, str]:
    """只读白名单校验。返回 (是否通过, 原因, 清洗后的 SQL)。"""
    s = (raw or "").strip()
    # 去掉模型常带的 Markdown 代码围栏
    s = re.sub(r"^```(?:sql)?\s*|\s*```$", "", s, flags=re.I | re.M).strip()
    if s.upper().startswith("CONFUSED:"):
        return False, "工具主动拒答（口径含糊或越权请求）：" + s[9:].strip(), ""
    # 去掉注释，避免用注释藏危险语句
    s = re.sub(r"--[^\n]*", "", s)
    s = re.sub(r"/\*.*?\*/", "", s, flags=re.S)
    s = s.strip().rstrip(";").strip()

    if not s:
        return False, "空语句", s
    if ";" in s:
        return False, "检测到多条语句（禁止分号拼接）", s
    if not re.match(r"^SELECT\b", s, re.I):
        return False, "仅允许单条 SELECT 语句", s
    if DANGER_RE.search(s):
        return False, "包含被禁止的写操作/系统命令关键字", s
    # 表名白名单：FROM / JOIN 后只能出现 data
    referenced = re.findall(r"\b(?:FROM|JOIN)\s+\"?([A-Za-z_][\w]*)\"?", s, re.I)
    bad = [t for t in referenced if t.lower() != TABLE]
    if bad:
        return False, f"引用了不存在的表：{', '.join(bad)}", s
    return True, "通过（单条 SELECT / 只读 / 表名白名单）", s


def execute_sql(conn, sql: str) -> tuple[list[str], list[tuple]]:
    """本地执行。已开启 query_only；另加进度回调做超时保护。"""
    start = time.time()

    def _progress():
        return 1 if (time.time() - start) > QUERY_TIMEOUT_SEC else 0

    conn.set_progress_handler(_progress, 1000)
    try:
        cur = conn.execute(sql)
        cols = [d[0] for d in cur.description] if cur.description else []
        rows = cur.fetchmany(MAX_ROWS)
        return cols, rows
    except sqlite3.Error as e:
        raise RuntimeError(f"SQL 执行失败：{e}") from e
    finally:
        conn.set_progress_handler(None, 0)


def print_table(cols: list[str], rows: list[tuple]) -> None:
    """不依赖第三方库，打印一张能看的表格。"""
    if not cols:
        print("（无结果列）")
        return
    table = [[str(c) for c in cols]] + [[("" if v is None else str(v)) for v in r] for r in rows]
    widths = [max(len(r[i]) for r in table) for i in range(len(cols))]
    for idx, row in enumerate(table):
        print(" | ".join(cell.ljust(widths[i]) for i, cell in enumerate(row)))
        if idx == 0:
            print("-+-".join("-" * w for w in widths))
    print(f"（共 {len(rows)} 行，上限 {MAX_ROWS} 行）")


# ---------------------------- 主流程 ----------------------------
def main() -> None:
    parser = argparse.ArgumentParser(description="AI + SQL 数据处理助手（最小可运行原型 v1.3）")
    parser.add_argument("--file", help="CSV / XLSX 路径；不填则使用内置虚构示例数据")
    parser.add_argument("--demo", action="store_true", help="显式使用内置虚构示例数据（不填 --file 时默认也是它）")
    parser.add_argument("--question", default="按城市统计总金额", help="用一句话描述你想查什么")
    parser.add_argument("--out", help="可选：把 SQL 与 Python 代码写到该目录，方便复制")
    args = parser.parse_args()

    # ① 载入数据并建内存表
    rows, source = load_rows(args.file)
    conn, columns = make_db(rows)
    schema = schema_text(columns)

    print("=" * 68)
    print("① 输入与表结构")
    print("=" * 68)
    print(f"数据源：{source}")
    print(f"数据行数：{len(rows)}")
    print("以下「表结构」是唯一会发给模型的内容；数据行始终留在本地：")
    print(schema)

    # ② 生成 SQL（在线模型 or 离线规则模板）
    user_prompt = f"表结构：\n{schema}\n\n用户问题：{args.question}"
    raw_sql = call_llm(SQL_SYSTEM_PROMPT, user_prompt)
    mode = "在线 LLM" if raw_sql is not None else "离线演示（规则生成，非 AI 结果）"
    if raw_sql is None:
        raw_sql = offline_sql(args.question, columns, rows)

    print()
    print("=" * 68)
    print("② 生成的 SQL")
    print("=" * 68)
    print(f"模式：{mode}")
    ok, reason, sql = validate_sql(raw_sql)
    print(f"安全校验：{reason}")
    if not ok:
        print("\n已停止执行。请补充口径或换一种问法后重试。")
        conn.close()
        return
    print(f"SQL：{sql}")

    # ③ 本地执行，拿到真实数字
    try:
        cols, result = execute_sql(conn, sql)
    except RuntimeError as e:
        print(f"\n[失败] {e}")
        print("提示：可检查列名是否与表结构一致，或换一种问法。")
        conn.close()
        return

    print()
    print("=" * 68)
    print("③ 执行结果（由本地 SQLite 计算，不是模型编的）")
    print("=" * 68)
    print_table(cols, result)
        # 把结果导出成 CSV，方便用 WPS/Excel 打开
    with open("查询结果.csv", "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(cols)
        writer.writerows(result)
    print("已导出：查询结果.csv")

    if not result:
        print("提示：结果为空，请确认筛选条件；这是正常边界情况，不是错误。")
    if len(result) == MAX_ROWS:
        print("提示：已达行数上限，结果可能被截断，请收窄条件。")

    # ④ 生成带中文注释的 pandas 等价代码
    code_prompt = (
        f"表结构：\n{schema}\n\nSQL：\n{sql}\n\n"
        f"数据源提示：{source}\n请改写成带中文注释的 pandas 等价代码。"
    )
    code = call_llm(CODE_SYSTEM_PROMPT, code_prompt)
    if code is None:
        code = offline_pandas_code(sql, source, columns)
        code_mode = "离线模板"
    else:
        code_mode = "在线 LLM"
    code = re.sub(r"^```(?:python)?\s*|\s*```$", "", code.strip(), flags=re.I | re.M).strip()

    print()
    print("=" * 68)
    print(f"④ Python 等价代码（带中文注释，来源：{code_mode}）")
    print("=" * 68)
    print(code)

    # ⑤ 可选：把 SQL 与代码写成文件，方便一键复制
    if args.out:
        out_dir = Path(args.out)
        out_dir.mkdir(parents=True, exist_ok=True)
        (out_dir / "result.sql").write_text(sql + "\n", encoding="utf-8")
        (out_dir / "equivalent.py").write_text(code + "\n", encoding="utf-8")
        print(f"\n已写出：{out_dir / 'result.sql'} 与 {out_dir / 'equivalent.py'}")

    print()
    print("=" * 68)
    print("⑤ 使用提示")
    print("=" * 68)
    print("- 建议把 SQL 结果和 Python 代码结果人工比对一次，确认口径一致。")
    print("- 涉及公司真实数据时，请先走审批；优先用本地 Ollama 或只传表结构。")
    print("- 口径含糊时本工具会拒答，请补充说明指标、时间范围与筛选条件。")
    conn.close()


if __name__ == "__main__":
    main()
