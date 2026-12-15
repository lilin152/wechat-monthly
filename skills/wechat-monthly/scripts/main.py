from __future__ import annotations

import argparse
import html
import re
import sys
from dataclasses import dataclass
from datetime import date, datetime
from html.parser import HTMLParser
from pathlib import Path


import xlrd
import xlwt
from openpyxl import load_workbook
from collections import Counter
from calendar import monthrange
@dataclass
class MonthlyResult:
    month: str
    month_end: date
    follower_net: int | None
    follower_total: int | None
    posts: int
    original_posts: int | None
    annual_papers: int | None
    nonannual_papers: int | None
    reading_total: int
    rough_readers: int
    avg_reading_total: float | None
    avg_rough_readers: float | None
    article_count: int | None
    article_match_status: str
    source_files: list[str]
    daily_reading: list[dict]
    daily_metrics: list[dict]
    source_rank: list[dict]
    articles: list[dict]


class SimpleHtmlTableParser(HTMLParser):
    """Read the simple WeChat-export HTML table disguised as .xls."""

    def __init__(self) -> None:
        super().__init__()
        self.rows: list[list[str]] = []
        self._row: list[str] | None = None
        self._cell: list[str] | None = None

    def handle_starttag(self, tag, attrs):
        tag = tag.lower()
        if tag == "tr":
            self._row = []
        elif tag in {"th", "td"} and self._row is not None:
            self._cell = []

    def handle_data(self, data):
        if self._cell is not None:
            self._cell.append(data)

    def handle_endtag(self, tag):
        tag = tag.lower()
        if tag in {"th", "td"} and self._cell is not None and self._row is not None:
            value = html.unescape("".join(self._cell)).replace("\xa0", " ").strip()
            self._row.append(re.sub(r"\s+", " ", value))
            self._cell = None
        elif tag == "tr" and self._row is not None:
            if self._row:
                self.rows.append(self._row)
            self._row = None


def normalize_text(value) -> str:
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value).replace("\xa0", " ")).strip()


def parse_int(value) -> int | None:
    if value in (None, ""):
        return None
    try:
        return int(float(str(value).replace(",", "").strip()))
    except (TypeError, ValueError):
        return None


def parse_date(value) -> date | None:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = normalize_text(value)
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            pass
    return None


def find_input_files(month_dir: Path) -> tuple[Path, Path]:
    tendency = sorted(month_dir.rglob("tendency*.xls"))
    users = sorted(month_dir.rglob("user_analysis.xls"))
    if not tendency:
        raise FileNotFoundError("未找到 tendency*.xls 趋势数据文件。")
    if not users:
        raise FileNotFoundError("未找到 user_analysis.xls 用户增长文件。")
    if len(tendency) != 1 or len(users) != 1 or tendency[0].parent != users[0].parent:
        raise ValueError("请选择单个月份，确保两份导出文件在同一目录且各一份。")
    return tendency[0], users[0]


def parse_tendency(path: Path):
    book = xlrd.open_workbook(path, formatting_info=False)
    sheet = book.sheet_by_index(0)
    daily_reading: list[dict] = []
    daily_metrics: list[dict] = []
    source_rank: list[dict] = []

    # The WeChat export contains three side-by-side tables. Columns are 0-based.
    for r in range(3, sheet.nrows):
        d = parse_date(sheet.cell_value(r, 1) if sheet.ncols > 1 else None)
        if d:
            channel = normalize_text(sheet.cell_value(r, 2))
            readers = parse_int(sheet.cell_value(r, 3))
            if readers is not None:
                daily_reading.append({"日期": d, "渠道": channel, "阅读人数": readers})

        md = parse_date(sheet.cell_value(r, 5) if sheet.ncols > 5 else None)
        if md:
            daily_metrics.append({
                "日期": md,
                "分享人数": parse_int(sheet.cell_value(r, 6)),
                "跳转阅读原文人数": parse_int(sheet.cell_value(r, 7)),
                "微信收藏人数": parse_int(sheet.cell_value(r, 8)),
                "发表篇数": parse_int(sheet.cell_value(r, 9)),
            })

        channel = normalize_text(sheet.cell_value(r, 11) if sheet.ncols > 11 else None)
        pub_date = normalize_text(sheet.cell_value(r, 12) if sheet.ncols > 12 else None)
        title = normalize_text(sheet.cell_value(r, 13) if sheet.ncols > 13 else None)
        readers = parse_int(sheet.cell_value(r, 14) if sheet.ncols > 14 else None)
        if channel and title and readers is not None:
            source_rank.append({
                "传播渠道": channel,
                "发表日期": pub_date,
                "内容标题": title,
                "阅读人数": readers,
                "阅读人数占比": float(sheet.cell_value(r, 15)) if sheet.ncols > 15 and sheet.cell_value(r, 15) not in ("", None) else None,
            })

    if not daily_reading or not daily_metrics:
        raise ValueError(f"趋势文件结构无法识别：{path.name}")
    dates = [x["日期"] for x in daily_reading]
    return daily_reading, daily_metrics, source_rank, min(dates), max(dates)


def parse_user_growth(path: Path):
    parser = SimpleHtmlTableParser()
    parser.feed(path.read_text(encoding="utf-8", errors="replace"))
    rows = []
    for row in parser.rows:
        if len(row) < 5:
            continue
        d = parse_date(row[0])
        if d and all(parse_int(v) is not None for v in row[1:5]):
            rows.append({
                "日期": d,
                "新关注人数": parse_int(row[1]),
                "取消关注人数": parse_int(row[2]),
                "净增关注人数": parse_int(row[3]),
                "累积关注人数": parse_int(row[4]),
            })
    if not rows:
        raise ValueError(f"用户增长文件结构无法识别：{path.name}")
    return rows


def load_articles(path: Path, month: str) -> list[dict]:
    # Some workbooks produced by Excel have no cached dimensions in read-only
    # mode.  This is a small reference workbook, so use normal mode for a
    # reliable max_row/max_column and preserve the same values.
    book = load_workbook(path, data_only=True, read_only=False)
    sheet = book.active
    headers = [normalize_text(sheet.cell(1, c).value) for c in range(1, sheet.max_column + 1)]
    required = ["推送时间", "栏目", "标题", "是否原创", "制作"]
    missing = [x for x in required if x not in headers]
    if missing:
        raise ValueError(f"文章列表缺少字段：{', '.join(missing)}")
    idx = {name: headers.index(name) + 1 for name in headers}
    result = []
    # Keep records with the same date/title when their metadata differs. For
    # example, an original marker can differ between two source rows. Only an
    # exact duplicate row is removed.
    seen_full = set()
    for r in range(2, sheet.max_row + 1):
        d = parse_date(sheet.cell(r, idx["推送时间"]).value)
        if not d or d.strftime("%Y-%m") != month:
            continue
        title = normalize_text(sheet.cell(r, idx["标题"]).value)
        production = normalize_text(sheet.cell(r, idx["制作"]).value)
        original = normalize_text(sheet.cell(r, idx["是否原创"]).value)
        category = normalize_text(sheet.cell(r, idx["栏目"]).value)
        remark = normalize_text(sheet.cell(r, idx.get("备注", idx["标题"])).value) if "备注" in idx else ""
        full_key = (d.isoformat(), category, title, original, production, remark)
        if full_key in seen_full:
            continue
        seen_full.add(full_key)
        paper_marked = "论文选编：√" in production or "论文选编:√" in production
        year_match = re.search(r"(20\d{2})\s*[.]\s*No[.．]", title, re.IGNORECASE)
        paper_year = int(year_match.group(1)) if year_match else None
        result.append({
            "序号": len(result) + 1,
            "推送时间": d,
            "栏目": category,
            "标题": title,
            "是否原创": original,
            "论文选编": "是" if paper_marked else "否",
            "论文年份": paper_year,
            "备注": remark,
        })
    return result


def find_article_file(month_dir: Path) -> Path | None:
    root = resolve_month_root(month_dir)
    year = root.name.split(".")[0]
    for parent in (root, root.parent):
        matches = [p for p in parent.glob(f"{year}文章列表*.xlsx") if p.is_file()]
        if len(matches) == 1:
            return matches[0]
        if matches:
            break
    return None


def build_result(month_dir: Path, article_path: Path | None = None) -> MonthlyResult:
    tendency_path, user_path = find_input_files(month_dir)
    daily_reading, daily_metrics, source_rank, first_day, last_day = parse_tendency(tendency_path)
    growth = parse_user_growth(user_path)
    month = last_day.strftime("%Y-%m")
    articles = load_articles(article_path, month) if article_path else []

    all_rows = [x for x in daily_reading if x["渠道"] == "全部"]
    days = {last_day.replace(day=i) for i in range(1, monthrange(last_day.year, last_day.month)[1]+1)}
    for label, rows in [("阅读", all_rows), ("发表", daily_metrics), ("用户增长", growth)]:
        if Counter(x["日期"] for x in rows) != Counter(days):
            raise ValueError(f"{label}日期缺失、重复或跨月，请重新导出整月。")
        rows.sort(key=lambda x: x["日期"])
    if any(x["发表篇数"] is None for x in daily_metrics):
        raise ValueError("缺少发表篇数")
    reading_total = sum(x["阅读人数"] for x in all_rows)
    top_all = [x for x in source_rank if x["传播渠道"] == "全部"]
    top_all = sorted(top_all, key=lambda x: x["阅读人数"], reverse=True)[:10]
    if not top_all and reading_total:
        raise ValueError("来源排行缺少全部渠道")
    rough_readers = sum(x["阅读人数"] for x in top_all)
    posts = sum(x.get("发表篇数") or 0 for x in daily_metrics)

    month_growth = [x for x in growth if x["日期"].strftime("%Y-%m") == month]
    follower_net = sum(x["净增关注人数"] for x in month_growth) if month_growth else None
    follower_total = month_growth[-1]["累积关注人数"] if month_growth else None

    original_posts = sum(x["是否原创"] == "原创" for x in articles) if article_path else None
    annual_papers = sum(x["论文选编"] == "是" and x["论文年份"] == last_day.year for x in articles) if article_path else None
    nonannual_papers = sum(x["论文选编"] == "是" and x["论文年份"] not in (None, last_day.year) for x in articles) if article_path else None
    article_count = len(articles) if article_path else None
    if article_path:
        article_match_status = "一致" if article_count == posts else f"不一致：趋势表{posts}篇，文章列表{article_count}篇"
    else:
        article_match_status = "未选择文章列表"

    if article_path:
        by_date = Counter(x["推送时间"] for x in articles)
        bad = [str(x["日期"]) for x in daily_metrics if by_date[x["日期"]] != x["发表篇数"]]
        if bad:
            article_match_status = "待核对发文日期 " + ", ".join(bad)
            original_posts = annual_papers = nonannual_papers = None
        if any(x["论文选编"] == "是" and not x["论文年份"] for x in articles):
            annual_papers = nonannual_papers = None
            article_match_status += "，论文年份待确认"
    return MonthlyResult(
        month=month,
        month_end=last_day,
        follower_net=follower_net,
        follower_total=follower_total,
        posts=posts,
        original_posts=original_posts,
        annual_papers=annual_papers,
        nonannual_papers=nonannual_papers,
        reading_total=reading_total,
        rough_readers=rough_readers,
        avg_reading_total=reading_total / posts if posts else None,
        avg_rough_readers=rough_readers / posts if posts else None,
        article_count=article_count,
        article_match_status=article_match_status,
        source_files=[str(tendency_path), str(user_path)] + ([str(article_path)] if article_path else []),
        daily_reading=all_rows,
        daily_metrics=daily_metrics,
        source_rank=top_all,
        articles=articles,
    )


def export_may_style_xls(result: MonthlyResult, month_root: Path) -> tuple[Path, Path]:
    """Write the original May-compatible BIFF .xls layout in the month folder."""
    month_root.mkdir(parents=True, exist_ok=True)
    xls_path = month_root / f"{month_root.name}.xls"
    txt_path = month_root / f"{month_root.name}_总表填写建议.txt"
    book = xlwt.Workbook()
    sheet = book.add_sheet("New Sheet1")
    header = xlwt.easyxf("font: bold on; pattern: pattern solid, fore_colour ice_blue; align: horiz center;")
    date_style = xlwt.easyxf("align: horiz center;")
    for col, value in enumerate(["日期", "渠道", "阅读人数", "阅读次数"]):
        sheet.write(0, col, value, header)
    for row_idx, row in enumerate(result.daily_reading, start=1):
        sheet.write(row_idx, 0, row["日期"].isoformat(), date_style)
        sheet.write(row_idx, 1, row["渠道"])
        sheet.write(row_idx, 2, row["阅读人数"])
    total_row = len(result.daily_reading) + 1
    sheet.write(total_row, 2, result.reading_total)
    sheet.write(total_row, 3, result.rough_readers)

    for idx, row in enumerate(result.source_rank):
        sheet.write(idx, 10, row["阅读人数"])
    sheet.write(len(result.source_rank), 10, result.rough_readers)
    for col, value in enumerate(["传播渠道", "发表日期", "内容标题", "阅读人数", "阅读人数占比"], start=14):
        sheet.write(8, col, value, header)
    for row_idx, row in enumerate(result.source_rank, start=9):
        sheet.write(row_idx, 14, row["传播渠道"])
        sheet.write(row_idx, 15, row["发表日期"])
        sheet.write(row_idx, 16, row["内容标题"])
        sheet.write(row_idx, 17, row["阅读人数"])
        if row["阅读人数占比"] is not None:
            sheet.write(row_idx, 18, row["阅读人数占比"])

    sheet.write(9 + len(result.source_rank), 17, result.rough_readers)
    widths = {0: 14, 1: 12, 2: 12, 3: 12, 10: 12, 14: 14, 15: 14, 16: 70, 17: 12, 18: 16}
    for col, width in widths.items():
        sheet.col(col).width = width * 256
    book.save(str(xls_path))

    def fmt(v):
        if v is None:
            return "待补充"
        if isinstance(v, float):
            return f"{v:.2f}"
        return str(v)
    one_line = (
        f"{result.month}：日期={result.month_end.isoformat()}；净增关注={fmt(result.follower_net)}；"
        f"累计关注={fmt(result.follower_total)}；推文={fmt(result.posts)}；原创={fmt(result.original_posts)}；"
        f"阅读次数={fmt(result.reading_total)}；阅读人数估计={fmt(result.rough_readers)}；"
        f"篇均阅读次数={fmt(result.avg_reading_total)}；篇均阅读人数={fmt(result.avg_rough_readers)}；"
        f"年度论文={fmt(result.annual_papers)}；非年度论文={fmt(result.nonannual_papers)}。"
    )
    notes = [one_line, "文章数校验：" + result.article_match_status,
             f"沿用历史估算，阅读次数取每日阅读人数之和，阅读人数取全部渠道排行前 {len(result.source_rank)} 条之和，均非全月去重人数。"]
    if result.original_posts == 0 and result.posts:
        notes.append("未找到原创标记，请确认。")
    if result.annual_papers is not None:
        papers = [a for a in result.articles if a["论文选编"] == "是"]
        annual = [a for a in papers if a["论文年份"] == result.month_end.year]
        marked = sum(a["是否原创"] == "原创" for a in annual)
        notes.append(f"年度论文 {len(annual)} 篇，其中标记原创 {marked} 篇。")
        for a in papers:
            if a not in annual:
                notes.append(f"非年度论文备注：{a['推送时间']} {a['标题']}（请核对第一作者）")
    txt_path.write_text("\n".join(notes)+"\n", encoding="utf-8")
    return xls_path, txt_path


def resolve_month_root(selected_dir: Path) -> Path:
    """Accept either the month folder or its 原始数据 subfolder."""
    if selected_dir.name in {"原始数据", "原始文件"} and selected_dir.parent.exists():
        return selected_dir.parent
    return selected_dir


def run_once(month_dir: Path, article_path: Path | None = None) -> tuple[MonthlyResult, Path, Path]:
    month_root = resolve_month_root(month_dir)
    article_path = article_path or find_article_file(month_root)
    result = build_result(month_root, article_path)
    if not re.fullmatch(fr"{result.month_end.year}\.0?{result.month_end.month}", month_root.name):
        raise ValueError("目录名应与数据月份一致，例如 2026.5 或 2026.05")
    if any((month_root / (month_root.name + ext)).exists() for ext in (".xls", "_总表填写建议.txt")):
        raise FileExistsError("月报已存在，请先移走旧文件再生成。")
    xls, txt = export_may_style_xls(result, month_root)
    return result, xls, txt


class App:
    def __init__(self, root: Tk):
        self.root = root
        root.title("公众号月度数据工作流")
        root.geometry("820x560")
        self.month_dir = StringVar()
        self.article_path = StringVar()
        Label(root, text="月份原始数据目录").pack(anchor="w", padx=12, pady=(12, 2))
        f1 = Frame(root); f1.pack(fill=X, padx=12)
        Entry(f1, textvariable=self.month_dir).pack(side=LEFT, fill=X, expand=True)
        Button(f1, text="选择目录", command=self.choose_dir).pack(side=RIGHT, padx=(8, 0))
        Label(root, text="文章列表（可自动从上级目录查找）").pack(anchor="w", padx=12, pady=(12, 2))
        f2 = Frame(root); f2.pack(fill=X, padx=12)
        Entry(f2, textvariable=self.article_path).pack(side=LEFT, fill=X, expand=True)
        Button(f2, text="选择文件", command=self.choose_article).pack(side=RIGHT, padx=(8, 0))
        Button(root, text="生成中间表并输出填写建议", command=self.generate).pack(pady=14)
        self.result_label = Label(root, text="尚未运行", anchor="w", justify="left", wraplength=780)
        self.result_label.pack(fill=X, padx=12)
        self.log = Text(root, height=20, wrap="word")
        self.log.pack(fill=BOTH, expand=True, padx=12, pady=12)

    def choose_dir(self):
        selected = filedialog.askdirectory(title="选择月份原始数据目录")
        if selected:
            self.month_dir.set(selected)
            auto = find_article_file(Path(selected))
            self.article_path.set(str(auto) if auto else "")

    def choose_article(self):
        selected = filedialog.askopenfilename(title="选择文章列表", filetypes=[("Excel", "*.xlsx"), ("所有文件", "*.*")])
        if selected:
            self.article_path.set(selected)

    def generate(self):
        if not self.month_dir.get():
            messagebox.showwarning("缺少目录", "请先选择月份原始数据目录。")
            return
        try:
            article = Path(self.article_path.get()) if self.article_path.get() else None
            result, xlsx, txt = run_once(Path(self.month_dir.get()), article)
            line = txt.read_text(encoding="utf-8").splitlines()[0]
            self.result_label.config(text=line)
            self.log.delete("1.0", END)
            self.log.insert(END, f"{xlsx}\n{txt}\n" + txt.read_text(encoding="utf-8"))
            messagebox.showinfo("完成", f"已生成文件：\n{xlsx}\n\n填写建议：\n{txt}")
        except Exception as exc:
            self.log.insert(END, f"错误：{exc}\n")
            messagebox.showerror("处理失败", str(exc))


def main():
    parser = argparse.ArgumentParser(description="公众号月度数据工作流")
    parser.add_argument("--input-dir", type=Path, help="月份原始数据目录；传入后不打开界面")
    parser.add_argument("--article-list", type=Path, help="2026文章列表.xlsx")
    args = parser.parse_args()
    if args.input_dir:
        result, xlsx, txt = run_once(args.input_dir, args.article_list)
        print(txt.read_text(encoding="utf-8").splitlines()[0])
        print(f"中间表：{xlsx}")
        print(f"填写建议：{txt}")
        return
    global END, BOTH, LEFT, RIGHT, X, Y, Button, Entry, Frame, Label, StringVar, Text, Tk, filedialog, messagebox
    from tkinter import END, BOTH, LEFT, RIGHT, X, Y, Button, Entry, Frame, Label, StringVar, Text, Tk, filedialog, messagebox
    root = Tk()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
