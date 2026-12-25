#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
南京标准公共服务平台（https://www.njbz365.cn/standard）标准清单采集工具
=====================================================================
功能
----
1. 采集站点「标准检索」结果，按 17 列结构导出 Excel（或 CSV）：
   标准号、标准名称、标准层级、状态、性质、标准类别、发布日期、实施日期、
   归口单位、执行单位、主管部门、全部代替标准、被代替标准、
   中国标准分类号、国际标准分类号、来源、详情链接
2. 支持按「高级查询」中的 【标准分类】【标准性质】 筛选，
   另支持【状态】【年代号】【关键词】筛选（可选）。
3. 平台对同一查询条件仅开放前 300 条（游客窗口限制），程序内置
   「自适应分片」：条件取满 300 条时，自动按 状态 → 细分分类 → 年代号
   继续拆分，尽可能覆盖全量，并在日志中标记无法再拆分的截断分片。
4. 支持多线程详情补充、断点续采（--resume）、分片日志、结果去重。

用法
----
    python njbz365_collector.py --help
    python njbz365_collector.py --level G,C --kind T --out 我的清单.xlsx
    python njbz365_collector.py --level G --kind Z --detail --threads 4 --resume

声明
----
仅调用站点公开查询接口，请合理控制频率、遵守站点使用条款。
"""

import argparse
import base64
import csv
import datetime
import hashlib
import json
import os
import re
import sys
import threading
import time
import urllib.error
import urllib.request
from concurrent.futures import ThreadPoolExecutor, as_completed
from urllib.parse import quote

# ------------------------------------------------------------------ 常量
BASE = "https://www.njbz365.cn"
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36")
SIGN_CONST = "gbtitle_gl"
API_KEY = "gbtitle_gl"

LIST_API = "/std_base/web/jg_sel_standardcode"
DETAIL_API = "/std_base/web/jg_sel_standardcode_xx"
TREE_API = "/std_base/web/sel_sxq_bzzz"
DICT_API = "/content_mgmt/common/get_dic_res"

WINDOW_LIMIT = 300                 # 单个查询条件可返回的最大条数
TOKEN_TTL = 25 * 60                # 游客凭证刷新间隔（秒）

LEVELS = [("G", "国家标准"), ("C", "行业标准"), ("D", "地方标准"),
          ("T", "团体标准"), ("N", "国际国外标准")]
LEVEL_NAME = dict(LEVELS)
KINDS = [("Q", "强制性标准"), ("T", "推荐性标准"), ("Z", "指导性技术文件")]
KIND_NAME = dict(KINDS)
STATUSES = ["现行", "未生效", "废止"]
YEARS = list(range(1930, time.localtime().tm_year + 2))
SOURCE_NAME = "南京标准公共服务平台"

COLUMNS = ["标准号", "标准名称", "标准层级", "状态", "性质", "标准类别",
           "发布日期", "实施日期", "归口单位", "执行单位", "主管部门",
           "全部代替标准", "被代替标准", "中国标准分类号", "国际标准分类号",
           "来源", "详情链接"]

# 详情接口 kind 字段（中文）→ 输出用的「性质」写法
KIND_LABEL = {"强制性": "强制性标准", "推荐性": "推荐性标准",
              "指导性": "指导性技术文件", "指导性技术文件": "指导性技术文件"}

# 站点常见的空值写法，统一按空处理
EMPTY_TOKENS = {"暂无", "无", "-", "—", "N/A", "NA", "null", "None", "/", "待定"}


def clean_text(value):
    """去掉首尾空白；把站点表示“无”的写法统一成空串。"""
    text = "" if value is None else str(value).strip()
    return "" if text in EMPTY_TOKENS else text


def to_date(value):
    """把 "2020-09-30" / "2020.9.30" / "暂无" 之类转成 datetime.date 或空串。"""
    text = clean_text(value)
    if not text:
        return ""
    text = (text.replace("年", "-").replace("月", "-").replace("日", "-")
                .replace("/", "-").replace(".", "-"))
    m = re.search(r"(\d{4})-(\d{1,2})-(\d{1,2})", text)
    if not m:
        return text
    try:
        return datetime.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return text


def pick_ccs(rec, det):
    """中国标准分类号：优先列表页 zbfl（形如 J33），否则从详情 zbfl（形如 "(J33)焊接"）里取括号代码。"""
    value = clean_text(rec.get("zbfl"))
    if value and not value.startswith("("):
        return value
    text = clean_text(det.get("zbfl"))
    m = re.search(r"\(([A-Za-z0-9./\-]+)\)", text)
    return m.group(1) if m else text


def record_to_columns(rec):
    """把一条原始记录（列表字段 + 可选 detail 详情）映射成附件那 17 列，两处调用共用。"""
    det = rec.get("detail") or {}
    bzid = str(rec.get("bzid") or "")
    bzbh = (rec.get("bzbh_show") or rec.get("bzbh") or det.get("bzbh") or "")
    bdtb = det.get("bdtbzdic_web") or []
    dtbz = det.get("dtbzdic_web") or []
    label = KIND_NAME.get(rec.get("_kind"), "")
    if not label:
        label = KIND_LABEL.get(clean_text(det.get("kind")), "") or clean_text(det.get("kind"))
    # 归口单位：站点「归口单位」字段（gkdw / dw_gk）；为空时回退到「标准组织」（bzzzmc）
    org = clean_text(rec.get("dw_gk") or det.get("gkdw")) or clean_text(det.get("bzzzmc"))
    return [
        clean_text(bzbh),
        clean_text(rec.get("bzmc_show") or rec.get("bzmc") or det.get("bzmc")),
        clean_text(rec.get("fllbmc") or LEVEL_NAME.get(rec.get("fllb") or "", "")
                   or det.get("fllb_name") or ""),
        clean_text(rec.get("bzzt") or det.get("bzzt")),
        label,
        clean_text(det.get("wjlx")),
        to_date(rec.get("fbrq") or det.get("fbrq")),
        to_date(rec.get("ssrq") or det.get("ssrq")),
        org,
        clean_text(det.get("qcdw")),
        clean_text(det.get("zgbm")),
        ",".join([x.get("bzbh") or "" for x in bdtb if x.get("bzbh")]),
        ",".join([x.get("bzbh") or "" for x in dtbz if x.get("bzbh")]),
        pick_ccs(rec, det),
        clean_text(rec.get("ics") or det.get("ics")),
        SOURCE_NAME,
        detail_url(bzid, bzbh),
    ]


def log(msg):
    print("[%s] %s" % (time.strftime("%H:%M:%S"), msg), flush=True)


def detail_url(bzid, bzbh):
    return ("%s/details?bzid=%s&bzbh=%s&gjz=%s&isDetail=1"
            % (BASE, quote(str(bzid or "")), quote(str(bzbh or "")),
               quote(str(bzbh or ""))))


# ------------------------------------------------------------------ 客户端
class NjClient(object):
    """游客凭证 + 签名请求（可被多线程调用）"""

    def __init__(self, timeout=60, retries=4, quiet=False):
        self.timeout = timeout
        self.retries = retries
        self.quiet = quiet
        self._lock = threading.Lock()
        self._token = ""
        self._private_key = ""
        self._born = 0.0

    def _raw_post(self, path, body):
        data = json.dumps(body, ensure_ascii=False).encode("utf-8")
        req = urllib.request.Request(BASE + "/apis" + path, data=data, headers={
            "Content-Type": "application/json;charset=UTF-8",
            "Origin": BASE,
            "Referer": BASE + "/standard",
            "User-Agent": UA,
            "Accept": "application/json, text/plain, */*",
        })
        with urllib.request.urlopen(req, timeout=self.timeout) as resp:
            text = resp.read().decode("utf-8", "ignore")
        try:
            return json.loads(text)
        except ValueError:
            raise RuntimeError("接口返回非 JSON：%s" % text[:120])

    @staticmethod
    def _b64url(text):
        s = str(text).replace(" ", "").replace("-", "+").replace("_", "/")
        s += "=" * ((4 - len(s) % 4) % 4)
        return base64.b64decode(s)

    def _refresh(self):
        r = self._raw_post("/user_center/user/login_status_refresh",
                           {"api": API_KEY, "token": "", "token2": "", "dlfs": "1"})
        if str(r.get("code")) != "0" or not r.get("token"):
            raise RuntimeError("游客凭证获取失败：%s" % r.get("msg"))
        cfg = json.loads(self._b64url(r["ptmy"]).decode("utf-8"))
        pk = cfg.get("privateKey")
        if not pk:
            raise RuntimeError("安全配置缺少 privateKey")
        return r["token"], pk

    def _ensure_token(self, force=False):
        with self._lock:
            if force or not self._token or time.time() - self._born > TOKEN_TTL:
                self._token, self._private_key = self._refresh()
                self._born = time.time()
                if not self.quiet:
                    log("游客凭证已刷新")
            return self._token, self._private_key

    @staticmethod
    def _sign(params, private_key):
        keys = [k for k in params
                if params[k] != "" and params[k] is not None and k != "json_data"]
        keys.sort()
        raw = "&".join("%s=%s" % (k, params[k]) for k in keys)
        raw += "&key=" + base64.b64decode(private_key).decode("utf-8")
        return hashlib.md5(raw.encode("utf-8")).hexdigest().upper()

    def post(self, path, params):
        last_err = ""
        for attempt in range(self.retries):
            try:
                force = bool(last_err) and attempt > 0
                token, pk = self._ensure_token(force=force)
                body = dict(params)
                body.update({
                    "api": API_KEY,
                    "time_str": str(int(time.time() * 1000)),
                    "fws_source": "nj_std",
                    "check_login_device": "",
                    "c_s": "pc",
                    "is_web": "1",
                    "source": SIGN_CONST,
                    "token": token,
                })
                for k in list(body.keys()):
                    v = body[k]
                    body[k] = "" if v is None or str(v) in ("undefined", "null") else str(v)
                body.pop("user_id", None)
                body["sign"] = self._sign(body, pk)
                r = self._raw_post(path, body)
                if str(r.get("code")) == "1001":
                    last_err = "auth"
                    continue
                return r
            except Exception as exc:                      # noqa: BLE001
                last_err = str(exc)[:120]
                time.sleep(1.2 * (attempt + 1))
        raise RuntimeError("请求失败 %s：%s" % (path, last_err))

    def tree(self, level):
        r = self.post(TREE_API, {"bzzz": level})
        if str(r.get("code")) != "0":
            return []
        for node in (r.get("data") or []):
            if node.get("value") == level:
                return node.get("children") or []
        return []


# ------------------------------------------------------------------ 采集器
class Collector(object):

    def __init__(self, client, args, outdir):
        self.c = client
        self.args = args
        self.outdir = outdir
        os.makedirs(outdir, exist_ok=True)
        self.rows_path = os.path.join(outdir, "采集数据.jsonl")
        self.shard_path = os.path.join(outdir, "已完成分片.jsonl")
        self.log_path = os.path.join(outdir, "采集日志.txt")
        self._io = threading.Lock()
        self._lock = threading.Lock()
        self._seen = set()
        self._done_shards = set()
        self._detail_cache = {}
        self._tree_cache = {}
        self.requests = 0
        self.saved = 0
        self.truncated = []
        self.budget_exhausted = False
        self.start = time.time()
        if args.resume and os.path.exists(self.rows_path):
            with open(self.rows_path, "r", encoding="utf-8") as fh:
                for line in fh:
                    try:
                        self._seen.add(json.loads(line)["bzid"])
                    except Exception:                     # noqa: BLE001
                        pass
            self.saved = len(self._seen)
            log("断点续采：载入历史记录 %d 条" % self.saved)
            if os.path.exists(self.shard_path):
                with open(self.shard_path, "r", encoding="utf-8") as fh:
                    for line in fh:
                        try:
                            self._done_shards.add(json.loads(line)["key"])
                        except Exception:                 # noqa: BLE001
                            pass
            log("断点续采：已完成分片 %d 个" % len(self._done_shards))
        else:
            open(self.rows_path, "w").close()
            open(self.shard_path, "w").close()

    # ---- 工具
    @staticmethod
    def shard_key(params):
        return "&".join("%s=%s" % (k, params[k]) for k in sorted(params))

    def _tree(self, level):
        with self._lock:
            if level not in self._tree_cache:
                try:
                    self._tree_cache[level] = self.c.tree(level)
                    log("分类树 %s：%d 个细分分类" % (level, len(self._tree_cache[level])))
                except Exception as exc:                  # noqa: BLE001
                    log("分类树获取失败(%s)：%s" % (level, exc))
                    self._tree_cache[level] = []
            return self._tree_cache[level]

    # ---- 维度：返回候选参数补丁
    def dim_status(self, params):
        if self.args.status_list:
            return []
        return [{"bzzt": s} for s in STATUSES]

    def dim_subclass(self, params):
        if params.get("sxq_bzzz"):
            return []
        base = (params.get("bzzz") or "").split("_")[0]
        if not base:
            return []
        out = []
        for child in self._tree(base):
            val = child.get("value") or ""
            cnt = child.get("count") or 0
            if not val.startswith(base + "_") or val == base + "_":
                continue
            if cnt <= 1 and not self.args.include_singles:
                continue
            if val == params.get("sxq_bzzz"):
                continue
            out.append({"sxq_bzzz": val})
        return out

    def dim_year(self, params):
        if self.args.year_list:
            return []
        return [{"sxq_ndh": str(y)} for y in YEARS]

    # ---- 单次查询
    def fetch(self, params):
        body = dict(params)
        body["page"] = "1"
        body["limit"] = str(WINDOW_LIMIT)
        r = self.c.post(LIST_API, body)
        if str(r.get("code")) != "0":
            return [], False, (r.get("msg") or "未知错误")
        rows = (r.get("data") or {}).get("datalist") or []
        return rows, len(rows) >= WINDOW_LIMIT, ""

    # ---- 落盘（去重）
    def emit(self, rows, params):
        new = []
        for row in rows:
            key = str(row.get("bzid") or "")
            if not key:
                key = "%s|%s" % (row.get("bzbh"), row.get("bzmc"))
            with self._lock:
                if key in self._seen:
                    continue
                self._seen.add(key)
            if params.get("code_kind") and not row.get("_kind"):
                row["_kind"] = params["code_kind"]
            new.append(row)
        if not new:
            return 0
        with self._io:
            with open(self.rows_path, "a", encoding="utf-8") as fh:
                for row in new:
                    fh.write(json.dumps(row, ensure_ascii=False) + "\n")
            with open(self.log_path, "a", encoding="utf-8") as fh:
                fh.write("完成 %s 抓取=%d 新增=%d 累计=%d\n"
                         % (self.shard_key(params), len(rows), len(new),
                            self.saved + len(new)))
            self.saved += len(new)
        return len(new)

    def mark_done(self, params):
        with self._io:
            with open(self.shard_path, "a", encoding="utf-8") as fh:
                fh.write(json.dumps({"key": self.shard_key(params)}, ensure_ascii=False) + "\n")

    # ---- 递归分片
    DIMS = ("status", "subclass", "year")

    def harvest(self, params, dims, depth=0):
        if self.budget_exhausted:
            return
        with self._lock:
            if self.args.max_requests and self.requests >= self.args.max_requests:
                self.budget_exhausted = True
                log("已达请求上限 %d，停止采集（可加 --resume 继续）" % self.args.max_requests)
                return
            self.requests += 1
        key = self.shard_key(params)
        if self.args.resume and key in self._done_shards:
            return
        try:
            rows, truncated, msg = self.fetch(params)
        except Exception as exc:                          # noqa: BLE001
            log("分片失败 %s：%s" % (key, exc))
            self.truncated.append({"params": params, "reason": "请求失败：%s" % exc})
            return
        if not rows and msg:
            log("分片无结果 %s：%s" % (key, msg))
            return
        if not truncated:
            got = self.emit(rows, params)
            self.mark_done(params)
            if self.args.delay:
                time.sleep(self.args.delay)
            log("完成 %-40s 抓取%3d 新增%3d 累计%d" % (key, len(rows), got, self.saved))
            return
        idx = depth
        while idx < len(dims):
            patches = getattr(self, "dim_" + dims[idx])(params)
            if patches:
                break
            idx += 1
        if idx >= len(dims):
            got = self.emit(rows, params)
            self.mark_done(params)
            self.truncated.append({"params": params, "reason": "已无可拆分维度"})
            log("截断 %-40s 满 %d 条且无法细分，仅保存 %d 条"
                % (key, WINDOW_LIMIT, got))
            return
        log("拆分 %-40s 满 %d 条 → 按「%s」细分 %d 份"
            % (key, len(rows), dims[idx], len(patches)))
        for patch in patches:
            merged = dict(params)
            merged.update(patch)
            self.harvest(merged, dims, idx + 1)
            if self.budget_exhausted:
                return
        if self.args.delay:
            time.sleep(self.args.delay)

    # ---- 主流程
    def run(self):
        levels = self.args.level_list
        kinds = self.args.kind_list or [k for k, _ in KINDS]
        for level in levels:
            base_params = {"bzzz": level} if "_" not in level else \
                {"bzzz": level.split("_")[0], "sxq_bzzz": level}
            if self.args.keyword:
                base_params["gjz"] = self.args.keyword
            if self.args.status_list:
                base_params["bzzt"] = ",".join(self.args.status_list)
            log("开始采集 分类=%s（%s）" % (level, LEVEL_NAME.get(level.split("_")[0], "细分分类")))
            years = self.args.year_list or [None]
            for year in years:
                pre = dict(base_params)
                if year:
                    pre["sxq_ndh"] = str(year)
                before_all = self.saved
                for kind in kinds:
                    params = dict(pre)
                    params["code_kind"] = kind
                    self.harvest(params, list(self.DIMS))
                    if self.budget_exhausted:
                        break
                if self.budget_exhausted:
                    break
                # 该分类在性质维下无任何数据（如国际国外标准）时，再走一遍不带性质的采集
                if self.saved == before_all and self.args.kind_list is None:
                    log("分类 %s 在性质维下无数据，改用不带性质的采集" % level)
                    self.harvest(dict(pre), list(self.DIMS))
                    if self.budget_exhausted:
                        break
            log("分类 %s 完成，累计 %d 条" % (level, self.saved))
        return self

    # ---- 进度日志
    def write_log(self, extra):
        with open(self.log_path, "a", encoding="utf-8") as fh:
            fh.write("\n===== 采集汇总 =====\n")
            fh.write("请求次数：%d\n" % self.requests)
            fh.write("入库记录：%d\n" % self.saved)
            fh.write("耗时：%.1f 秒\n" % (time.time() - self.start))
            fh.write("截断分片：%d 个\n" % len(self.truncated))
            for item in self.truncated[:200]:
                fh.write("  截断 %s（%s）\n"
                         % (self.shard_key(item["params"]), item.get("reason", "")))
            fh.write(extra or "")


# ------------------------------------------------------------------ 输出
def build_rows(raw_rows, kinds_label, detail_cache):
    """raw_rows（jsonl 记录）+ 详情缓存 → 17 列输出行。"""
    out = []
    for row in raw_rows:
        rec = dict(row)
        bzid = str(row.get("bzid") or "")
        if not rec.get("detail") and detail_cache.get(bzid):
            rec["detail"] = detail_cache[bzid]
        out.append(record_to_columns(rec))
    return out


def write_xlsx(path, rows, summary_lines):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    wb = Workbook()
    ws = wb.active
    ws.title = "标准清单"
    head_font = Font(name="微软雅黑", bold=True, size=11, color="FFFFFF")
    fill = PatternFill("solid", start_color="2F5597")
    ws.append(COLUMNS)
    for idx in range(1, len(COLUMNS) + 1):
        cell = ws.cell(row=1, column=idx)
        cell.font = head_font
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for row in rows:
        ws.append(row)
    widths = [22, 44, 12, 10, 14, 26, 13, 13, 26, 26, 16, 24, 24, 16, 16, 20, 60]
    for idx, width in enumerate(widths, 1):
        ws.column_dimensions[ws.cell(row=1, column=idx).column_letter].width = width
    ws.freeze_panes = "A2"
    # 发布日期(G)、实施日期(H) 若为日期值，统一按 年-月-日 显示；居中列排版
    center_cols = (3, 4, 5, 7, 8)
    for r in range(2, len(rows) + 2):
        for c in (7, 8):
            cell = ws.cell(row=r, column=c)
            if isinstance(cell.value, datetime.date):
                cell.number_format = "yyyy-mm-dd"
        for c in center_cols:
            ws.cell(row=r, column=c).alignment = Alignment(horizontal="center", vertical="center")
    ws2 = wb.create_sheet("采集说明")
    ws2.append(["项目", "内容"])
    ws2["A1"].font = Font(bold=True)
    ws2["B1"].font = Font(bold=True)
    for line in summary_lines:
        ws2.append(line)
    ws2.column_dimensions["A"].width = 22
    ws2.column_dimensions["B"].width = 96
    wb.save(path)


def write_csv(path, rows):
    with open(path, "w", encoding="utf-8-sig", newline="") as fh:
        writer = csv.writer(fh)
        writer.writerow(COLUMNS)
        writer.writerows(rows)


# ------------------------------------------------------------------ 入口
def parse_args(argv=None):
    p = argparse.ArgumentParser(
        description="南京标准公共服务平台标准清单采集工具",
        formatter_class=argparse.RawTextHelpFormatter)
    p.add_argument("--level", "-l", default="G,C,D,T,N",
                   help="标准分类，逗号分隔。\n"
                        "顶层：G 国家标准 / C 行业标准 / D 地方标准 / T 团体标准 / N 国际国外标准\n"
                        "细分：G_GB、C_AQ、D_DB11、T_T/CECS 等（默认全部五类）")
    p.add_argument("--kind", "-k", default="",
                   help="标准性质，逗号分隔：Q 强制性标准 / T 推荐性标准 / Z 指导性技术文件\n（默认全部）")
    p.add_argument("--status", "-s", default="",
                   help="状态筛选，逗号分隔：现行,未生效,废止（默认全部）")
    p.add_argument("--year", "-y", default="",
                   help="年代号筛选，如 2020 或 2015-2020（默认全部年代）")
    p.add_argument("--keyword", "-w", default="",
                   help="关键词（标准名称/内容），默认空")
    p.add_argument("--detail", action="store_true",
                   help="逐条抓取详情，补充 性质/归口单位/执行单位/主管部门/代替标准（较慢）")
    p.add_argument("--threads", "-t", type=int, default=4, help="详情抓取线程数（默认 4）")
    p.add_argument("--delay", type=float, default=0.2, help="每次请求间隔秒数（默认 0.2）")
    p.add_argument("--max-requests", type=int, default=0,
                   help="最大请求数保护（0=不限制）")
    p.add_argument("--include-singles", action="store_true",
                   help="细分分类时包含仅 1 条记录的分类（更全但请求更多）")
    p.add_argument("--resume", action="store_true", help="断点续采（跳过已完成分片）")
    p.add_argument("--out", "-o", default="", help="输出文件名（默认按时间命名）")
    p.add_argument("--format", "-f", choices=["xlsx", "csv", "jsonl"], default="xlsx",
                   help="输出格式：xlsx（默认，附件 17 列结构）/ csv / jsonl（原始采集数据）")
    p.add_argument("--outdir", default="输出", help="输出目录（默认 ./输出）")
    args = p.parse_args(argv)

    def split(text):
        return [x.strip() for x in text.split(",") if x.strip()]

    args.level_list = split(args.level) or [x[0] for x in LEVELS]
    args.kind_list = split(args.kind) or None
    args.status_list = split(args.status) or None
    args.year_list = []
    text = args.year.strip()
    if text:
        if "-" in text:
            a, b = [int(x) for x in text.split("-", 1)]
            args.year_list = list(range(a, b + 1))
        else:
            args.year_list = [int(text)]
    return args


def main(argv=None):
    args = parse_args(argv)
    client = NjClient()
    collector = Collector(client, args, args.outdir)
    log("目标站点：%s/standard" % BASE)
    log("筛选条件：分类=%s｜性质=%s｜状态=%s｜年代=%s｜关键词=%s"
        % (",".join(args.level_list),
           "、".join(KIND_NAME.get(k, k) for k in (args.kind_list or [k for k, _ in KINDS])),
           "、".join(args.status_list or ["全部"]),
           "、".join(map(str, args.year_list)) or "全部",
           args.keyword or "空"))
    collector.run()

    # 读取结果
    raw_rows = []
    with open(collector.rows_path, "r", encoding="utf-8") as fh:
        for line in fh:
            line = line.strip()
            if line:
                raw_rows.append(json.loads(line))
    raw_rows.sort(key=lambda x: (x.get("fllb") or "", x.get("bzbh_show") or x.get("bzbh") or ""))
    log("采集结束：共 %d 条记录，请求 %d 次，耗时 %.1f 秒"
        % (len(raw_rows), collector.requests, time.time() - collector.start))

    # 详情补充
    if args.detail and raw_rows:
        log("开始抓取详情（线程数 %d）…" % args.threads)
        lock = threading.Lock()
        done = [0]

        def one(rec):
            try:
                r = client.post(DETAIL_API, {"bzid": rec.get("bzid"),
                                             "bzbh": rec.get("bzbh")})
                data = (r.get("data") or {}) if str(r.get("code")) == "0" else {}
            except Exception:                              # noqa: BLE001
                data = {}
            with lock:
                done[0] += 1
                if done[0] % 200 == 0 or done[0] == len(raw_rows):
                    log("详情进度 %d/%d" % (done[0], len(raw_rows)))
            return str(rec.get("bzid") or ""), data

        with ThreadPoolExecutor(max_workers=max(1, args.threads)) as pool:
            futs = [pool.submit(one, rec) for rec in raw_rows]
            for fut in as_completed(futs):
                bzid, data = fut.result()
                if data:
                    collector._detail_cache[bzid] = data

    # 把详情回写进 采集数据.jsonl：这样该 jsonl 单独一份也能还原出完整 17 列，
    # 断点续采 / 或事后用「转换工具」离线重生成 Excel 都不会丢字段。
    with open(collector.rows_path, "w", encoding="utf-8") as fh:
        for rec in raw_rows:
            bzid = str(rec.get("bzid") or "")
            if not rec.get("detail") and collector._detail_cache.get(bzid):
                rec["detail"] = collector._detail_cache[bzid]
            fh.write(json.dumps(rec, ensure_ascii=False) + "\n")

    rows = build_rows(raw_rows, args.kind_list, collector._detail_cache)
    stamp = time.strftime("%Y%m%d_%H%M")
    name = args.out or ("南京标准公共服务平台标准清单_%s.%s" % (stamp, args.format))
    if not os.path.isabs(name):
        name = os.path.join(args.outdir, name)
    summary = [
        ["数据来源", "%s（%s/standard）" % (SOURCE_NAME, BASE)],
        ["采集时间", time.strftime("%Y-%m-%d %H:%M:%S")],
        ["记录条数", len(rows)],
        ["分类筛选", ",".join(args.level_list)],
        ["性质筛选", "、".join(KIND_NAME.get(k, k) for k in (args.kind_list or [k for k, _ in KINDS]))],
        ["状态筛选", "、".join(args.status_list or ["全部"])],
        ["年代筛选", "、".join(map(str, args.year_list)) or "全部"],
        ["关键词", args.keyword or "（空）"],
        ["请求次数", collector.requests],
        ["截断分片数", len(collector.truncated)],
        ["说明", "平台对同一查询条件仅返回前 300 条；程序已按 状态/细分分类/年代号 自动分片。"
                 "「截断分片数」大于 0 表示仍有条件无法继续细分，该部分记录可能不完整，详见 采集日志.txt。"],
    ]
    if args.format == "csv":
        write_csv(name, rows)
    elif args.format == "jsonl":
        # 直接交付原始 jsonl（可再用“jsonl 转 Excel 工具”离线生成表格）
        import shutil
        shutil.copyfile(collector.rows_path, name)
    else:
        try:
            write_xlsx(name, rows, summary)
        except ImportError:
            log("未安装 openpyxl，无法生成 xlsx；请执行：pip install openpyxl")
            sys.exit(1)
    collector.write_log("输出文件：%s\n" % name)
    log("已生成：%s（共 %d 条）" % (name, len(rows)))
    if collector.truncated:
        log("提示：有 %d 个分片无法继续细分（已保存在 采集日志.txt）" % len(collector.truncated))
    return name


if __name__ == "__main__":
    main()
