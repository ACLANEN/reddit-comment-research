"""
Reddit Comment Research Tool — by Fynn
"""
import os
import csv
import io
import json
import time
from datetime import datetime

import requests
from flask import Flask, render_template, request, jsonify, send_file

app = Flask(__name__)

# Reddit 公开 JSON API，只需 User-Agent
HEADERS = {"User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36", "Accept": "application/json"}
BASE = "https://old.reddit.com"


def _reddit_get(url: str, params: dict = None) -> dict:
    resp = requests.get(url, headers=HEADERS, params=params, timeout=15)
    resp.raise_for_status()
    return resp.json()


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/api/search")
def api_search():
    keyword = request.args.get("q", "").strip()
    if not keyword:
        return jsonify({"error": "关键词不能为空"}), 400

    sort = request.args.get("sort", "relevance")
    after = request.args.get("after", "")

    params = {"q": keyword, "limit": 25, "sort": sort, "t": "all"}
    if after:
        params["after"] = after

    try:
        data = _reddit_get(f"{BASE}/search.json", params)
    except Exception as e:
        return jsonify({"error": f"搜索失败: {str(e)}"}), 500

    posts = []
    for child in data.get("data", {}).get("children", []):
        d = child["data"]
        posts.append({
            "id": d["id"],
            "title": d["title"],
            "subreddit": d.get("subreddit_name_prefixed", f"r/{d['subreddit']}"),
            "author": d.get("author", "[deleted]"),
            "ups": d.get("ups", 0),
            "num_comments": d.get("num_comments", 0),
            "created_utc": d.get("created_utc", 0),
            "permalink": f"https://www.reddit.com{d.get('permalink', '')}",
            "selftext": (d.get("selftext", "") or "")[:200],
            "url": d.get("url", ""),
            "is_self": d.get("is_self", False),
        })

    return jsonify({
        "posts": posts,
        "after": data.get("data", {}).get("after", ""),
    })


@app.route("/api/comments")
def api_comments():
    post_id = request.args.get("id", "").strip()
    if not post_id:
        return jsonify({"error": "缺少帖子ID"}), 400

    try:
        data = _reddit_get(f"{BASE}/comments/{post_id}.json", {"limit": 200})
    except Exception as e:
        return jsonify({"error": f"获取评论失败: {str(e)}"}), 500

    comments = []

    def extract(children, depth=0):
        for child in children:
            if child["kind"] != "t1":
                continue
            c = child["data"]
            comments.append({
                "author": c.get("author", "[deleted]"),
                "body": c.get("body", ""),
                "ups": c.get("ups", 0),
                "created_utc": c.get("created_utc", 0),
                "depth": depth,
            })
            # 递归处理回复
            replies = c.get("replies", "")
            if isinstance(replies, dict):
                extract(replies.get("data", {}).get("children", []), depth + 1)

    # data 是一个列表: [post_data, comments_data]
    if isinstance(data, list) and len(data) >= 2:
        extract(data[1].get("data", {}).get("children", []))

    return jsonify({"comments": comments, "total": len(comments)})


@app.route("/api/export", methods=["POST"])
def api_export():
    data = request.get_json()
    post_ids = data.get("ids", [])
    fmt = data.get("format", "csv")

    if not post_ids:
        return jsonify({"error": "请选择至少一个帖子"}), 400

    all_rows = []
    stats = {"total": 0, "total_ups": 0}

    for pid in post_ids:
        # 获取帖子信息
        try:
            pdata = _reddit_get(f"{BASE}/comments/{pid}.json", {"limit": 200})
        except Exception:
            continue

        if not isinstance(pdata, list) or len(pdata) < 2:
            continue

        post_info = pdata[0]["data"]["children"][0]["data"]
        title = post_info.get("title", "")
        author = post_info.get("author", "")
        subreddit = post_info.get("subreddit_name_prefixed", "")
        ups = post_info.get("ups", 0)
        permalink = f"https://www.reddit.com{post_info.get('permalink', '')}"

        comments = []

        def extract(cs, depth=0):
            for child in cs:
                if child["kind"] != "t1":
                    continue
                c = child["data"]
                comments.append({
                    "author": c.get("author", "[deleted]"),
                    "body": c.get("body", ""),
                    "ups": c.get("ups", 0),
                    "created_utc": c.get("created_utc", 0),
                    "depth": depth,
                })
                replies = c.get("replies", "")
                if isinstance(replies, dict):
                    extract(replies.get("data", {}).get("children", []), depth + 1)

        extract(pdata[1].get("data", {}).get("children", []))
        time.sleep(0.3)  # 避免触发限速

        for c in comments:
            all_rows.append([
                c["author"], c["body"], c["ups"],
                datetime.utcfromtimestamp(c["created_utc"]).strftime("%Y-%m-%d %H:%M"),
                title, author, subreddit, ups, permalink, c["depth"],
            ])
            stats["total"] += 1
            stats["total_ups"] += c["ups"]

    if not all_rows:
        return jsonify({"error": "没有获取到评论"}), 404

    date_str = datetime.now().strftime("%Y-%m-%d")
    filename = f"reddit_comments_{date_str}"

    if fmt == "xlsx":
        return _export_xlsx(all_rows, filename)
    elif fmt == "json":
        return _export_json(all_rows, filename, stats)
    else:
        return _export_csv(all_rows, filename)


def _export_csv(rows, filename):
    buf = io.StringIO()
    buf.write("\ufeff")
    writer = csv.writer(buf)
    writer.writerow(["评论作者", "评论内容", "点赞数", "发布时间",
                      "帖子标题", "帖子作者", "Subreddit", "帖子点赞", "帖子链接", "层级"])
    for row in rows:
        writer.writerow(row)
    buf.seek(0)
    return send_file(io.BytesIO(buf.getvalue().encode("utf-8")),
                     mimetype="text/csv", as_attachment=True,
                     download_name=f"{filename}.csv")


def _export_xlsx(rows, filename):
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill
    except ImportError:
        return jsonify({"error": "需要 openpyxl"}), 500

    wb = Workbook()
    ws = wb.active
    ws.title = "评论数据"
    headers = ["评论作者", "评论内容", "点赞数", "发布时间",
               "帖子标题", "帖子作者", "Subreddit", "帖子点赞", "帖子链接", "层级"]
    hf = Font(bold=True, color="FFFFFF", size=11)
    hb = PatternFill(start_color="1a1a1a", end_color="1a1a1a", fill_type="solid")
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.font = hf; cell.fill = hb
    for r, row in enumerate(rows, 2):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 70
    ws.column_dimensions["E"].width = 45
    ws.column_dimensions["I"].width = 45
    buf = io.BytesIO()
    wb.save(buf); buf.seek(0)
    return send_file(buf, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name=f"{filename}.xlsx")


def _export_json(rows, filename, stats):
    result = {"exported_at": datetime.now().isoformat(), "total": stats["total"],
              "total_ups": stats["total_ups"], "comments": []}
    for r in rows:
        result["comments"].append(dict(zip(
            ["author","body","ups","created","title","post_author","subreddit","post_ups","link","depth"], r)))
    buf = io.BytesIO()
    buf.write(json.dumps(result, ensure_ascii=False, indent=2).encode())
    buf.seek(0)
    return send_file(buf, mimetype="application/json", as_attachment=True,
                     download_name=f"{filename}.json")


if __name__ == "__main__":
    port = int(os.getenv("PORT", 5001))
    app.run(host="0.0.0.0", port=port, debug=True)
