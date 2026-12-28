"""Self-contained, path-free HTML summary of a TinyRepro report."""
from html import escape


def _e(value):
    return escape(str(value), quote=True)


def render_html(report):
    """Render a share-friendly HTML summary without cells, cwd or rerun paths."""
    before, after = report["before"], report["after"]
    search = report["search"]
    numbers = report["original_data_row_numbers"]
    shown_numbers = numbers[:1000]
    rows_html = []
    for label, item in (("缩减前 / Before", before), ("缩减后 / After", after)):
        rows_html.append(
            f"<tr><th scope='row'>{_e(label)}</th><td>{_e(item['rows'])}</td>"
            f"<td>{_e(item['bytes'])}</td><td><code>{_e(item['sha256'])}</code></td></tr>"
        )
    outcome_rows = "".join(
        f"<tr><th scope='row'>{_e(name)}</th><td>{_e(count)}</td></tr>"
        for name, count in sorted(search["outcomes"].items())
    )
    headers = ", ".join(_e(h) for h in report["schema"]["headers"])
    numbers_text = ", ".join(_e(n) for n in shown_numbers)
    if len(numbers) > len(shown_numbers):
        numbers_text += f" … (+{len(numbers) - len(shown_numbers)} more)"
    minimal_text = "是 / yes" if search.get("one_row_minimal_verified") else "否 / no"
    return (
        "<!doctype html><html lang='zh-CN'><head><meta charset='utf-8'>"
        "<meta name='viewport' content='width=device-width,initial-scale=1'>"
        "<meta http-equiv='Content-Security-Policy' content=\"default-src 'none'; style-src 'unsafe-inline'; base-uri 'none'\">"
        "<title>TinyRepro 缩减报告</title><style>"
        "body{font:16px/1.5 system-ui,sans-serif;max-width:60rem;margin:2rem auto;padding:0 1rem;color:#1b2a26}"
        "table{border-collapse:collapse;width:100%;margin:.6rem 0 1.2rem}"
        "th,td{border-bottom:1px solid #d6dfdc;padding:.4rem;text-align:left;vertical-align:top;overflow-wrap:anywhere}"
        "code{overflow-wrap:anywhere}.note{background:#f3f6f4;padding:.8rem;border-left:4px solid #38685a}"
        "</style></head><body><main>"
        f"<h1>TinyRepro {_e(report['version'])} 缩减报告</h1>"
        f"<p><strong>失败签名 / Signature</strong>：<code>{_e(report['signature'])}</code></p>"
        "<table><tr><th>阶段</th><th>行数</th><th>字节</th><th>SHA-256</th></tr>"
        + "".join(rows_html) + "</table>"
        f"<p>保留原始数据行号（1 基） / Original data rows：{numbers_text or '（空）'}</p>"
        f"<p>搜索停止 / Stop reason：<code>{_e(search['stop'])}</code> · "
        f"检查次数 / Checks：{_e(search['checks'])} / {_e(search['max_checks'])} · "
        f"搜索穷尽且无不确定结果：{minimal_text}</p>"
        f"<p>表头 / Headers：{headers}</p>"
        "<h2>检查器结果计数</h2><table><tr><th>Outcome</th><th>Count</th></tr>"
        + outcome_rows + "</table>"
        "<p class='note'><strong>隐私说明</strong>：此 HTML 不包含数据单元格、原始输入路径、工作目录或完整复跑命令。"
        "同目录的 report.json 包含路径与复跑参数，分享 JSON 前请审阅其中内容。</p>"
        "</main></body></html>\n"
    )
