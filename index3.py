# app.py
"""
Simple Flask web app to view your Excel (data.xlsx) in a readable web UI.
Features:
- Show column list and full table with paging
- Show "broken" items (auto-detect status column containing 'สถาน')
- Search by column
- Show detail page per item (by ID)
- Export current view or full table as CSV/XLSX

Single-file app: just save as app.py and run.
"""
from flask import Flask, request, render_template_string, send_file, redirect, url_for
import pandas as pd
from io import BytesIO
import os

# ---------- CONFIG ----------
MAIN_FILE = "data.xlsx"  # must be in same folder or give full path
ID_COL = "รหัสครุภัณฑ์"  # change if your ID column name differs
PAGE_SIZE_DEFAULT = 20

app = Flask(__name__)

# ---------- UTIL ----------

def load_df():
    if not os.path.exists(MAIN_FILE):
        # Return empty DF with some sensible defaults
        return pd.DataFrame(columns=[ID_COL, "ชื่อครุภัณฑ์", "สถานที่ใช้งาน", "สถานะการใช้งาน"])
    df = pd.read_excel(MAIN_FILE)
    df.columns = df.columns.str.strip()
    return df


def find_status_column(df: pd.DataFrame):
    for c in df.columns:
        if "สถาน" in c:
            return c
    return None


# ---------- ROUTES ----------

@app.route("/")
def index():
    df = load_df()
    cols = list(df.columns)

    # Query params: page, per_page, sort_by, q_col, q_text
    page = max(1, int(request.args.get("page", 1)))
    per_page = max(1, int(request.args.get("per_page", PAGE_SIZE_DEFAULT)))
    sort_by = request.args.get("sort_by", "")
    q_col = request.args.get("q_col", "")
    q_text = request.args.get("q_text", "")

    view = df.copy()
    if q_col and q_text and q_col in view.columns:
        view = view[view[q_col].astype(str).str.contains(q_text, case=False, na=False)]

    if sort_by and sort_by in view.columns:
        view = view.sort_values(by=sort_by)

    total = len(view)
    start = (page - 1) * per_page
    end = start + per_page
    page_df = view.iloc[start:end]

    # Render table as HTML via Jinja and Bootstrap
    template = """
    <!doctype html>
    <html lang="th">
    <head>
      <meta charset="utf-8">
      <meta name="viewport" content="width=device-width, initial-scale=1">
      <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/css/bootstrap.min.css" rel="stylesheet">
      <title>Viewer - data.xlsx</title>
    </head>
    <body class="p-4">
    <div class="container">
      <h1 class="mb-3">ตัวดูข้อมูลครุภัณฑ์</h1>

      <div class="mb-3">
        <strong>คอลัมน์:</strong>
        {% for c in cols %}
          <span class="badge bg-secondary">{{ c }}</span>
        {% endfor %}
      </div>

      <form method="get" class="row g-2 align-items-end mb-3">
        <div class="col-auto">
          <label class="form-label">ค้นโดยคอลัมน์</label>
          <select name="q_col" class="form-select">
            <option value="">--</option>
            {% for c in cols %}
              <option value="{{c}}" {% if c==q_col %}selected{% endif %}>{{c}}</option>
            {% endfor %}
          </select>
        </div>
        <div class="col-auto">
          <label class="form-label">คำค้น</label>
          <input name="q_text" value="{{ q_text }}" class="form-control" />
        </div>
        <div class="col-auto">
          <label class="form-label">เรียงโดย</label>
          <select name="sort_by" class="form-select">
            <option value="">--</option>
            {% for c in cols %}
              <option value="{{c}}" {% if c==sort_by %}selected{% endif %}>{{c}}</option>
            {% endfor %}
          </select>
        </div>
        <div class="col-auto">
          <label class="form-label">ต่อหน้า</label>
          <input name="per_page" type="number" min="1" value="{{ per_page }}" class="form-control" />
        </div>
        <div class="col-auto">
          <button class="btn btn-primary">ค้นหา / อัปเดต</button>
        </div>
        <div class="col-auto">
          <a class="btn btn-outline-success" href="/broken">รายการชำรุด</a>
        </div>
        <div class="col-auto">
          <a class="btn btn-outline-secondary" href="/export?format=csv">ส่งออก CSV</a>
          <a class="btn btn-outline-secondary" href="/export?format=xlsx">ส่งออก XLSX</a>
        </div>
      </form>

      <div class="table-responsive">
        {{ table_html|safe }}
      </div>

      <nav class="mt-3">
        <ul class="pagination">
          {% if page>1 %}
            <li class="page-item"><a class="page-link" href="?page={{page-1}}&per_page={{per_page}}&q_col={{q_col}}&q_text={{q_text}}&sort_by={{sort_by}}">ก่อนหน้า</a></li>
          {% endif %}
          <li class="page-item disabled"><span class="page-link">หน้า {{page}} / {{ pages }}</span></li>
          {% if end < total %}
            <li class="page-item"><a class="page-link" href="?page={{page+1}}&per_page={{per_page}}&q_col={{q_col}}&q_text={{q_text}}&sort_by={{sort_by}}">ถัดไป</a></li>
          {% endif %}
        </ul>
      </nav>

    </div>
    </body>
    </html>
    """

    pages = (total + per_page - 1) // per_page if per_page>0 else 1
    # convert page_df to HTML table, add link to detail per ID if ID_COL exists
    if ID_COL in page_df.columns:
        df_tmp = page_df.copy()
        df_tmp = df_tmp.reset_index(drop=True)
        # create detail link
        df_tmp[ID_COL] = df_tmp[ID_COL].apply(lambda v: f'<a href="/item/{v}">{v}</a>')
        table_html = df_tmp.to_html(classes="table table-sm table-striped", index=False, escape=False)
    else:
        table_html = page_df.to_html(classes="table table-sm table-striped", index=False)

    return render_template_string(template,
                                  cols=cols,
                                  table_html=table_html,
                                  page=page,
                                  per_page=per_page,
                                  pages=pages,
                                  total=total,
                                  start=start+1,
                                  end=min(end,total),
                                  q_col=q_col,
                                  q_text=q_text,
                                  sort_by=sort_by)


@app.route('/item/<id_value>')
def item_detail(id_value):
    df = load_df()
    if ID_COL not in df.columns:
        return f"ไม่พบคอลัมน์ {ID_COL} ในไฟล์", 400
    rows = df[df[ID_COL].astype(str) == str(id_value)]
    if rows.empty:
        return f"ไม่พบรายการที่มี {ID_COL} = {id_value}", 404
    row = rows.iloc[0]
    template = """
    <!doctype html>
    <html lang="th">
    <head><meta charset="utf-8"><link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/css/bootstrap.min.css" rel="stylesheet"><title>Detail</title></head>
    <body class="p-4"><div class="container"><h3>รายละเอียด: {{ id }}</h3><table class="table table-bordered">
    {% for k,v in items %}
      <tr><th style="width:30%">{{k}}</th><td>{{v}}</td></tr>
    {% endfor %}
    </table>
    <a class="btn btn-secondary" href="/">กลับ</a>
    </div></body></html>
    """
    items = [(c, row[c]) for c in df.columns]
    return render_template_string(template, id=id_value, items=items)


@app.route('/broken')
def broken_list():
    df = load_df()
    status_col = find_status_column(df)
    if not status_col:
        return "ไม่พบคอลัมน์สถานะในไฟล์", 400
    res = df[df[status_col].astype(str).str.contains('ชำรุด', na=False)]
    # reuse index page rendering but with filtered df
    # we'll render a simple page
    html = res.to_html(classes="table table-sm table-striped", index=False)
    return f"<html><head><meta charset='utf-8'><link href='https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/css/bootstrap.min.css' rel='stylesheet'></head><body class='p-4'><div class='container'><h3>รายการชำรุด ({len(res)})</h3>{html}<a class='btn btn-secondary' href='/'>กลับ</a></div></body></html>"


@app.route('/export')
def export():
    fmt = request.args.get('format', 'csv').lower()
    df = load_df()
    buf = BytesIO()
    if fmt in ['xlsx', 'xls', 'excel']:
        with pd.ExcelWriter(buf, engine='openpyxl') as writer:
            df.to_excel(writer, index=False)
        buf.seek(0)
        return send_file(buf, as_attachment=True, download_name='export.xlsx', mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    else:
        df.to_csv(buf, index=False, encoding='utf-8-sig')
        buf.seek(0)
        return send_file(buf, as_attachment=True, download_name='export.csv', mimetype='text/csv')


if __name__ == '__main__':
    # For development only. In production, use a WSGI server.
    app.run(debug=True)
