# app.py - 仅作为 N8N 的 Web 前端
from flask import Flask, request, send_file
import requests
import io
from flask import Flask, request, send_file, render_template_string, jsonify
import requests
import re
import base64
import io
import pandas as pd
app = Flask(__name__)

# 👇 根据你的 N8N 部署方式调整 URL
N8N_WEBHOOK_URL = "http://192.168.2.3:5678/webhook/pdf-to-excel"
# 如果 N8N 在宿主机且 Flask 在 Docker，用上面
# 如果都在宿主机，用：http://192.168.2.3:5678/webhook/pdf-to-excel

HTML_TEMPLATE = '''
<!DOCTYPE html>
<html>
<head><title>N8N PDF 转 Excel</title></head>
<body style="text-align:center; margin-top:50px;">
  <h2>📤 转换 PDF 表格为 Excel</h2>
  <form id="uploadForm" enctype="multipart/form-data">
    <input type="file" name="testpdf" accept=".pdf" required />
    <br><br>
    <button type="submit">上传并转换</button>
  </form>
  <div id="status" style="margin-top:20px; color:red;"></div>

  <script>
    document.getElementById('uploadForm').addEventListener('submit', async (e) => {
      e.preventDefault();
      const formData = new FormData(e.target);
      const status = document.getElementById('status');
      status.textContent = '正在处理...';

      try {
        const res = await fetch('/upload', { method: 'POST', body: formData });
        if (res.headers.get('content-type')?.includes('spreadsheet')) {
          const blob = await res.blob();
          const url = URL.createObjectURL(blob);
          const a = document.createElement('a');
          a.href = url;
          a.download = 'quotation.xlsx';
          a.click();
          URL.revokeObjectURL(url);
          status.textContent = '✅ 下载完成！';
        } else {
          const text = await res.text();
          status.textContent = '❌ 错误: ' + text;
        }
      } catch (err) {
        status.textContent = '❌ 请求失败: ' + err.message;
      }
    });
  </script>
</body>
</html>
'''

@app.route('/')
def index():
    return HTML_TEMPLATE

@app.route('/upload', methods=['POST'])
def upload_to_n8n():
    if 'testpdf' not in request.files:
        return "No file uploaded", 400

    pdf_file = request.files['testpdf']
    if not pdf_file.filename.lower().endswith('.pdf'):
        return "Only PDF allowed", 400

    # 转发文件到 N8N Webhook
    files = {'testpdf': (pdf_file.filename, pdf_file.read(), 'application/pdf')}
    try:
        resp = requests.post(N8N_WEBHOOK_URL, files=files, timeout=120)
        if resp.status_code != 200:
            return f"N8N error: {resp.text}", 500

        # 检查是否是 Excel 文件
        content_type = resp.headers.get('content-type', '')
        if 'spreadsheet' not in content_type and 'octet-stream' not in content_type:
            return f"Unexpected response from N8N: {resp.text[:200]}", 500

        # 流式返回 Excel
        excel_data = io.BytesIO(resp.content)
        return send_file(
            excel_data,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            as_attachment=True,
            download_name='quotation.xlsx'
        )
    except Exception as e:
        return f"Proxy error: {str(e)}", 500
@app.route('/debug-html', methods=['POST'])
def debug_html():
    data = request.json
    b64 = data.get('html')
    html = base64.b64decode(b64).decode('utf-8')
    styled = re.sub(r'(<table)', r'<table border="1" style="border:1px solid #ccc;"', html)
    return f"<html><body>{styled}</body></html>"
@app.route('/convert', methods=['POST'])
def convert():
    data = request.json
    b64_html = data.get('html')
    if not b64_html:
        return jsonify({"error": "缺少 'html' 字段"}), 400

    try:
        html = base64.b64decode(b64_html).decode('utf-8')
        if not html.strip():
            return jsonify({"error": "HTML 内容为空"}), 400

        # pandas 自动处理 colspan/rowspan！
        dfs = pd.read_html(io.StringIO(html), header=0, keep_default_na=False, na_values=[])

        if not dfs:
            return jsonify({"error": "未找到有效表格"}), 400

        output = io.BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            for idx, df in enumerate(dfs):
                # 清理：替换 NaN 为 ""，重命名列避免重复
                df = df.fillna("").astype(str)
                # 移除全空列（可选）
                df = df.loc[:, ~(df == "").all(axis=0)]

                sheet_name = f"Sheet_{idx + 1}"
                if len(sheet_name) > 31:
                    sheet_name = f"S{idx+1}_{len(df)}rows"
                df.to_excel(writer, index=False, sheet_name=sheet_name[:31])

        output.seek(0)
        return send_file(
            output,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            as_attachment=True,
            download_name='mineru_tables.xlsx'
        )
    except Exception as e:
        import traceback
        print("Convert error:", traceback.format_exc())
        return jsonify({"error": str(e)}), 500


if __name__ == '__main__':
    app.run(host='0.0.0.0', port=9000)