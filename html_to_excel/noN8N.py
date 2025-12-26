# excel_converter.py - 带 Web UI 的 PDF 转 Excel 服务
from flask import Flask, request, send_file, render_template_string, jsonify
import requests
import re
import base64
import io
import pandas as pd

app = Flask(__name__)

# 根据实际环境调整：Docker 内用 host.docker.internal，物理机/VM 用 192.168.2.3
PDF_PARSE_URL = "http://host.docker.internal:8000/file_parse"
# 如果部署在非 Docker 环境，建议改为：
# PDF_PARSE_URL = "http://192.168.2.3:8000/file_parse"

# 简单的 HTML 上传页面
HTML_TEMPLATE = '''
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <title>PDF 转 Excel</title>
    <style>
        body {
            font-family: Arial, sans-serif;
            max-width: 600px;
            margin: 50px auto;
            padding: 20px;
            text-align: center;
        }
        h1 {
            color: #2c3e50;
        }
        input[type="file"] {
            margin: 20px 0;
        }
        button {
            background-color: #3498db;
            color: white;
            border: none;
            padding: 10px 20px;
            font-size: 16px;
            border-radius: 5px;
            cursor: pointer;
        }
        button:hover {
            background-color: #2980b9;
        }
        .status {
            margin-top: 20px;
            color: #e74c3c;
        }
    </style>
</head>
<body>
    <h1>📄 PDF 转 Excel 表格</h1>
    <form id="uploadForm" enctype="multipart/form-data">
        <input type="file" name="file" accept=".pdf" required />
        <br>
        <button type="submit">上传并转换</button>
    </form>
    <div class="status" id="status"></div>

    <script>
        document.getElementById('uploadForm').addEventListener('submit', async (e) => {
            e.preventDefault();
            const formData = new FormData(e.target);
            const statusDiv = document.getElementById('status');
            statusDiv.textContent = '处理中，请稍候...';

            try {
                const response = await fetch('/upload', {
                    method: 'POST',
                    body: formData
                });

                if (response.ok && response.headers.get('content-type')?.includes('spreadsheet')) {
                    // 触发文件下载
                    const blob = await response.blob();
                    const url = window.URL.createObjectURL(blob);
                    const a = document.createElement('a');
                    a.href = url;
                    a.download = 'quotation.xlsx';
                    document.body.appendChild(a);
                    a.click();
                    window.URL.revokeObjectURL(url);
                    a.remove();
                    statusDiv.textContent = '✅ 转换成功！文件已下载。';
                } else {
                    const error = await response.json().catch(() => ({error: "未知错误"}));
                    statusDiv.textContent = '❌ 错误: ' + (error.error || "服务器返回非 Excel 内容");
                }
            } catch (err) {
                statusDiv.textContent = '❌ 网络错误: ' + err.message;
            }
        });
    </script>
</body>
</html>
'''


@app.route('/')
def index():
    """返回上传页面"""
    return render_template_string(HTML_TEMPLATE)


@app.route('/upload', methods=['POST'])
def upload_pdf():
    """
    接收 PDF 文件，调用解析服务，返回 Excel
    """
    if 'file' not in request.files:
        return jsonify({"error": "未上传文件"}), 400

    pdf_file = request.files['file']
    if pdf_file.filename == '':
        return jsonify({"error": "文件名为空"}), 400

    if not pdf_file.filename.lower().endswith('.pdf'):
        return jsonify({"error": "仅支持 PDF 文件"}), 400

    files = {'files': (pdf_file.filename, pdf_file.read(), 'application/pdf')}
    data = {
        "return_middle_json": "false",
        "return_model_output": "false",
        "return_md": "true",
        "return_images": "false",
        "end_page_id": "99999",
        "parse_method": "auto",
        "start_page_id": "0",
        "lang_list": "en",
        "output_dir": "./output",
        "server_url": "string",
        "return_content_list": "false",
        "backend": "pipeline",
        "table_enable": "true",
        "response_format_zip": "false",
        "formula_enable": "true"
    }

    try:
        resp = requests.post(PDF_PARSE_URL, files=files, data=data, timeout=120)
        resp.raise_for_status()
        result = resp.json()

        md_content = result.get("results", {}).get("2", {}).get("md_content", "")
        if not md_content:
            return jsonify({"error": "解析服务未返回 Markdown 内容"}), 500

        tables = re.findall(r'(<table[^>]*>.*?</table>)', md_content, re.DOTALL | re.IGNORECASE)
        if not tables:
            return jsonify({"error": "未在 PDF 中找到表格"}), 400

        html_table = tables[-1]
        df_list = pd.read_html(io.StringIO(html_table), header=0)
        if not df_list:
            return jsonify({"error": "无法解析 HTML 表格"}), 500

        df = df_list[-1].fillna("")
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df.to_excel(writer, index=False, sheet_name='Quotation')
        output.seek(0)

        return send_file(
            output,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            as_attachment=True,
            download_name='quotation.xlsx'
        )

    except requests.RequestException as e:
        return jsonify({"error": f"解析服务异常: {str(e)}"}), 500
    except Exception as e:
        return jsonify({"error": f"内部错误: {str(e)}"}), 500


# 可选：保留 /convert 接口供 n8n 使用
@app.route('/convert', methods=['POST'])
def convert():
    data = request.json
    b64_html = data.get('html')
    if not b64_html:
        return jsonify({"error": "缺少 'html' 字段"}), 400

    try:
        html = base64.b64decode(b64_html).decode('utf-8')
        dfs = pd.read_html(io.StringIO(html), header=0)
        if not dfs:
            return jsonify({"error": "HTML 中无有效表格"}), 400

        df = dfs[-1].fillna("")
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df.to_excel(writer, index=False, sheet_name='Quotation')
        output.seek(0)

        return send_file(
            output,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            as_attachment=True,
            download_name='quotation.xlsx'
        )
    except Exception as e:
        return jsonify({"error": str(e)}), 500


if __name__ == '__main__':
    print("🚀 服务启动中... 请在浏览器打开 http://192.168.2.3:9000")
    app.run(host='0.0.0.0', port=9000, debug=False)