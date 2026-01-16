import os
import zipfile
import uuid
from flask import Flask, render_template, request, send_file
# 导入 YaW
from YaW import process_txt_file 

app = Flask(__name__)

# 配置文件夹
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TEMP_FOLDER = os.path.join(BASE_DIR, 'temp_data')
os.makedirs(TEMP_FOLDER, exist_ok=True)

@app.route('/', methods=['GET'])
def index():
    return render_template('index.html')

@app.route('/process', methods=['POST'])
def process():
    raw_data = request.form.get('raw_data')
    if not raw_data:
        return "请粘贴内容！", 400

    # 1. 创建任务ID和文件夹
    task_id = str(uuid.uuid4())
    task_dir = os.path.join(TEMP_FOLDER, task_id)
    os.makedirs(task_dir, exist_ok=True)

    input_txt_path = os.path.join(task_dir, 'input.txt')

    try:
        # 2. 保存用户输入
        with open(input_txt_path, 'w', encoding='utf-8') as f:
            f.write(raw_data)

        # 3. 调用 YaW 处理
        result_data = process_txt_file(input_txt_path, task_dir, task_id)

        if not result_data['success']:
            return f"处理失败: {result_data['errors']}"

        # 4. 打包 Zip (保持原有功能)
        zip_filename = f"Bill_{task_id[:8]}.zip"
        zip_path = os.path.join(task_dir, zip_filename)
        
        with zipfile.ZipFile(zip_path, 'w') as zf:
            for file_path in result_data['files']:
                zf.write(file_path, arcname=os.path.basename(file_path))

        # 5. 渲染结果页面 (关键修改：多传一个 excel_name)
        # 这里的 excel_name 必须和 YaW.py 里生成的规则一致
        return render_template(
            'result.html', 
            stats=result_data, 
            download_id=task_id,
            zip_name=zip_filename,
            excel_name=f"result_{task_id}.xlsx" 
        )

    except Exception as e:
        return f"系统错误: {str(e)}", 500

@app.route('/download/<task_id>/<filename>')
def download_file(task_id, filename):
    # 这个路由很通用，只要文件名对，它就能下载 Excel 或 Zip
    file_path = os.path.join(TEMP_FOLDER, task_id, filename)
    if os.path.exists(file_path):
        return send_file(file_path, as_attachment=True)
    else:
        return "文件已过期或不存在", 404

if __name__ == '__main__':
    app.run(host='0.0.0.0', port=5000, debug=False)