import os
import zipfile
import uuid
import shutil
import time
import threading
from flask import Flask, render_template, request, send_file
from YaW import process_txt_file 

app = Flask(__name__)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TEMP_FOLDER = os.path.join(BASE_DIR, 'temp_data')
os.makedirs(TEMP_FOLDER, exist_ok=True)

# === 新增：自动清理任务 ===
def clean_temp_folder():
    """
    每隔 3 分钟自动清空 temp_data 文件夹
    """
    while True:
        # 等待 3 分钟 (180秒)
        time.sleep(300)
        
        print(f"[{time.strftime('%H:%M:%S')}] 开始自动清理临时文件...")
        try:
            # 遍历 temp_data 目录下的所有内容
            for filename in os.listdir(TEMP_FOLDER):
                file_path = os.path.join(TEMP_FOLDER, filename)
                try:
                    if os.path.isfile(file_path) or os.path.islink(file_path):
                        os.unlink(file_path) # 删除文件
                    elif os.path.isdir(file_path):
                        shutil.rmtree(file_path) # 删除文件夹
                except Exception as e:
                    print(f"删除 {file_path} 失败: {e}")
            print("清理完成。")
        except Exception as e:
            print(f"清理过程出错: {e}")

@app.route('/', methods=['GET'])
def index():
    return render_template('index.html')

@app.route('/process', methods=['POST'])
def process():
    raw_data = request.form.get('raw_data')
    if not raw_data:
        return "请粘贴内容！", 400

    task_id = str(uuid.uuid4())
    task_dir = os.path.join(TEMP_FOLDER, task_id)
    os.makedirs(task_dir, exist_ok=True)

    input_txt_path = os.path.join(task_dir, 'input.txt')

    try:
        with open(input_txt_path, 'w', encoding='utf-8') as f:
            f.write(raw_data)

        # 调用处理逻辑
        result_data = process_txt_file(input_txt_path, task_dir, task_id)

        if not result_data['success']:
            return f"处理失败: {result_data['errors']}"

        # 打包 Zip
        zip_filename = "Sophia_data_package.zip"
        zip_path = os.path.join(task_dir, zip_filename)
        
        with zipfile.ZipFile(zip_path, 'w') as zf:
            for file_path in result_data['files']:
                zf.write(file_path, arcname=os.path.basename(file_path))

        # 获取动态生成的文件名
        dynamic_name = result_data.get('final_excel_name', 'result.xlsx')
        
        return render_template(
            'result.html', 
            stats=result_data, 
            download_id=task_id,
            zip_name=zip_filename,
            excel_name=dynamic_name
        )

    except Exception as e:
        return f"系统错误: {str(e)}", 500

@app.route('/download/<task_id>/<filename>')
def download_file(task_id, filename):
    file_path = os.path.join(TEMP_FOLDER, task_id, filename)
    if os.path.exists(file_path):
        return send_file(file_path, as_attachment=True)
    else:
        return "文件已过期（可能已被系统自动清理）", 404

if __name__ == '__main__':
    # === 启动清理线程 ===
    # daemon=True 表示当主程序退出时，这个清理线程也会自动退出，不会卡死
    cleaner_thread = threading.Thread(target=clean_temp_folder, daemon=True)
    cleaner_thread.start()
    
    app.run(host='0.0.0.0', port=5000, debug=False)