from flask import Flask, request, jsonify, send_file, send_from_directory
from werkzeug.utils import secure_filename
import os
import uuid
from ppt_processor import PPTProcessor

app = Flask(__name__, static_folder='static')

# 配置
UPLOAD_FOLDER = 'uploads'
OUTPUT_FOLDER = 'outputs'
TEMPLATE_FOLDER = 'templates'
ALLOWED_EXTENSIONS = {'pptx'}

# 确保目录存在
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['OUTPUT_FOLDER'] = OUTPUT_FOLDER
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024  # 50MB max file size

# 初始化 PPT 处理器
ppt_processor = PPTProcessor(TEMPLATE_FOLDER)


def allowed_file(filename):
    """检查文件扩展名是否允许"""
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS


@app.route('/')
def index():
    """首页"""
    return send_from_directory('static', 'index.html')


@app.route('/<path:filename>')
def serve_static(filename):
    """提供静态文件"""
    return send_from_directory('static', filename)


@app.route('/api/upload', methods=['POST'])
def upload_file():
    """
    上传 PPT 文件
    返回：文件 ID 和每页的预览信息
    """
    if 'file' not in request.files:
        return jsonify({'error': '没有文件'}), 400
    
    file = request.files['file']
    
    if file.filename == '':
        return jsonify({'error': '未选择文件'}), 400
    
    if not allowed_file(file.filename):
        return jsonify({'error': '只支持 .pptx 文件'}), 400
    
    try:
        # 生成唯一文件 ID
        file_id = str(uuid.uuid4())
        filename = secure_filename(file.filename)
        file_path = os.path.join(app.config['UPLOAD_FOLDER'], f"{file_id}_{filename}")
        file.save(file_path)
        
        # 提取 PPT 信息
        slide_info = ppt_processor.extract_slide_info(file_path)
        
        return jsonify({
            'file_id': file_id,
            'filename': filename,
            'slides': slide_info
        })
    
    except Exception as e:
        return jsonify({'error': f'处理文件时出错: {str(e)}'}), 500


@app.route('/api/preview/<file_id>/<int:slide_index>', methods=['GET'])
def get_slide_preview(file_id, slide_index):
    """
    获取指定幻灯片的预览图
    """
    try:
        # 查找文件
        files = [f for f in os.listdir(app.config['UPLOAD_FOLDER']) if f.startswith(file_id)]
        if not files:
            return jsonify({'error': '文件不存在'}), 404
        
        file_path = os.path.join(app.config['UPLOAD_FOLDER'], files[0])
        
        # 生成预览图
        preview_path = ppt_processor.generate_slide_preview(file_path, slide_index)
        
        if preview_path and os.path.exists(preview_path):
            return send_file(preview_path, mimetype='image/png')
        else:
            return jsonify({'error': '无法生成预览'}), 500
    
    except Exception as e:
        print(f"预览错误: {e}")
        return jsonify({'error': f'生成预览时出错: {str(e)}'}), 500


@app.route('/api/beautify', methods=['POST'])
def beautify_ppt():
    """
    美化 PPT
    接收：file_id 和每页的类型标注
    返回：美化后的文件下载链接
    """
    try:
        data = request.json
        file_id = data.get('file_id')
        slide_types = data.get('slide_types')  # [{"index": 0, "type": "Title"}, ...]
        
        if not file_id or not slide_types:
            return jsonify({'error': '缺少必要参数'}), 400
        
        # 查找原文件
        files = [f for f in os.listdir(app.config['UPLOAD_FOLDER']) if f.startswith(file_id)]
        if not files:
            return jsonify({'error': '文件不存在'}), 404
        
        input_path = os.path.join(app.config['UPLOAD_FOLDER'], files[0])
        output_filename = f"beautified_{files[0].split('_', 1)[1]}"
        output_path = os.path.join(app.config['OUTPUT_FOLDER'], output_filename)
        
        # 执行美化
        ppt_processor.beautify_ppt(input_path, output_path, slide_types)
        
        return jsonify({
            'success': True,
            'download_url': f'/api/download/{output_filename}'
        })
    
    except Exception as e:
        return jsonify({'error': f'美化 PPT 时出错: {str(e)}'}), 500


@app.route('/api/download/<filename>', methods=['GET'])
def download_file(filename):
    """下载美化后的 PPT"""
    try:
        file_path = os.path.join(app.config['OUTPUT_FOLDER'], filename)
        if not os.path.exists(file_path):
            return jsonify({'error': '文件不存在'}), 404
        
        return send_file(
            file_path,
            as_attachment=True,
            download_name=filename,
            mimetype='application/vnd.openxmlformats-officedocument.presentationml.presentation'
        )
    
    except Exception as e:
        return jsonify({'error': f'下载文件时出错: {str(e)}'}), 500


@app.route('/api/template-types', methods=['GET'])
def get_template_types():
    """获取所有可用的模板类型"""
    return jsonify({
        'types': ppt_processor.get_available_types()
    })


@app.route('/api/generate-outline', methods=['POST'])
def generate_outline():
    """
    使用 AI 生成 PPT 大纲
    """
    try:
        data = request.json
        topic = data.get('topic', '')
        
        if not topic:
            return jsonify({'error': '缺少主题'}), 400
        
        # 生成大纲
        outline = ppt_processor.generate_ppt_outline(topic)
        
        return jsonify({
            'success': True,
            'outline': outline
        })
    
    except Exception as e:
        return jsonify({'error': f'生成大纲时出错: {str(e)}'}), 500


@app.route('/api/generate-from-outline', methods=['POST'])
def generate_from_outline():
    """
    从大纲生成 PPT
    """
    try:
        data = request.json
        outline = data.get('outline', [])
        
        if not outline:
            return jsonify({'error': '缺少大纲数据'}), 400
        
        # 生成输出文件名
        output_filename = f"generated_{uuid.uuid4().hex[:8]}.pptx"
        output_path = os.path.join(app.config['OUTPUT_FOLDER'], output_filename)
        
        # 从大纲生成 PPT
        ppt_processor.create_ppt_from_outline(outline, output_path)
        
        return jsonify({
            'success': True,
            'download_url': f'/api/download/{output_filename}'
        })
    
    except Exception as e:
        return jsonify({'error': f'生成 PPT 时出错: {str(e)}'}), 500


if __name__ == '__main__':
    print("🚀 PPT Beautifier 启动中...")
    print("📍 访问: http://localhost:5000")
    app.run(debug=True, host='0.0.0.0', port=5000)
