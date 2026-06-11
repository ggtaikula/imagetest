from flask import Flask, request, jsonify, render_template, send_file
from flask_cors import CORS
import sqlite3
from datetime import datetime
import openpyxl
from openpyxl.styles import Font
import io
import os
import random
from pathlib import Path
import pandas as pd
import uuid
import json

app = Flask(__name__)
CORS(app)

# ========== 配置 ==========
app.config['IMAGES_FOLDER'] = 'static/images'
IMAGES_PER_MODEL = 1        # 测试用：每个模型抽4张
TARGET_SCORES_PER_IMAGE = 2  # 测试用：每张目标2次
IMAGES_PER_SESSION = 10      # 每次加载10张到队列

# ========== 加载提示词Excel ==========
def load_prompts():
    try:
        df = pd.read_excel('cn_en_prompts.xlsx', sheet_name='中英对照')
        prompts = {}
        for _, row in df.iterrows():
            seq = str(row['序号']).zfill(3)
            prompts[seq] = {
                'zh': row['中文'],
                'en': row['英文']
            }
        print(f"✅ 已加载 {len(prompts)} 条提示词")
        return prompts
    except Exception as e:
        print(f"⚠️ 加载提示词失败: {e}")
        return {}

PROMPTS = load_prompts()

# ========== 初始化数据库（新增 session 和 draft 表） ==========
def init_db():
    conn = sqlite3.connect('scores.db')
    
    # 模型表
    conn.execute('''
        CREATE TABLE IF NOT EXISTS models (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT UNIQUE NOT NULL
        )
    ''')
    
    # 图片统计表
    conn.execute(f'''
        CREATE TABLE IF NOT EXISTS image_stats (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            image_path TEXT UNIQUE NOT NULL,
            model_id INTEGER,
            total_scores INTEGER DEFAULT 0,
            target_scores INTEGER DEFAULT {TARGET_SCORES_PER_IMAGE},
            is_complete INTEGER DEFAULT 0,
            prompt_zh TEXT DEFAULT '',
            prompt_en TEXT DEFAULT '',
            FOREIGN KEY (model_id) REFERENCES models (id)
        )
    ''')
    
    # 评分明细表（3个维度：quality, realism, consistency）
    conn.execute('''
        CREATE TABLE IF NOT EXISTS scores (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT NOT NULL,
            image_path TEXT NOT NULL,
            quality REAL NOT NULL,
            realism REAL NOT NULL,
            consistency REAL NOT NULL,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            UNIQUE(username, image_path)
        )
    ''')
    
    # 新增：Session 表
    conn.execute('''
        CREATE TABLE IF NOT EXISTS sessions (
            session_id TEXT PRIMARY KEY,
            username TEXT NOT NULL,
            assigned_images TEXT NOT NULL,  -- JSON 数组，存储该用户需要评的所有图片路径
            submitted INTEGER DEFAULT 0,     -- 0:未提交, 1:已提交
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            submitted_at TIMESTAMP
        )
    ''')
    
    # 新增：草稿表（单张保存，最终提交前）
    conn.execute('''
        CREATE TABLE IF NOT EXISTS drafts (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            session_id TEXT NOT NULL,
            image_path TEXT NOT NULL,
            quality REAL,
            realism REAL,
            consistency REAL,
            saved_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            UNIQUE(session_id, image_path),
            FOREIGN KEY (session_id) REFERENCES sessions (session_id)
        )
    ''')
    
    conn.commit()
    conn.close()

# ========== 扫描并初始化图片 ==========
def init_image_stats():
    images_path = Path(app.config['IMAGES_FOLDER'])
    
    if not images_path.exists():
        print(f"⚠️ 图片文件夹不存在: {images_path}")
        return False
    
    conn = sqlite3.connect('scores.db')
    total_images = 0
    
    for model_dir in images_path.iterdir():
        if not model_dir.is_dir():
            continue
        
        all_images = []
        for ext in ['*.jpg', '*.jpeg', '*.png', '*.gif', '*.webp', '*.bmp']:
            all_images.extend(model_dir.glob(ext))
        
        if not all_images:
            print(f"⚠️ {model_dir.name}: 没有找到图片")
            continue
        
        sample_size = min(IMAGES_PER_MODEL, len(all_images))
        selected_images = random.sample(all_images, sample_size)
        
        conn.execute('INSERT OR IGNORE INTO models (name) VALUES (?)', (model_dir.name,))
        conn.commit()
        
        model = conn.execute('SELECT id FROM models WHERE name = ?', (model_dir.name,)).fetchone()
        model_id = model[0]
        
        for img in selected_images:
            image_path = f'/static/images/{model_dir.name}/{img.name}'
            filename = img.stem
            seq = filename[:3]
            prompt = PROMPTS.get(seq, {'zh': '无描述', 'en': 'No description'})
            
            conn.execute('''
                INSERT OR IGNORE INTO image_stats (image_path, model_id, target_scores, prompt_zh, prompt_en)
                VALUES (?, ?, ?, ?, ?)
            ''', (image_path, model_id, TARGET_SCORES_PER_IMAGE, prompt['zh'], prompt['en']))
        
        total_images += len(selected_images)
        print(f"✅ {model_dir.name}: 抽取 {len(selected_images)}/{len(all_images)} 张")
    
    conn.commit()
    conn.close()
    
    print(f"\n📊 总计: {total_images} 张图片，每张目标 {TARGET_SCORES_PER_IMAGE} 次")
    return total_images > 0

# ========== 辅助函数 ==========
def get_all_images():
    """获取所有待评分的图片列表"""
    conn = sqlite3.connect('scores.db')
    images = conn.execute('''
        SELECT i.image_path, i.prompt_zh, i.prompt_en, m.name as model_name
        FROM image_stats i
        JOIN models m ON i.model_id = m.id
        ORDER BY i.id
    ''').fetchall()
    conn.close()
    
    return [{
        'image_path': row[0],
        'prompt_zh': row[1],
        'prompt_en': row[2],
        'model_name': row[3]
    } for row in images]

# ========== API 接口 ==========

@app.route('/api/session/start', methods=['POST'])
def start_session():
    """创建新评分会话 - 只分配未完成的图片"""
    data = request.json
    username = data.get('username')
    
    if not username:
        return jsonify({'error': '请提供用户名'}), 400
    
    conn = sqlite3.connect('scores.db')
    
    # ✅ 获取所有图片及其当前评分次数
    image_status = conn.execute('''
        SELECT 
            i.image_path, 
            i.target_scores, 
            COALESCE(COUNT(s.id), 0) as current_scores,
            i.prompt_zh,
            i.prompt_en,
            m.name as model_name
        FROM image_stats i
        JOIN models m ON i.model_id = m.id
        LEFT JOIN scores s ON i.image_path = s.image_path
        GROUP BY i.image_path
        ORDER BY current_scores ASC, i.id
    ''').fetchall()
    
    # 筛选出还没达到目标次数的图片
    pending_images = []
    for row in image_status:
        image_path, target, current, prompt_zh, prompt_en, model_name = row
        if current < target:
            pending_images.append({
                'image_path': image_path,
                'prompt_zh': prompt_zh,
                'prompt_en': prompt_en,
                'model_name': model_name,
                'current_scores': current,
                'needed': target - current  # 还需要几次
            })
    
    # 如果没有待评图片，返回完成信息
    if not pending_images:
        conn.close()
        return jsonify({
            'error': 'completed',
            'message': '所有图片已完成评分目标！感谢参与'
        }), 400
    
    # 检查该用户是否已有未完成的 session
    existing = conn.execute('''
        SELECT session_id, submitted FROM sessions 
        WHERE username = ? AND submitted = 0
    ''', (username,)).fetchone()
    
    if existing:
        conn.close()
        return jsonify({
            'session_id': existing[0],
            'resumed': True,
            'message': '找到未完成的评分，继续使用'
        })
    
    # 创建新 session - 只分配未完成的图片
    # 可选：限制每次分配数量
    MAX_IMAGES_PER_USER = 20
    if len(pending_images) > MAX_IMAGES_PER_USER:
        import random
        assigned_images = random.sample([img['image_path'] for img in pending_images], MAX_IMAGES_PER_USER)
    else:
        assigned_images = [img['image_path'] for img in pending_images]
    
    session_id = str(uuid.uuid4())
    
    conn.execute('''
        INSERT INTO sessions (session_id, username, assigned_images, submitted)
        VALUES (?, ?, ?, 0)
    ''', (session_id, username, json.dumps(assigned_images)))
    conn.commit()
    conn.close()
    
    return jsonify({
        'session_id': session_id,
        'resumed': False,
        'total_images': len(assigned_images),
        'pending_images': len(pending_images),
        'message': f'还有 {len(pending_images)} 张图片需要评分，本次分配 {len(assigned_images)} 张'
    })


@app.route('/api/session/<session_id>/status', methods=['GET'])
def get_session_status(session_id):
    """获取 session 状态：所有图片的保存/提交情况"""
    conn = sqlite3.connect('scores.db')
    
    # 获取 session 信息
    session = conn.execute('''
        SELECT username, assigned_images, submitted, submitted_at
        FROM sessions WHERE session_id = ?
    ''', (session_id,)).fetchone()
    
    if not session:
        conn.close()
        return jsonify({'error': '会话不存在'}), 404
    
    assigned_images = json.loads(session[1])
    submitted = session[2] == 1
    
    # 获取已保存的草稿
    drafts = {}
    cursor = conn.execute('''
        SELECT image_path, quality, realism, consistency 
        FROM drafts WHERE session_id = ?
    ''', (session_id,))
    for row in cursor:
        drafts[row[0]] = {
            'quality': row[1],
            'realism': row[2],
            'consistency': row[3]
        }
    
    conn.close()
    
    # 构建每张图片的状态
    images_status = []
    for idx, img_path in enumerate(assigned_images):
        # 获取图片的提示词和模型信息
        conn2 = sqlite3.connect('scores.db')
        img_info = conn2.execute('''
            SELECT prompt_zh, prompt_en, m.name as model_name
            FROM image_stats i
            JOIN models m ON i.model_id = m.id
            WHERE i.image_path = ?
        ''', (img_path,)).fetchone()
        conn2.close()
        
        is_saved = img_path in drafts
        
        images_status.append({
            'index': idx + 1,
            'image_path': img_path,
            'prompt_zh': img_info[0] if img_info else '',
            'prompt_en': img_info[1] if img_info else '',
            'model_name': img_info[2] if img_info else '',
            'is_saved': is_saved,
            'saved_rating': drafts.get(img_path)
        })
    
    return jsonify({
        'session_id': session_id,
        'username': session[0],
        'submitted': submitted,
        'submitted_at': session[3],
        'total_images': len(assigned_images),
        'saved_count': len(drafts),
        'images': images_status
    })


@app.route('/api/session/<session_id>/save', methods=['POST'])
def save_draft(session_id):
    """保存单张图片的评分（草稿）"""
    data = request.json
    image_path = data.get('image_path')
    quality = data.get('quality')
    realism = data.get('realism')
    consistency = data.get('consistency')
    
    # 验证参数
    if not image_path:
        return jsonify({'error': '缺少 image_path'}), 400
    
    for name, val in [('quality', quality), ('realism', realism), ('consistency', consistency)]:
        if val is None or not (0 <= val <= 10):
            return jsonify({'error': f'{name} 必须是0-10之间的数字'}), 400
    
    conn = sqlite3.connect('scores.db')
    
    # 检查 session 是否已提交
    session = conn.execute('SELECT submitted FROM sessions WHERE session_id = ?', (session_id,)).fetchone()
    if not session:
        conn.close()
        return jsonify({'error': '会话不存在'}), 404
    
    if session[0] == 1:
        conn.close()
        return jsonify({'error': '会话已提交，无法再保存'}), 409
    
    # 保存或更新草稿
    conn.execute('''
        INSERT INTO drafts (session_id, image_path, quality, realism, consistency, updated_at)
        VALUES (?, ?, ?, ?, ?, CURRENT_TIMESTAMP)
        ON CONFLICT(session_id, image_path) DO UPDATE SET
            quality = excluded.quality,
            realism = excluded.realism,
            consistency = excluded.consistency,
            updated_at = CURRENT_TIMESTAMP
    ''', (session_id, image_path, quality, realism, consistency))
    
    conn.commit()
    conn.close()
    
    return jsonify({'success': True, 'message': '已保存'})


@app.route('/api/session/<session_id>/submit', methods=['POST'])
def submit_session(session_id):
    """最终提交所有评分"""
    conn = sqlite3.connect('scores.db')
    
    # 获取 session 信息
    session = conn.execute('''
        SELECT username, assigned_images, submitted FROM sessions WHERE session_id = ?
    ''', (session_id,)).fetchone()
    
    if not session:
        conn.close()
        return jsonify({'error': '会话不存在'}), 404
    
    if session[2] == 1:
        conn.close()
        return jsonify({'error': '已经提交过了'}), 409
    
    assigned_images = json.loads(session[1])
    username = session[0]
    
    # 获取所有已保存的草稿
    drafts = conn.execute('''
        SELECT image_path, quality, realism, consistency 
        FROM drafts WHERE session_id = ?
    ''', (session_id,)).fetchall()
    
    saved_paths = {row[0] for row in drafts}
    
    # 检查是否所有图片都已保存
    missing = [img for img in assigned_images if img not in saved_paths]
    
    if missing:
        conn.close()
        return jsonify({
            'error': 'incomplete',
            'message': f'还有 {len(missing)} 张图片未保存',
            'missing_count': len(missing),
            'total': len(assigned_images),
            'saved': len(saved_paths)
        }), 400
    
    # 将所有草稿写入正式评分表
    now = datetime.now().isoformat()
    for row in drafts:
        image_path, quality, realism, consistency = row
        
        # 检查是否已经有该用户的评分（防止重复）
        existing = conn.execute('''
            SELECT id FROM scores WHERE username = ? AND image_path = ?
        ''', (username, image_path)).fetchone()
        
        if not existing:
            conn.execute('''
                INSERT INTO scores (username, image_path, quality, realism, consistency, created_at)
                VALUES (?, ?, ?, ?, ?, ?)
            ''', (username, image_path, quality, realism, consistency, now))
            
            # 更新图片统计
            conn.execute('''
                UPDATE image_stats 
                SET total_scores = total_scores + 1,
                    is_complete = CASE WHEN total_scores + 1 >= target_scores THEN 1 ELSE 0 END
                WHERE image_path = ?
            ''', (image_path,))
    
    # 标记 session 已提交
    conn.execute('''
        UPDATE sessions SET submitted = 1, submitted_at = ? WHERE session_id = ?
    ''', (now, session_id))
    
    conn.commit()
    conn.close()
    
    return jsonify({
        'success': True,
        'message': f'成功提交 {len(drafts)} 条评分',
        'submitted_count': len(drafts)
    })


# ========== 原有的 API（修改/保留） ==========

@app.route('/api/progress', methods=['GET'])
def get_progress():
    conn = sqlite3.connect('scores.db')
    
    stats = conn.execute('''
        SELECT 
            COUNT(*) as total_images,
            SUM(CASE WHEN is_complete = 1 THEN 1 ELSE 0 END) as completed_images,
            SUM(total_scores) as total_scores
        FROM image_stats
    ''').fetchone()
    
    cursor = conn.execute('SELECT target_scores FROM image_stats')
    total_needed = sum([row[0] for row in cursor.fetchall()])
    conn.close()
    
    return jsonify({
        'total_images': stats[0] or 0,
        'completed_images': stats[1] or 0,
        'total_scores': stats[2] or 0,
        'total_scores_needed': total_needed,
        'target_per_image': TARGET_SCORES_PER_IMAGE,
        'progress_percent': round((stats[1] or 0) / (stats[0] or 1) * 100, 1)
    })


@app.route('/api/model-stats', methods=['GET'])
def get_model_stats():
    conn = sqlite3.connect('scores.db')
    
    models = conn.execute('SELECT id, name FROM models').fetchall()
    
    result = []
    for model_id, model_name in models:
        images = conn.execute('SELECT image_path FROM image_stats WHERE model_id = ?', (model_id,)).fetchall()
        image_paths = [img[0] for img in images]
        
        if not image_paths:
            result.append({
                'model_name': model_name,
                'total_votes': 0,
                'avg_quality': 0,
                'avg_realism': 0,
                'avg_consistency': 0,
                'total_images': len(images)
            })
            continue
        
        placeholders = ','.join(['?'] * len(image_paths))
        
        scores = conn.execute(f'''
            SELECT AVG(quality), AVG(realism), AVG(consistency), COUNT(*)
            FROM scores WHERE image_path IN ({placeholders})
        ''', image_paths).fetchone()
        
        result.append({
            'model_name': model_name,
            'total_votes': scores[3] or 0,
            'avg_quality': round(scores[0] or 0, 2),
            'avg_realism': round(scores[1] or 0, 2),
            'avg_consistency': round(scores[2] or 0, 2),
            'total_images': len(images)
        })
    
    conn.close()
    result.sort(key=lambda x: x['avg_quality'], reverse=True)
    
    return jsonify(result)



@app.route('/api/export', methods=['GET'])
def export_to_excel():
    conn = sqlite3.connect('scores.db')
    
    # 获取所有图片
    images = conn.execute('''
        SELECT i.image_path, i.target_scores, i.prompt_zh, i.prompt_en, m.name as model_name
        FROM image_stats i
        JOIN models m ON i.model_id = m.id
        ORDER BY m.name, i.id
    ''').fetchall()
    
    # 获取所有评分（包含用户名）
    scores = conn.execute('''
        SELECT s.image_path, s.username, s.quality, s.realism, s.consistency, s.created_at
        FROM scores s
        ORDER BY s.image_path, s.created_at
    ''').fetchall()
    
    conn.close()
    
    wb = openpyxl.Workbook()
    
    # Sheet1: 每张图的详细评分（显示每个评分的用户名）
    ws1 = wb.active
    ws1.title = "每张图详细评分"
    
    # 收集每张图的所有评分
    image_scores = {}
    for img_path, target, prompt_zh, prompt_en, model_name in images:
        image_scores[img_path] = {
            'model_name': model_name,
            'target': target,
            'prompt_zh': prompt_zh,
            'prompt_en': prompt_en,
            'scores': []  # 每个元素是 (username, quality, realism, consistency, created_at)
        }
    
    for img_path, username, quality, realism, consistency, created_at in scores:
        if img_path in image_scores:
            image_scores[img_path]['scores'].append((username, quality, realism, consistency, created_at))
    
    # 找出最多的评分数量
    max_scores = max([len(info['scores']) for info in image_scores.values()]) if image_scores else 0
    
    # 构建表头
    headers = ['序号', '模型名称', '图片路径', '中文提示词', '英文提示词', '目标次数', '实际次数']
    
    # 为每个评分添加 4 列：用户名、质量、真实感、图文一致性
    for i in range(1, max_scores + 1):
        headers.append(f'评分{i}_用户名')
        headers.append(f'评分{i}_质量')
        headers.append(f'评分{i}_真实感')
        headers.append(f'评分{i}_图文一致性')
    
    # 加上平均分列
    headers.extend(['平均质量', '平均真实感', '平均图文一致性'])
    
    # 设置表头
    for col, h in enumerate(headers, 1):
        cell = ws1.cell(row=1, column=col, value=h)
        cell.font = Font(bold=True)
    
    # 填充数据
    row_idx = 2
    for seq, (img_path, info) in enumerate(image_scores.items(), 1):
        scores_list = info['scores']
        
        ws1.cell(row=row_idx, column=1, value=seq)
        ws1.cell(row=row_idx, column=2, value=info['model_name'])
        ws1.cell(row=row_idx, column=3, value=img_path)
        ws1.cell(row=row_idx, column=4, value=info['prompt_zh'])
        ws1.cell(row=row_idx, column=5, value=info['prompt_en'])
        ws1.cell(row=row_idx, column=6, value=info['target'])
        ws1.cell(row=row_idx, column=7, value=len(scores_list))
        
        # 写入每个评分的用户名和分数
        col_offset = 8
        for username, quality, realism, consistency, created_at in scores_list:
            ws1.cell(row=row_idx, column=col_offset, value=username)
            ws1.cell(row=row_idx, column=col_offset + 1, value=quality)
            ws1.cell(row=row_idx, column=col_offset + 2, value=realism)
            ws1.cell(row=row_idx, column=col_offset + 3, value=consistency)
            col_offset += 4
        
        # 计算平均分
        if scores_list:
            avg_quality = sum(s[1] for s in scores_list) / len(scores_list)
            avg_realism = sum(s[2] for s in scores_list) / len(scores_list)
            avg_consistency = sum(s[3] for s in scores_list) / len(scores_list)
        else:
            avg_quality = avg_realism = avg_consistency = 0
        
        ws1.cell(row=row_idx, column=col_offset, value=round(avg_quality, 2))
        ws1.cell(row=row_idx, column=col_offset + 1, value=round(avg_realism, 2))
        ws1.cell(row=row_idx, column=col_offset + 2, value=round(avg_consistency, 2))
        
        row_idx += 1
    
    # Sheet2: 模型汇总
    ws2 = wb.create_sheet("模型汇总")
    stats = get_model_stats().json
    
    headers2 = ['模型名称', '总评分次数', '平均质量', '平均真实感', '平均图文一致性', '总图片数']
    for col, h in enumerate(headers2, 1):
        cell = ws2.cell(row=1, column=col, value=h)
        cell.font = Font(bold=True)
    
    for idx, s in enumerate(stats, 2):
        ws2.cell(row=idx, column=1, value=s['model_name'])
        ws2.cell(row=idx, column=2, value=s['total_votes'])
        ws2.cell(row=idx, column=3, value=s['avg_quality'])
        ws2.cell(row=idx, column=4, value=s['avg_realism'])
        ws2.cell(row=idx, column=5, value=s['avg_consistency'])
        ws2.cell(row=idx, column=6, value=s['total_images'])
    
    # Sheet3: 原始评分记录
    ws3 = wb.create_sheet("原始评分记录")
    conn2 = sqlite3.connect('scores.db')
    raw_scores = conn2.execute('''
        SELECT s.username, m.name, s.image_path, s.quality, s.realism, s.consistency, s.created_at
        FROM scores s
        JOIN image_stats i ON s.image_path = i.image_path
        JOIN models m ON i.model_id = m.id
        ORDER BY s.image_path, s.created_at
    ''').fetchall()
    conn2.close()
    
    headers3 = ['用户名', '模型名称', '图片路径', '质量', '真实感', '图文一致性', '评分时间']
    for col, h in enumerate(headers3, 1):
        cell = ws3.cell(row=1, column=col, value=h)
        cell.font = Font(bold=True)
    
    for idx, row in enumerate(raw_scores, 2):
        ws3.cell(row=idx, column=1, value=row[0])
        ws3.cell(row=idx, column=2, value=row[1])
        ws3.cell(row=idx, column=3, value=row[2])
        ws3.cell(row=idx, column=4, value=row[3])
        ws3.cell(row=idx, column=5, value=row[4])
        ws3.cell(row=idx, column=6, value=row[5])
        ws3.cell(row=idx, column=7, value=row[6])
    
    ws3.column_dimensions['C'].width = 50
    
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    
    return send_file(
        output,
        as_attachment=True,
        download_name=f'图片评分明细_3dim_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx',
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )



@app.route('/api/recent-scores', methods=['GET'])
def get_recent_scores():
    """获取最近50条评分记录（用于管理后台）"""
    conn = sqlite3.connect('scores.db')
    
    scores = conn.execute('''
        SELECT s.username, s.image_path, s.quality, s.realism, s.consistency, s.created_at
        FROM scores s
        ORDER BY s.created_at DESC
        LIMIT 50
    ''').fetchall()
    
    conn.close()
    
    return jsonify([{
        'username': row[0],
        'image_path': row[1],
        'quality': row[2],
        'realism': row[3],
        'consistency': row[4],
        'created_at': row[5]
    } for row in scores])

@app.route('/api/sessions', methods=['GET'])
def get_sessions():
    """获取所有会话列表（用于管理后台）"""
    conn = sqlite3.connect('scores.db')
    
    # 获取所有 session
    sessions = conn.execute('''
        SELECT session_id, username, assigned_images, submitted, created_at, submitted_at
        FROM sessions
        ORDER BY created_at DESC
    ''').fetchall()
    
    result = []
    total_drafts = 0
    
    for session in sessions:
        session_id, username, assigned_images_json, submitted, created_at, submitted_at = session
        assigned_images = json.loads(assigned_images_json)
        
        # 获取该 session 的草稿数量
        drafts_count = conn.execute('''
            SELECT COUNT(*) FROM drafts WHERE session_id = ?
        ''', (session_id,)).fetchone()[0]
        
        total_drafts += drafts_count
        
        result.append({
            'session_id': session_id,
            'username': username,
            'total_images': len(assigned_images),
            'saved_count': drafts_count,
            'submitted': bool(submitted),
            'created_at': created_at,
            'submitted_at': submitted_at
        })
    
    # 统计汇总
    total_sessions = len(result)
    submitted_count = sum(1 for s in result if s['submitted'])
    in_progress_count = total_sessions - submitted_count
    
    conn.close()
    
    return jsonify({
        'sessions': result,
        'total_sessions': total_sessions,
        'submitted_count': submitted_count,
        'in_progress_count': in_progress_count,
        'total_drafts': total_drafts
    })

@app.route('/api/image-progress', methods=['GET'])
def get_image_progress():
    conn = sqlite3.connect('scores.db')
    
    progress = conn.execute('''
        SELECT 
            m.name as model_name,
            i.image_path,
            i.total_scores,
            i.target_scores,
            i.is_complete,
            i.prompt_zh,
            i.prompt_en
        FROM image_stats i
        JOIN models m ON i.model_id = m.id
        ORDER BY m.name, i.total_scores ASC
    ''').fetchall()
    
    conn.close()
    
    return jsonify([{
        'model_name': row[0],
        'image_path': row[1],
        'current': row[2],
        'target': row[3],
        'is_complete': bool(row[4]),
        'prompt_zh': row[5],
        'prompt_en': row[6]
    } for row in progress])


# ========== 前端页面 ==========
@app.route('/')
def index():
    return render_template('index.html')

@app.route('/admin')
def admin():
    return render_template('admin.html')


# ========== 启动 ==========
if __name__ == '__main__':
    init_db()
    success = init_image_stats()
    
    if not success:
        print("\n" + "="*50)
        print("⚠️ 没有找到图片！")
        print("请创建文件夹: static/images/")
        print("="*50)
    else:
        print("\n" + "="*50)
        print("✅ 系统启动成功！")
        print("访问地址: http://localhost:3000")
        print("管理后台: http://localhost:3000/admin")
        print("="*50)
    
    app.run(debug=False, host='0.0.0.0', port=3000)