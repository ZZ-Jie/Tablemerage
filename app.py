import io
import json
import logging
import os
import re
import signal
import sys
import threading
import time
from typing import Any, Dict, List, Optional, Tuple
import uuid
import webbrowser

from flask import (
    Flask,
    flash,
    jsonify,
    redirect,
    render_template,
    request,
    send_file,
    session,
    url_for,
)
import pandas as pd
from werkzeug.utils import secure_filename

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler('tablemerge.log', encoding='utf-8'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)

shutdown_event = threading.Event()
last_heartbeat = time.time()
HEARTBEAT_TIMEOUT = 30

SESSION_LOCK_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), '.session_lock')

def get_counter_file():
    return os.path.join(app.config['UPLOAD_FOLDER'], '.upload_counter')

def reset_upload_counter():
    """重置上传计数器"""
    try:
        os.remove(get_counter_file())
    except FileNotFoundError:
        pass

def get_next_upload_order():
    while True:
        try:
            fd = os.open(SESSION_LOCK_FILE, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
            os.close(fd)
            break
        except FileExistsError:
            time.sleep(0.01)
    
    try:
        counter_file = get_counter_file()
        if os.path.exists(counter_file):
            with open(counter_file, 'r') as f:
                counter = int(f.read().strip())
        else:
            counter = 0
        
        counter += 1
        
        with open(counter_file, 'w') as f:
            f.write(str(counter))
        
        return counter
    finally:
        try:
            os.remove(SESSION_LOCK_FILE)
        except FileNotFoundError:
            pass

def get_resource_path(relative_path: str) -> str:
    """获取资源文件路径，支持打包后运行"""
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base_path, relative_path)

app = Flask(__name__, template_folder=get_resource_path('templates'))
app.config['SECRET_KEY'] = 'table_merger_secret_key_2024'
app.config['UPLOAD_FOLDER'] = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'uploads')
app.config['MAX_CONTENT_LENGTH'] = 100 * 1024 * 1024
app.config['PRIVACY_MODE'] = False

try:
    if not os.path.exists(app.config['UPLOAD_FOLDER']):
        os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
        logger.info(f"Created upload folder: {app.config['UPLOAD_FOLDER']}")
except Exception as e:
    logger.error(f"Failed to create upload folder {app.config['UPLOAD_FOLDER']}: {e}")
    app.config['UPLOAD_FOLDER'] = os.path.join(os.path.expanduser('~'), 'tablemerge_uploads')
    try:
        os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
        logger.info(f"Fallback to user home upload folder: {app.config['UPLOAD_FOLDER']}")
    except Exception as fallback_e:
        logger.error(f"Failed to create fallback upload folder: {fallback_e}")

def cleanup_expired_files(max_age_minutes: int = 2) -> None:
    """惰性清理：删除超过指定时间的临时文件"""
    upload_folder = app.config['UPLOAD_FOLDER']
    if not os.path.exists(upload_folder):
        return

    now = time.time()
    max_age_seconds = max_age_minutes * 60
    start_time = time.time()
    max_cleanup_time = 1.0

    try:
        files = os.listdir(upload_folder)
        for filename in files:
            if time.time() - start_time > max_cleanup_time:
                logger.info(f"Cleanup timed out after {max_cleanup_time}s")
                break

            file_path = os.path.join(upload_folder, filename)
            if os.path.isfile(file_path):
                try:
                    file_age = now - os.path.getmtime(file_path)
                    if file_age > max_age_seconds:
                        os.remove(file_path)
                        logger.debug(f"Removed expired file {filename} (age: {file_age/60:.1f} min)")
                except PermissionError:
                    logger.warning(f"Permission denied when removing {filename}")
                except FileNotFoundError:
                    pass
                except Exception as e:
                    logger.error(f"Error removing {filename}: {e}")
    except Exception as e:
        logger.error(f"Cleanup failed to list directory: {e}")

def allowed_file(filename: Optional[str]) -> bool:
    """检查文件名是否为允许的格式"""
    if not filename or '.' not in filename:
        return False
    ext = filename.rsplit('.', 1)[-1].lower()
    return ext in ['csv', 'xlsx', 'xls']

def validate_file_upload(file) -> Tuple[bool, str]:
    """验证上传文件的安全性和大小"""
    if not file or not file.filename:
        return False, '请选择文件'

    if not allowed_file(file.filename):
        return False, '不支持的文件格式，仅支持CSV、XLSX、XLS格式'

    if file.content_length is not None and file.content_length > app.config['MAX_CONTENT_LENGTH']:
        max_size_mb = app.config['MAX_CONTENT_LENGTH'] // (1024 * 1024)
        return False, f'文件大小超过限制，最大支持{max_size_mb}MB'

    original_filename = secure_filename(file.filename)
    if len(original_filename) > 255:
        return False, '文件名过长'

    if '/' in original_filename or '\\' in original_filename:
        return False, '文件名包含非法字符'

    return True, 'OK'

def load_dataframe(file_path: str) -> pd.DataFrame:
    """从文件路径加载DataFrame，自动检测编码"""
    if file_path.lower().endswith('.csv'):
        try:
            df = pd.read_csv(file_path, encoding='utf-8', low_memory=False)
        except UnicodeDecodeError:
            df = pd.read_csv(file_path, encoding='gbk', low_memory=False)
    else:
        try:
            df = pd.read_excel(file_path, engine='openpyxl')
        except Exception as e:
            if 'zip' in str(e).lower() or 'file' in str(e).lower():
                raise ValueError(f'文件格式无效或已损坏，请确保是有效的Excel文件(.xlsx/.xls)，原始错误: {str(e)}')
            raise
    return df

def format_unify_columns(df: pd.DataFrame, format_rules: List[Dict[str, Any]]) -> pd.DataFrame:
    """根据格式规则统一字段格式"""
    df_copy = df.copy()

    for rule in format_rules:
        column_name = rule.get('column')
        rule_type = rule.get('type')

        if column_name not in df_copy.columns:
            continue

        if rule_type == 'date':
            date_format = rule.get('date_format', '%Y-%m-%d %H:%M:%S')
            try:
                datetime_series = pd.to_datetime(df_copy[column_name], errors='coerce')
                mask = datetime_series.notna()
                df_copy.loc[mask, column_name] = datetime_series[mask].dt.strftime(date_format)
            except Exception as e:
                print(f"Date format error for {column_name}: {e}")

        elif rule_type == 'decimal':
            precision = int(rule.get('precision', 2))
            try:
                numeric_series = pd.to_numeric(df_copy[column_name], errors='coerce')
                mask = numeric_series.notna()
                df_copy.loc[mask, column_name] = numeric_series[mask].round(precision)
            except Exception as e:
                print(f"Decimal format error for {column_name}: {e}")

        elif rule_type == 'trim':
            try:
                str_series = df_copy[column_name].astype(str)
                df_copy[column_name] = str_series.str.strip()
            except Exception as e:
                print(f"Trim error for {column_name}: {e}")

    return df_copy

def merge_multiple_files(
    files_data: Dict[str, Dict[str, str]],
    join_columns: Dict[str, str],
    join_type: str = 'inner',
    format_rules: Optional[List[Dict[str, Any]]] = None
) -> Tuple[pd.DataFrame, Dict[str, List[str]]]:
    """合并多个文件"""
    if format_rules is None:
        format_rules = []

    file_list = sorted(files_data.items(), key=lambda x: x[0])

    if len(file_list) < 2:
        raise ValueError('需要至少2个文件才能合并')

    merged_df = None
    all_columns = {}

    for i, (file_id, file_info) in enumerate(file_list):
        df = load_dataframe(file_info['path'])
        all_columns[file_id] = df.columns.tolist()

        current_join_col = join_columns.get(file_id)

        if i == 0:
            merged_df = df.copy()
            if not current_join_col:
                raise ValueError(f'请为第一个文件{file_id}指定连接列')
            continue

        prev_file_id = file_list[i-1][0]
        left_on = join_columns.get(prev_file_id)
        right_on = current_join_col

        if not left_on:
            raise ValueError(f'请为文件{prev_file_id}指定连接列')
        if not right_on:
            raise ValueError(f'请为文件{file_id}指定连接列')

        if left_on not in merged_df.columns:
            raise ValueError(f'文件{prev_file_id}的连接列"{left_on}"不存在')
        if right_on not in df.columns:
            raise ValueError(f'文件{file_id}的连接列"{right_on}"不存在')

        df_copy = df.copy()

        merged_df = pd.merge(merged_df, df_copy, left_on=left_on, right_on=right_on,
                            how=join_type, suffixes=('', '_dup'))

        if right_on + '_dup' in merged_df.columns:
            merged_df = merged_df.drop(right_on + '_dup', axis=1)

    if format_rules:
        merged_df = format_unify_columns(merged_df, format_rules)

    return merged_df, all_columns

def concatenate_files(
    files_data: Dict[str, Dict[str, str]],
    sort_column: Optional[str] = None,
    sort_order: str = 'asc',
    is_time_column: bool = False,
    format_rules: Optional[List[Dict[str, Any]]] = None
) -> Tuple[pd.DataFrame, Dict[str, List[str]]]:
    """纵向拼接多个表格"""
    if format_rules is None:
        format_rules = []

    file_list = sorted(files_data.items(), key=lambda x: x[0])

    if len(file_list) < 2:
        raise ValueError('需要至少2个文件才能拼接')

    all_columns = {}
    dataframes = []

    for file_id, file_info in file_list:
        df = load_dataframe(file_info['path'])
        all_columns[file_id] = df.columns.tolist()

        if sort_column and sort_column not in df.columns:
            raise ValueError(f'文件{file_id}的表格中找不到排序列"{sort_column}"')

        if sort_column and is_time_column:
            try:
                df[sort_column] = pd.to_datetime(df[sort_column], errors='coerce')
            except Exception as e:
                raise ValueError(f'文件{file_id}的时间列转换失败: {str(e)}')

        dataframes.append(df)

    combined_df = pd.concat(dataframes, ignore_index=True)

    if sort_column:
        try:
            combined_df = combined_df.sort_values(by=sort_column, ascending=(sort_order == 'asc'))
        except Exception as e:
            raise ValueError(f'排序失败: {str(e)}')

        if is_time_column and sort_column in combined_df.columns:
            combined_df[sort_column] = combined_df[sort_column].dt.strftime('%Y-%m-%d %H:%M:%S')

    if format_rules:
        combined_df = format_unify_columns(combined_df, format_rules)

    return combined_df, all_columns

@app.before_request
def before_request():
    """请求前处理"""
    pass

@app.route('/')
def index():
    session.clear()
    return render_template('index.html')

@app.route('/clear_session', methods=['POST'])
def clear_session():
    upload_folder = app.config.get('UPLOAD_FOLDER')
    if upload_folder and os.path.exists(upload_folder):
        try:
            files = os.listdir(upload_folder)
            for filename in files:
                file_path = os.path.join(upload_folder, filename)
                if os.path.isfile(file_path):
                    os.remove(file_path)
        except Exception as e:
            logger.warning(f"Failed to cleanup upload folder: {e}")
    
    session.clear()
    session['upload_counter'] = 0
    reset_upload_counter()
    return jsonify({'success': True})

@app.route('/index')
def index_page():
    session.clear()
    return render_template('index.html')

@app.route('/merge', methods=['GET', 'POST'])
def merge():
    if request.method == 'GET':
        session.clear()
        session['upload_counter'] = 0
        session['files'] = {}
        reset_upload_counter()
        return render_template('merge.html')
    if request.method == 'POST':
        action = request.form.get('action', '')

        if action == 'add_file':
            file = request.files.get('file')
            valid, message = validate_file_upload(file)
            if not valid:
                return jsonify({'success': False, 'error': message})

            file_uuid = str(uuid.uuid4())
            file_id = f'file_{file_uuid[:8]}'
            original_filename = secure_filename(file.filename)
            file_ext = original_filename.rsplit('.', 1)[-1].lower()
            stored_filename = f'{file_uuid}.{file_ext}'
            file_path = os.path.join(app.config['UPLOAD_FOLDER'], stored_filename)

            upload_order = get_next_upload_order()

            try:
                file.save(file_path)
                logger.info(f"File saved: {original_filename}, upload_order: {upload_order}")
            except Exception as e:
                return jsonify({'success': False, 'error': f'文件保存失败: {str(e)}'})

            session_id = session.get('session_id', str(uuid.uuid4()))
            session['session_id'] = session_id

            files = session.get('files', {})
            files[file_id] = {
                'filename': original_filename,
                'path': file_path,
                'file_id': file_id,
                'upload_order': upload_order
            }
            session['files'] = files

            try:
                df = load_dataframe(file_path)
                columns = df.columns.tolist()
                row_count = len(df)
                preview = df.head(20).fillna('').to_dict('records')

                logger.info(f"File loaded successfully: {original_filename}, rows: {row_count}, cols: {len(columns)}")

                return jsonify({
                    'success': True,
                    'file_id': file_id,
                    'filename': original_filename,
                    'columns': columns,
                    'row_count': row_count,
                    'preview': preview,
                    'total_files': len(files),
                    'upload_order': upload_order
                })
            except Exception as e:
                logger.error(f"Failed to load file {original_filename}: {str(e)}", exc_info=True)
                if os.path.exists(file_path):
                    os.remove(file_path)
                return jsonify({'success': False, 'error': str(e)})

        elif action == 'remove_file':
            file_id = request.form.get('file_id')
            files = session.get('files', {})
            if file_id in files:
                if 'path' in files[file_id] and os.path.exists(files[file_id]['path']):
                    os.remove(files[file_id]['path'])
                del files[file_id]
                session['files'] = files

                session.pop('merge_config', None)
                session.pop('last_columns', None)
                session.pop('all_columns', None)

                if len(files) == 0:
                    reset_upload_counter()

            return jsonify({'success': True, 'total_files': len(files)})

        elif action == 'merge_preview':
            session_id = session.get('session_id')
            if not session_id:
                return jsonify({'error': 'No session'})

            files = session.get('files', {})
            if len(files) < 2:
                return jsonify({'error': 'Need at least 2 files'})

            merge_mode = request.form.get('merge_mode', 'join')

            if merge_mode == 'concatenate':
                time_column = request.form.get('time_column', '')
                time_order = request.form.get('time_order', 'asc')
                is_time_column = request.form.get('is_time_column', 'false').lower() == 'true'
                
                format_rules_json = request.form.get('format_rules', '[]')
                try:
                    format_rules = json.loads(format_rules_json)
                except:
                    format_rules = []
                
                try:
                    concatenated_df, all_columns = concatenate_files(files, time_column, time_order, is_time_column, format_rules)
                    
                    session['merge_config'] = {
                        'merge_mode': 'concatenate',
                        'sort_column': time_column,
                        'sort_order': time_order,
                        'is_time_column': is_time_column,
                        'format_rules': format_rules
                    }
                    session['last_columns'] = concatenated_df.columns.tolist()
                    session['all_columns'] = all_columns

                    preview = concatenated_df.head(50).fillna('').to_dict('records')
                    
                    all_cols_set = set()
                    for cols in all_columns.values():
                        all_cols_set.update(cols)

                    return jsonify({
                        'success': True,
                        'columns': concatenated_df.columns.tolist(),
                        'row_count': len(concatenated_df),
                        'preview': preview,
                        'all_columns': all_columns,
                        'total_files': len(files),
                        'available_columns': list(all_cols_set)
                    })
                except Exception as e:
                    return jsonify({'error': str(e)})
            else:
                join_columns_json = request.form.get('join_columns', '{}')
                try:
                    join_columns = json.loads(join_columns_json)
                except:
                    return jsonify({'error': 'Invalid join columns'})

                join_type = request.form.get('join_type', 'inner')

                try:
                    merged_df, all_columns = merge_multiple_files(files, join_columns, join_type)

                    session['merge_config'] = {
                        'join_columns': join_columns,
                        'join_type': join_type,
                        'format_rules': []
                    }
                    session['last_columns'] = merged_df.columns.tolist()
                    session['all_columns'] = all_columns

                    preview = merged_df.head(50).fillna('').to_dict('records')

                    return jsonify({
                        'success': True,
                        'columns': merged_df.columns.tolist(),
                        'row_count': len(merged_df),
                        'preview': preview,
                        'all_columns': all_columns,
                        'total_files': len(files)
                    })
                except Exception as e:
                    return jsonify({'error': str(e)})

        elif action == 'export':
            session_id = session.get('session_id')
            if not session_id:
                flash('会话已过期，请重新上传文件', 'danger')
                return redirect('/merge')

            files = session.get('files', {})
            if len(files) < 2:
                flash('需要至少2个文件才能合并', 'danger')
                return redirect('/merge')

            selected_fields_json = request.form.get('selected_fields', '[]')
            try:
                selected_fields = json.loads(selected_fields_json)
            except Exception as e:
                logger.warning(f"Failed to parse selected_fields: {e}")
                selected_fields = []

            format_rules_json = request.form.get('format_rules', '[]')
            try:
                format_rules = json.loads(format_rules_json)
            except Exception as e:
                logger.warning(f"Failed to parse format_rules: {e}")
                format_rules = []

            merge_config = session.get('merge_config', {})
            merge_mode = merge_config.get('merge_mode', 'join')
            output_format = request.form.get('output_format', 'xlsx')
            timestamp = pd.Timestamp.now().strftime('%Y%m%d_%H%M%S')

            try:
                if merge_mode == 'concatenate':
                    sort_column = merge_config.get('sort_column', '')
                    sort_order = merge_config.get('sort_order', 'asc')
                    is_time_column = merge_config.get('is_time_column', False)
                    concatenated_df, _ = concatenate_files(files, sort_column, sort_order, is_time_column, format_rules)
                    
                    if selected_fields and isinstance(selected_fields, list) and len(selected_fields) > 0:
                        available_fields = [f for f in selected_fields if f in concatenated_df.columns]
                        if available_fields:
                            concatenated_df = concatenated_df[available_fields]
                    
                    output_buffer = io.BytesIO()
                    if output_format == 'csv':
                        output_filename = f'concatenated_result_{timestamp}.csv'
                        concatenated_df.to_csv(output_buffer, index=False, encoding='utf-8-sig')
                        mime_type = 'text/csv'
                    else:
                        output_filename = f'concatenated_result_{timestamp}.xlsx'
                        concatenated_df.to_excel(output_buffer, index=False, engine='openpyxl')
                        mime_type = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
                    
                    logger.info(f"Concatenation export completed: {len(concatenated_df)} rows, {len(concatenated_df.columns)} columns, format: {output_format}")
                else:
                    join_columns = merge_config.get('join_columns', {})
                    join_type = merge_config.get('join_type', 'inner')
                    merged_df, _ = merge_multiple_files(files, join_columns, join_type, format_rules)

                    if selected_fields and isinstance(selected_fields, list) and len(selected_fields) > 0:
                        available_fields = [f for f in selected_fields if f in merged_df.columns]
                        if available_fields:
                            merged_df = merged_df[available_fields]

                    output_buffer = io.BytesIO()
                    if output_format == 'csv':
                        output_filename = f'merged_result_{timestamp}.csv'
                        merged_df.to_csv(output_buffer, index=False, encoding='utf-8-sig')
                        mime_type = 'text/csv'
                    else:
                        output_filename = f'merged_result_{timestamp}.xlsx'
                        merged_df.to_excel(output_buffer, index=False, engine='openpyxl')
                        mime_type = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'

                    logger.info(f"Export completed: {len(merged_df)} rows, {len(merged_df.columns)} columns, format: {output_format}")

                output_buffer.seek(0)

                if app.config['PRIVACY_MODE']:
                    for f_data in files.values():
                        if 'path' in f_data and os.path.exists(f_data['path']):
                            os.remove(f_data['path'])

                return send_file(
                    output_buffer,
                    download_name=output_filename,
                    as_attachment=True,
                    mimetype=mime_type
                )
            except Exception as e:
                flash(f'导出失败: {str(e)}', 'danger')

    return render_template('merge.html')

@app.route('/preview_file', methods=['POST'])
def preview_file():
    if 'file' not in request.files:
        return jsonify({'error': 'No file provided'}), 400

    file = request.files['file']
    if file.filename == '':
        return jsonify({'error': 'No file selected'}), 400

    if not file or not allowed_file(file.filename):
        return jsonify({'error': 'Invalid file type'}), 400

    temp_path = None
    try:
        file_uuid = str(uuid.uuid4())
        original_filename = secure_filename(file.filename)
        file_ext = original_filename.rsplit('.', 1)[-1].lower()
        temp_path = os.path.join(app.config['UPLOAD_FOLDER'], f'preview_{file_uuid}.{file_ext}')
        file.save(temp_path)

        df = load_dataframe(temp_path)
        result = {
            'columns': df.columns.tolist(),
            'rows': len(df),
            'preview': df.head(20).fillna('').to_dict('records')
        }
        return jsonify(result)
    except Exception as e:
        return jsonify({'error': str(e)}), 500
    finally:
        if temp_path and os.path.exists(temp_path):
            try:
                os.remove(temp_path)
            except Exception as cleanup_err:
                print(f"Failed to cleanup temp file {temp_path}: {cleanup_err}")

@app.route('/convert', methods=['GET', 'POST'])
def convert():
    if request.method == 'POST':
        file = request.files.get('file')
        output_format = request.form.get('output_format', 'xlsx')

        if file and file.filename and allowed_file(file.filename):
            file_uuid = str(uuid.uuid4())
            original_filename = secure_filename(file.filename)
            file_ext = original_filename.rsplit('.', 1)[-1].lower()
            input_path = os.path.join(app.config['UPLOAD_FOLDER'], f'convert_{file_uuid}.{file_ext}')
            file.save(input_path)

            try:
                df = load_dataframe(input_path)

                output_buffer = io.BytesIO()
                base_name = os.path.splitext(original_filename)[0]
                output_filename = f'{base_name}.{output_format}'

                if output_format == 'xlsx':
                    df.to_excel(output_buffer, index=False, engine='openpyxl')
                    mime_type = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
                else:
                    df.to_csv(output_buffer, index=False, encoding='utf-8-sig')
                    mime_type = 'text/csv'

                output_buffer.seek(0)
                os.remove(input_path)

                return send_file(
                    output_buffer,
                    download_name=output_filename,
                    as_attachment=True,
                    mimetype=mime_type
                )
            except Exception as e:
                flash(f'转换失败: {str(e)}', 'danger')
                if os.path.exists(input_path):
                    os.remove(input_path)

    return render_template('convert.html')

@app.route('/set_privacy_mode', methods=['POST'])
def set_privacy_mode():
    """设置隐私模式状态"""
    data = request.get_json() or {}
    mode = data.get('enabled', False)
    app.config['PRIVACY_MODE'] = bool(mode)
    return jsonify({
        'success': True,
        'privacy_mode': app.config['PRIVACY_MODE']
    })

@app.route('/get_privacy_mode', methods=['GET'])
def get_privacy_mode():
    """获取当前隐私模式状态"""
    return jsonify({
        'privacy_mode': app.config['PRIVACY_MODE']
    })

@app.route('/cleanup_all_files', methods=['POST'])
def cleanup_all_files():
    """清理所有上传文件（隐藏彩蛋功能）"""
    upload_folder = app.config['UPLOAD_FOLDER']
    if not os.path.exists(upload_folder):
        return jsonify({'success': True, 'count': 0, 'privacy_mode': app.config['PRIVACY_MODE']})

    cleaned_count = 0
    try:
        files = os.listdir(upload_folder)
        for filename in files:
            file_path = os.path.join(upload_folder, filename)
            if os.path.isfile(file_path):
                try:
                    os.remove(file_path)
                    cleaned_count += 1
                except:
                    pass
        return jsonify({'success': True, 'count': cleaned_count, 'privacy_mode': app.config['PRIVACY_MODE']})
    except Exception as e:
        return jsonify({'success': False, 'error': str(e), 'privacy_mode': app.config['PRIVACY_MODE']})

@app.route('/heartbeat', methods=['POST'])
def heartbeat():
    """心跳检测：网页每5秒发送一次，30秒无响应则退出"""
    global last_heartbeat
    last_heartbeat = time.time()
    return jsonify({'status': 'ok', 'timestamp': last_heartbeat})

@app.errorhandler(413)
def request_entity_too_large(error):
    logger.warning(f"File too large uploaded: {request.remote_addr}")
    flash('上传文件过大，请选择小于100MB的文件', 'danger')
    return redirect(request.url)

@app.errorhandler(Exception)
def handle_generic_error(error):
    logger.error(f"Unexpected error: {str(error)}", exc_info=True)
    if request.is_json:
        return jsonify({'error': '服务器内部错误，请稍后重试'}), 500
    flash('服务器内部错误，请稍后重试', 'danger')
    return redirect(url_for('index'))

def check_heartbeat_timeout():
    """检查心跳超时，如果30秒内没有收到心跳则退出程序"""
    global last_heartbeat, shutdown_event

    logger.info("Heartbeat monitor started")

    while not shutdown_event.is_set():
        time.sleep(5)

        elapsed = time.time() - last_heartbeat
        if elapsed > HEARTBEAT_TIMEOUT:
            logger.info(f"No heartbeat received for {elapsed:.1f} seconds, initiating shutdown...")
            shutdown_event.set()
            break

def open_browser_after_delay():
    """延迟启动后自动打开浏览器"""
    url = 'http://127.0.0.1:5001'

    for attempt in range(5):
        time.sleep(1)
        try:
            webbrowser.open(url, new=2)
            logger.info(f"Browser opened successfully at {url}")
            break
        except Exception as e:
            logger.warning(f"Failed to open browser (attempt {attempt + 1}): {e}")
            if attempt == 4:
                logger.error("Failed to open browser after 5 attempts")

def signal_handler(signum, frame):
    """优雅处理退出信号"""
    logger.info(f"Received exit signal {signum}, shutting down...")
    shutdown_event.set()

def cleanup_and_exit():
    """清理资源并退出应用程序"""
    logger.info("Cleaning up and exiting...")

    shutdown_event.set()

    upload_folder = app.config.get('UPLOAD_FOLDER')
    if upload_folder and os.path.exists(upload_folder):
        try:
            files = os.listdir(upload_folder)
            for filename in files:
                file_path = os.path.join(upload_folder, filename)
                if os.path.isfile(file_path):
                    try:
                        os.remove(file_path)
                        logger.debug(f"Removed temp file {filename}")
                    except Exception as e:
                        logger.warning(f"Failed to remove {filename}: {e}")
            logger.info(f"Cleaned {len(files)} files from upload folder")
        except Exception as e:
            logger.error(f"Failed to cleanup upload folder: {e}")

    logger.info("Application exited successfully")
    os._exit(0)

def convert_numpy_types(data):
    """递归将 numpy 类型转换为 Python 原生类型"""
    import numpy as np
    
    if isinstance(data, dict):
        return {convert_numpy_types(k): convert_numpy_types(v) for k, v in data.items()}
    elif isinstance(data, list):
        return [convert_numpy_types(item) for item in data]
    elif isinstance(data, np.generic):
        return data.item()
    elif isinstance(data, np.ndarray):
        return data.tolist()
    elif isinstance(data, (int, float, str, bool, type(None))):
        return data
    else:
        return str(data)

def detect_merge_cells(file_path: str, file_ext: str) -> List[Dict[str, Any]]:
    """检测Excel文件中的合并单元格"""
    merge_cells = []
    
    if file_ext not in ['xlsx', 'xls']:
        return merge_cells
    
    try:
        from openpyxl import load_workbook
        
        wb = load_workbook(file_path, read_only=True)
        ws = wb.active
        
        for merged_cell in ws.merged_cells.ranges:
            min_row, max_row = merged_cell.min_row, merged_cell.max_row
            min_col, max_col = merged_cell.min_col, merged_cell.max_col
            
            range_desc = f'行{min_row}-{max_row}, 列{min_col}-{max_col}'
            
            merge_cells.append({
                'row': min_row,
                'col': min_col,
                'range': range_desc,
                'rows_merged': max_row - min_row + 1,
                'cols_merged': max_col - min_col + 1
            })
        
        wb.close()
    except Exception as e:
        logger.warning(f"Failed to detect merged cells: {e}")
    
    return merge_cells

def basic_clean(df: pd.DataFrame, options: Dict[str, Any]) -> Tuple[pd.DataFrame, List[Dict[str, Any]]]:
    """基础数据清洗"""
    df_copy = df.copy()
    cleaning_logs = []
    row_count = len(df_copy)
    
    if options.get('remove_duplicates', False):
        initial_count = len(df_copy)
        df_copy = df_copy.drop_duplicates()
        removed = initial_count - len(df_copy)
        if removed > 0:
            cleaning_logs.append({
                'type': 'duplicate',
                'message': f'去重：移除了 {removed} 行重复数据',
                'rows': []
            })
    
    if options.get('trim_strings', False):
        for col in df_copy.columns:
            if df_copy[col].dtype == object:
                original_values = df_copy[col].astype(str).tolist()
                modified_count = 0
                modified_rows = []
                
                for idx, val in enumerate(original_values):
                    if isinstance(val, str) and (val.startswith(' ') or val.endswith(' ')):
                        modified_count += 1
                        modified_rows.append(idx + 2)
                
                df_copy[col] = df_copy[col].astype(str).str.strip()
                
                if modified_count > 0:
                    rows_info = f"第{', '.join(map(str, modified_rows[:5]))}行"
                    if len(modified_rows) > 5:
                        rows_info += f"等共{modified_count}行"
                    cleaning_logs.append({
                        'type': 'trim',
                        'message': f'去除空格：列 "{col}" 中 {modified_count} 个单元格首尾空格已移除，涉及{rows_info}',
                        'column': col,
                        'count': modified_count
                    })
    
    if options.get('remove_special_chars', False):
        special_chars = r'[\x00-\x1F\x7F\u200B-\u200F\uFEFF]'
        for col in df_copy.columns:
            if df_copy[col].dtype == object:
                modified_count = 0
                modified_rows = []
                original_values = df_copy[col].astype(str).tolist()
                
                for idx, val in enumerate(original_values):
                    if re.search(special_chars, val):
                        modified_count += 1
                        modified_rows.append(idx + 2)
                
                df_copy[col] = df_copy[col].astype(str).replace(special_chars, '', regex=True)
                
                if modified_count > 0:
                    rows_info = f"第{', '.join(map(str, modified_rows[:5]))}行"
                    if len(modified_rows) > 5:
                        rows_info += f"等共{modified_count}行"
                    cleaning_logs.append({
                        'type': 'special_chars',
                        'message': f'特殊字符清理：列 "{col}" 中 {modified_count} 个单元格已清理控制字符，涉及{rows_info}',
                    'column': col
                })
    
    if options.get('standardize_date', False):
        date_format = options.get('date_format', '%Y-%m-%d')
        for col in df_copy.columns:
            if df_copy[col].dtype == object:
                try:
                    original_values = df_copy[col].astype(str).tolist()
                    datetime_series = pd.to_datetime(df_copy[col], errors='coerce')
                    mask = datetime_series.notna()
                    
                    if mask.any():
                        converted_count = mask.sum()
                        converted_rows = []
                        converted_details = []
                        
                        for idx, (orig_val, is_valid) in enumerate(zip(original_values, mask.tolist())):
                            if is_valid:
                                converted_rows.append(idx + 2)
                                converted_dt = datetime_series.iloc[idx]
                                new_val = converted_dt.strftime(date_format)
                                converted_details.append({'row': idx + 2, 'original': orig_val[:20], 'new': new_val})
                        
                        df_copy.loc[mask, col] = datetime_series[mask].dt.strftime(date_format)
                        
                        rows_info = f"第{', '.join(map(str, converted_rows[:5]))}行"
                        if len(converted_rows) > 5:
                            rows_info += f"等共{converted_count}行"
                        
                        details_info = ""
                        if converted_details:
                            sample = converted_details[:3]
                            examples = []
                            for d in sample:
                                examples.append(f"第{d['row']}行 \"{d['original']}\" -> \"{d['new']}\"")
                            details_info = "，示例：" + ", ".join(examples)
                        
                        cleaning_logs.append({
                            'type': 'date_format',
                            'message': f'日期标准化：列 "{col}" 中 {converted_count} 个日期转换为格式 "{date_format}"，涉及{rows_info}{details_info}',
                            'column': col,
                            'count': converted_count
                        })
                except Exception as e:
                    pass
    
    if options.get('handle_missing', False):
        strategy = options.get('missing_strategy', 'fill')
        fill_value = options.get('fill_value', '')
        
        for col in df_copy.columns:
            missing_count = df_copy[col].isna().sum()
            if missing_count > 0:
                missing_rows = df_copy[df_copy[col].isna()].index.tolist()
                rows_info = f"第{', '.join(map(str, [r + 2 for r in missing_rows[:5]]))}行"
                if len(missing_rows) > 5:
                    rows_info += f"等共{missing_count}行"
                
                if strategy == 'fill':
                    df_copy[col] = df_copy[col].fillna(fill_value)
                    cleaning_logs.append({
                        'type': 'missing_fill',
                        'message': f'缺失值填充：列 "{col}" 中 {missing_count} 个缺失值填充为 "{fill_value}"，涉及{rows_info}',
                        'column': col,
                        'count': missing_count
                    })
                elif strategy == 'drop_row':
                    initial_count = len(df_copy)
                    df_copy = df_copy.dropna(subset=[col])
                    removed = initial_count - len(df_copy)
                    cleaning_logs.append({
                        'type': 'missing_drop',
                        'message': f'缺失值处理：移除了列 "{col}" 中 {removed} 行含缺失值的数据，涉及{rows_info}',
                        'column': col,
                        'count': removed
                    })
                elif strategy == 'interpolate':
                    if df_copy[col].dtype in ['int64', 'float64']:
                        df_copy[col] = df_copy[col].interpolate()
                        cleaning_logs.append({
                            'type': 'missing_interpolate',
                            'message': f'缺失值插值：列 "{col}" 中 {missing_count} 个缺失值已插值处理，涉及{rows_info}',
                            'column': col,
                            'count': missing_count
                        })
    
    case_columns = options.get('case_columns', [])
    if not case_columns or case_columns[0] == '':
        case_columns = df_copy.columns.tolist()
    
    if options.get('lowercase', False):
        for col in df_copy.columns:
            if col in case_columns and df_copy[col].dtype == object:
                original_values = df_copy[col].astype(str).tolist()
                modified_count = 0
                modified_rows = []
                
                for idx, val in enumerate(original_values):
                    if isinstance(val, str) and val != val.lower():
                        modified_count += 1
                        modified_rows.append(idx + 2)
                
                df_copy[col] = df_copy[col].astype(str).str.lower()
                
                if modified_count > 0:
                    rows_info = f"第{', '.join(map(str, modified_rows[:5]))}行"
                    if len(modified_rows) > 5:
                        rows_info += f"等共{modified_count}行"
                    cleaning_logs.append({
                        'type': 'lowercase',
                        'message': f'小写转换：列 "{col}" 中 {modified_count} 个单元格已转换为小写，涉及{rows_info}',
                        'column': col,
                        'count': modified_count
                    })
    
    if options.get('uppercase', False):
        for col in df_copy.columns:
            if col in case_columns and df_copy[col].dtype == object:
                original_values = df_copy[col].astype(str).tolist()
                modified_count = 0
                modified_rows = []
                
                for idx, val in enumerate(original_values):
                    if isinstance(val, str) and val != val.upper():
                        modified_count += 1
                        modified_rows.append(idx + 2)
                
                df_copy[col] = df_copy[col].astype(str).str.upper()
                
                if modified_count > 0:
                    rows_info = f"第{', '.join(map(str, modified_rows[:5]))}行"
                    if len(modified_rows) > 5:
                        rows_info += f"等共{modified_count}行"
                    cleaning_logs.append({
                        'type': 'uppercase',
                        'message': f'大写转换：列 "{col}" 中 {modified_count} 个单元格已转换为大写，涉及{rows_info}',
                        'column': col,
                        'count': modified_count
                    })
    
    if options.get('capitalize', False):
        for col in df_copy.columns:
            if col in case_columns and df_copy[col].dtype == object:
                original_values = df_copy[col].astype(str).tolist()
                modified_count = 0
                modified_rows = []
                
                for idx, val in enumerate(original_values):
                    if isinstance(val, str) and val != val.title():
                        modified_count += 1
                        modified_rows.append(idx + 2)
                
                df_copy[col] = df_copy[col].astype(str).str.title()
                
                if modified_count > 0:
                    rows_info = f"第{', '.join(map(str, modified_rows[:5]))}行"
                    if len(modified_rows) > 5:
                        rows_info += f"等共{modified_count}行"
                    cleaning_logs.append({
                        'type': 'capitalize',
                        'message': f'首字母大写：列 "{col}" 中 {modified_count} 个单元格已转换为首字母大写，涉及{rows_info}',
                        'column': col,
                        'count': modified_count
                    })
    
    return df_copy, cleaning_logs

def apply_custom_rules(df: pd.DataFrame, custom_rules: List[Dict[str, Any]]) -> Tuple[pd.DataFrame, List[Dict[str, Any]]]:
    """应用自定义清洗规则"""
    df_copy = df.copy()
    cleaning_logs = []
    
    for rule in custom_rules:
        rule_type = rule.get('type')
        column = rule.get('column')
        
        if not column or column not in df_copy.columns:
            if column:
                cleaning_logs.append({
                    'type': 'warning',
                    'message': f'⚠️ 警告：列 "{column}" 不存在于数据表中，已跳过此规则',
                    'column': column
                })
            continue
        
        try:
            if rule_type == 'regex_replace':
                pattern = rule.get('pattern', '')
                replacement = rule.get('replacement', '')
                if pattern:
                    try:
                        import re
                        re.compile(pattern)
                        original_values = df_copy[column].astype(str).tolist()
                        modified_count = sum(1 for val in original_values if re.search(pattern, str(val)))
                        df_copy[column] = df_copy[column].astype(str).replace(pattern, replacement, regex=True)
                        cleaning_logs.append({
                            'type': 'custom_regex',
                            'message': f'🔍 正则替换：列 "{column}" 应用正则 "{pattern}"，共匹配 {modified_count} 处',
                            'column': column,
                            'count': modified_count
                        })
                    except re.error as e:
                        cleaning_logs.append({
                            'type': 'error',
                            'message': f'❌ 正则表达式无效：{str(e)}',
                            'column': column
                        })
                else:
                    cleaning_logs.append({
                        'type': 'warning',
                        'message': f'⚠️ 警告：正则替换规则中正则表达式为空，已跳过此规则',
                        'column': column
                    })
            
            elif rule_type == 'extract':
                pattern = rule.get('pattern', '')
                if pattern:
                    try:
                        import re
                        re.compile(pattern)
                        df_copy[column] = df_copy[column].astype(str).str.extract(pattern, expand=False)
                        extracted_count = df_copy[column].notna().sum()
                        cleaning_logs.append({
                            'type': 'custom_extract',
                            'message': f'📌 正则提取：列 "{column}" 提取匹配 "{pattern}" 的内容，成功提取 {extracted_count} 项',
                            'column': column,
                            'count': extracted_count
                        })
                    except re.error as e:
                        cleaning_logs.append({
                            'type': 'error',
                            'message': f'❌ 正则表达式无效：{str(e)}',
                            'column': column
                        })
                else:
                    cleaning_logs.append({
                        'type': 'warning',
                        'message': f'⚠️ 警告：正则提取规则中正则表达式为空，已跳过此规则',
                        'column': column
                    })
            
            elif rule_type == 'split':
                delimiter = rule.get('delimiter', ',')
                new_columns = rule.get('new_columns', [])
                if new_columns and len(new_columns) > 0:
                    split_result = df_copy[column].astype(str).str.split(delimiter, expand=True)
                    added_cols = []
                    for i, new_col in enumerate(new_columns):
                        if i < split_result.shape[1]:
                            df_copy[new_col] = split_result[i]
                            added_cols.append(new_col)
                    cleaning_logs.append({
                        'type': 'custom_split',
                        'message': f'✂️ 分割列：列 "{column}" 按 "{delimiter}" 分割，新增列：{added_cols.join(", ")}',
                        'column': column,
                        'new_columns': added_cols
                    })
                else:
                    cleaning_logs.append({
                        'type': 'warning',
                        'message': f'⚠️ 警告：分割列规则中新列名为空，已跳过此规则',
                        'column': column
                    })
            
            elif rule_type == 'trim_length':
                max_length = int(rule.get('max_length', 100))
                original_values = df_copy[column].astype(str).tolist()
                truncated_count = sum(1 for val in original_values if len(str(val)) > max_length)
                df_copy[column] = df_copy[column].astype(str).str.slice(0, max_length)
                cleaning_logs.append({
                    'type': 'custom_trim_length',
                    'message': f'✂️ 长度截断：列 "{column}" 截断至 {max_length} 字符，共截断 {truncated_count} 项',
                    'column': column,
                    'count': truncated_count
                })
            
            elif rule_type == 'strip_accents':
                import unicodedata
                df_copy[column] = df_copy[column].astype(str).apply(
                    lambda x: unicodedata.normalize('NFKD', x).encode('ascii', 'ignore').decode('ascii')
                )
                cleaning_logs.append({
                    'type': 'custom_strip_accents',
                    'message': f'🔤 去除重音：已处理列 "{column}"',
                    'column': column
                })
            else:
                cleaning_logs.append({
                    'type': 'warning',
                    'message': f'⚠️ 未知规则类型：{rule_type}',
                    'column': column
                })
        
        except Exception as e:
            cleaning_logs.append({
                'type': 'error',
                'message': f'规则执行失败：{str(e)}',
                'column': column
            })
    
    return df_copy, cleaning_logs

@app.route('/clean', methods=['GET', 'POST'])
def clean():
    if request.method == 'POST':
        action = request.form.get('action', '')
        
        if action == 'upload':
            file = request.files.get('file')
            valid, message = validate_file_upload(file)
            if not valid:
                return jsonify({'success': False, 'error': message})
            
            session_id = session.get('clean_session_id', str(uuid.uuid4()))
            session['clean_session_id'] = session_id
            
            file_uuid = str(uuid.uuid4())
            original_filename = secure_filename(file.filename)
            file_ext = original_filename.rsplit('.', 1)[-1].lower()
            stored_filename = f'clean_{file_uuid}.{file_ext}'
            file_path = os.path.join(app.config['UPLOAD_FOLDER'], stored_filename)
            
            try:
                file.save(file_path)
                session['clean_file_path'] = file_path
                session['clean_original_filename'] = original_filename
                
                df = load_dataframe(file_path)
                columns = df.columns.tolist()
                row_count = int(len(df))
                preview = convert_numpy_types(df.head(20).fillna('').to_dict('records'))
                
                merge_cells = detect_merge_cells(file_path, file_ext)
                
                return jsonify({
                    'success': True,
                    'filename': original_filename,
                    'columns': columns,
                    'row_count': row_count,
                    'preview': preview,
                    'merge_cells': merge_cells
                })
            except Exception as e:
                if os.path.exists(file_path):
                    os.remove(file_path)
                return jsonify({'success': False, 'error': str(e)})
        
        elif action == 'test_rules':
            try:
                file_path = session.get('clean_file_path')
                if not file_path or not os.path.exists(file_path):
                    return jsonify({'success': False, 'error': '文件不存在，请重新上传'})
                
                rules_json = request.form.get('rules', '[]')
                rules = json.loads(rules_json)
                
                df = load_dataframe(file_path)
                results = []
                
                for rule in rules:
                    rule_type = rule.get('type')
                    column = rule.get('column')
                    
                    if not column or column not in df.columns:
                        results.append({
                            'rule_type': rule_type,
                            'column': column,
                            'match_count': 0,
                            'sample_matches': [],
                            'error': '列不存在'
                        })
                        continue
                    
                    match_count = 0
                    sample_matches = []
                    
                    if rule_type == 'regex_replace':
                        pattern = rule.get('pattern', '')
                        if pattern:
                            try:
                                import re
                                re.compile(pattern)
                                original_values = df[column].astype(str).tolist()
                                match_count = sum(1 for val in original_values if re.search(pattern, str(val)))
                                sample_matches = [val for val in original_values if re.search(pattern, str(val))][:10]
                            except re.error:
                                match_count = 0
                                sample_matches = []
                    
                    elif rule_type == 'extract':
                        pattern = rule.get('pattern', '')
                        if pattern:
                            try:
                                import re
                                re.compile(pattern)
                                original_values = df[column].astype(str).tolist()
                                match_count = sum(1 for val in original_values if re.search(pattern, str(val)))
                                sample_matches = [val for val in original_values if re.search(pattern, str(val))][:10]
                            except re.error:
                                match_count = 0
                                sample_matches = []
                    
                    elif rule_type == 'split':
                        delimiter = rule.get('delimiter', ',')
                        original_values = df[column].astype(str).tolist()
                        match_count = sum(1 for val in original_values if str(val).count(delimiter) > 0)
                        sample_matches = [val for val in original_values if str(val).count(delimiter) > 0][:10]
                    
                    elif rule_type == 'trim_length':
                        max_length = int(rule.get('max_length', 100))
                        original_values = df[column].astype(str).tolist()
                        match_count = sum(1 for val in original_values if len(str(val)) > max_length)
                        sample_matches = [val[:50] + '...' if len(str(val)) > 50 else val for val in original_values if len(str(val)) > max_length][:10]
                    
                    elif rule_type == 'strip_accents':
                        import unicodedata
                        original_values = df[column].astype(str).tolist()
                        match_count = sum(1 for val in original_values if any(c for c in str(val) if unicodedata.combining(c)))
                        sample_matches = [val for val in original_values if any(c for c in str(val) if unicodedata.combining(c))][:10]
                    
                    results.append({
                        'rule_type': rule_type,
                        'column': column,
                        'match_count': match_count,
                        'sample_matches': [str(m) for m in sample_matches]
                    })
                
                return jsonify({'success': True, 'results': results})
            
            except Exception as e:
                return jsonify({'success': False, 'error': str(e)})
        
        elif action == 'basic_clean':
            try:
                file_path = session.get('clean_file_path')
                if not file_path or not os.path.exists(file_path):
                    return jsonify({'error': '文件不存在，请重新上传'})
                
                options_json = request.form.get('options', '{}')
                options = json.loads(options_json)
                
                rules_json = request.form.get('rules', '[]')
                rules = json.loads(rules_json)
                
                df = load_dataframe(file_path)
                cleaned_df = df.copy()
                logs = []
                
                has_basic_options = any([
                    options.get('remove_duplicates', False),
                    options.get('trim_strings', False),
                    options.get('remove_special_chars', False),
                    options.get('standardize_date', False),
                    options.get('handle_missing', False),
                    options.get('lowercase', False),
                    options.get('uppercase', False),
                    options.get('capitalize', False)
                ])
                
                if has_basic_options:
                    cleaned_df, basic_logs = basic_clean(df.copy(), options)
                    logs.extend(basic_logs)
                else:
                    logs.append({
                        'type': 'info',
                        'message': '由于没选择任何清洗选项，已重置为原数据表'
                    })
                
                if rules and len(rules) > 0:
                    try:
                        cleaned_df, custom_logs = apply_custom_rules(cleaned_df, rules)
                        logs.extend(custom_logs)
                    except Exception as rule_error:
                        logs.append({
                            'type': 'error',
                            'message': f'自定义规则执行失败: {str(rule_error)}'
                        })
                
                cleaned_file_uuid = str(uuid.uuid4())
                cleaned_file_path = os.path.join(app.config['UPLOAD_FOLDER'], f'cleaned_{cleaned_file_uuid}.pkl')
                cleaned_df.to_pickle(cleaned_file_path)
                
                session['clean_last_df_path'] = cleaned_file_path
                
                preview = convert_numpy_types(cleaned_df.head(50).fillna('').to_dict('records'))
                logs = convert_numpy_types(logs)
                
                return jsonify({
                    'success': True,
                    'columns': cleaned_df.columns.tolist(),
                    'row_count': int(len(cleaned_df)),
                    'preview': preview,
                    'logs': logs
                })
            except Exception as e:
                return jsonify({'error': str(e)})
        
        elif action == 'custom_clean':
            try:
                file_path = session.get('clean_file_path')
                if not file_path or not os.path.exists(file_path):
                    return jsonify({'error': '文件不存在，请重新上传'})
                
                last_df_path = session.get('clean_last_df_path')
                if last_df_path and os.path.exists(last_df_path):
                    df = pd.read_pickle(last_df_path)
                    os.remove(last_df_path)
                else:
                    df = load_dataframe(file_path)
                
                rules_json = request.form.get('rules', '[]')
                rules = json.loads(rules_json)
                
                cleaned_df, logs = apply_custom_rules(df, rules)
                
                cleaned_file_uuid = str(uuid.uuid4())
                cleaned_file_path = os.path.join(app.config['UPLOAD_FOLDER'], f'cleaned_{cleaned_file_uuid}.pkl')
                cleaned_df.to_pickle(cleaned_file_path)
                
                session['clean_last_df_path'] = cleaned_file_path
                
                preview = convert_numpy_types(cleaned_df.head(50).fillna('').to_dict('records'))
                logs = convert_numpy_types(logs)
                
                return jsonify({
                    'success': True,
                    'columns': cleaned_df.columns.tolist(),
                    'row_count': int(len(cleaned_df)),
                    'preview': preview,
                    'logs': logs
                })
            except Exception as e:
                return jsonify({'error': str(e)})
        
        elif action == 'reset':
            last_df_path = session.pop('clean_last_df_path', None)
            if last_df_path and os.path.exists(last_df_path):
                os.remove(last_df_path)
            return jsonify({'success': True})
        
        elif action == 'export':
            try:
                last_df_path = session.get('clean_last_df_path')
                if not last_df_path or not os.path.exists(last_df_path):
                    return jsonify({'error': '没有清洗数据可导出'})
                
                df = pd.read_pickle(last_df_path)
                output_format = request.form.get('output_format', 'xlsx')
                
                output_buffer = io.BytesIO()
                original_filename = session.get('clean_original_filename', 'cleaned_data')
                base_name = os.path.splitext(original_filename)[0]
                timestamp = pd.Timestamp.now().strftime('%Y%m%d_%H%M%S')
                output_filename = f'{base_name}_cleaned_{timestamp}.{output_format}'
                
                if output_format == 'csv':
                    df.to_csv(output_buffer, index=False, encoding='utf-8-sig')
                    mime_type = 'text/csv'
                else:
                    df.to_excel(output_buffer, index=False, engine='openpyxl')
                    mime_type = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
                
                output_buffer.seek(0)
                
                if app.config['PRIVACY_MODE']:
                    file_path = session.get('clean_file_path')
                    if file_path and os.path.exists(file_path):
                        os.remove(file_path)
                    if last_df_path and os.path.exists(last_df_path):
                        os.remove(last_df_path)
                
                return send_file(
                    output_buffer,
                    download_name=output_filename,
                    as_attachment=True,
                    mimetype=mime_type
                )
            except Exception as e:
                return jsonify({'error': str(e)})
    
    return render_template('clean.html')

def run_flask():
    """启动Flask服务器"""
    try:
        app.run(debug=False, host='0.0.0.0', port=5001, threaded=True, use_reloader=False)
    except Exception as e:
        logger.error(f"Flask server failed to start: {e}")
        shutdown_event.set()

if __name__ == '__main__':
    signal.signal(signal.SIGINT, signal_handler)
    signal.signal(signal.SIGTERM, signal_handler)

    if sys.platform == 'win32':
        try:
            import win32api
            import win32con

            def win32_handler(event):
                if event in (win32con.CTRL_C_EVENT, win32con.CTRL_BREAK_EVENT,
                            win32con.CTRL_CLOSE_EVENT, win32con.CTRL_LOGOFF_EVENT,
                            win32con.CTRL_SHUTDOWN_EVENT):
                    logger.info(f"Received Windows event {event}, shutting down...")
                    shutdown_event.set()
                    return True
                return False

            win32api.SetConsoleCtrlHandler(win32_handler, True)
        except ImportError:
            logger.warning("win32api not available, Windows console handler not registered")

    last_heartbeat = time.time()

    heartbeat_thread = threading.Thread(target=check_heartbeat_timeout)
    heartbeat_thread.daemon = True
    heartbeat_thread.start()

    browser_thread = threading.Thread(target=open_browser_after_delay)
    browser_thread.daemon = True
    browser_thread.start()

    flask_thread = threading.Thread(target=run_flask)
    flask_thread.daemon = True
    flask_thread.start()

    shutdown_event.wait()

    cleanup_and_exit()