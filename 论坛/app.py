import json
import os
from datetime import datetime

from flask import Flask, render_template, request, redirect, url_for, session, flash
from werkzeug.security import generate_password_hash, check_password_hash

app = Flask(__name__)
app.secret_key = os.urandom(24).hex()

DATA_DIR = os.path.join(os.path.dirname(__file__), 'data')
USERS_FILE = os.path.join(DATA_DIR, 'users.json')
POSTS_FILE = os.path.join(DATA_DIR, 'posts.json')
COMMENTS_FILE = os.path.join(DATA_DIR, 'comments.json')

BOARDS = {
    'general': '综合闲聊',
    'tech': '技术交流'
}


def read_json(filepath):
    if not os.path.exists(filepath):
        return []
    with open(filepath, 'r', encoding='utf-8') as f:
        return json.load(f)


def write_json(filepath, data):
    os.makedirs(os.path.dirname(filepath), exist_ok=True)
    with open(filepath, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def get_user(username):
    users = read_json(USERS_FILE)
    for u in users:
        if u['username'] == username:
            return u
    return None


def logged_in():
    return 'username' in session


def get_now():
    return datetime.now().strftime('%Y-%m-%d %H:%M:%S')


@app.context_processor
def inject_globals():
    return {
        'logged_in': logged_in(),
        'current_user': session.get('username', ''),
        'boards': BOARDS
    }


@app.route('/')
def index():
    board = request.args.get('board', 'all')
    posts = read_json(POSTS_FILE)
    posts.sort(key=lambda p: p['id'], reverse=True)
    if board != 'all':
        posts = [p for p in posts if p['board'] == board]
    return render_template('index.html', posts=posts, current_board=board)


@app.route('/register', methods=['GET', 'POST'])
def register():
    if logged_in():
        return redirect(url_for('index'))
    error = ''
    if request.method == 'POST':
        username = request.form.get('username', '').strip()
        password = request.form.get('password', '').strip()
        confirm = request.form.get('confirm', '').strip()
        if not username or not password:
            error = '用户名和密码不能为空'
        elif len(username) < 2 or len(username) > 20:
            error = '用户名长度需在2-20个字符之间'
        elif len(password) < 3:
            error = '密码长度至少3个字符'
        elif password != confirm:
            error = '两次输入的密码不一致'
        elif get_user(username):
            error = '该用户名已被注册'
        else:
            users = read_json(USERS_FILE)
            users.append({
                'username': username,
                'password_hash': generate_password_hash(password),
                'created_at': get_now()
            })
            write_json(USERS_FILE, users)
            session['username'] = username
            flash('注册成功！', 'success')
            return redirect(url_for('index'))
    return render_template('register.html', error=error)


@app.route('/login', methods=['GET', 'POST'])
def login():
    if logged_in():
        return redirect(url_for('index'))
    error = ''
    if request.method == 'POST':
        username = request.form.get('username', '').strip()
        password = request.form.get('password', '').strip()
        if not username or not password:
            error = '用户名和密码不能为空'
        else:
            user = get_user(username)
            if user and check_password_hash(user['password_hash'], password):
                session['username'] = username
                flash('登录成功！', 'success')
                return redirect(url_for('index'))
            else:
                error = '用户名或密码错误'
    return render_template('login.html', error=error)


@app.route('/logout')
def logout():
    session.pop('username', None)
    flash('已退出登录', 'info')
    return redirect(url_for('index'))


@app.route('/create', methods=['GET', 'POST'])
def create_post():
    if not logged_in():
        flash('请先登录后再发帖', 'warning')
        return redirect(url_for('login'))
    error = ''
    if request.method == 'POST':
        board = request.form.get('board', '')
        title = request.form.get('title', '').strip()
        content = request.form.get('content', '').strip()
        if board not in BOARDS:
            error = '请选择有效的板块'
        elif not title:
            error = '标题不能为空'
        elif len(title) > 100:
            error = '标题长度不能超过100个字符'
        elif not content:
            error = '内容不能为空'
        elif len(content) > 10000:
            error = '内容长度不能超过10000个字符'
        else:
            posts = read_json(POSTS_FILE)
            post_id = max([p['id'] for p in posts], default=0) + 1
            posts.append({
                'id': post_id,
                'title': title,
                'content': content,
                'author': session['username'],
                'board': board,
                'created_at': get_now()
            })
            write_json(POSTS_FILE, posts)
            flash('发帖成功！', 'success')
            return redirect(url_for('index'))
    return render_template('create_post.html', error=error)


@app.route('/post/<int:post_id>')
def post_detail(post_id):
    posts = read_json(POSTS_FILE)
    post = None
    for p in posts:
        if p['id'] == post_id:
            post = p
            break
    if not post:
        flash('帖子不存在', 'warning')
        return redirect(url_for('index'))
    comments = read_json(COMMENTS_FILE)
    post_comments = [c for c in comments if c['post_id'] == post_id]
    post_comments.sort(key=lambda c: c['id'])
    return render_template('post_detail.html', post=post, comments=post_comments)


@app.route('/post/<int:post_id>/comment', methods=['POST'])
def add_comment(post_id):
    if not logged_in():
        flash('请先登录后再评论', 'warning')
        return redirect(url_for('login'))
    content = request.form.get('content', '').strip()
    if not content:
        flash('评论内容不能为空', 'warning')
        return redirect(url_for('post_detail', post_id=post_id))
    if len(content) > 1000:
        flash('评论内容不能超过1000个字符', 'warning')
        return redirect(url_for('post_detail', post_id=post_id))
    comments = read_json(COMMENTS_FILE)
    comment_id = max([c['id'] for c in comments], default=0) + 1
    comments.append({
        'id': comment_id,
        'post_id': post_id,
        'author': session['username'],
        'content': content,
        'created_at': get_now()
    })
    write_json(COMMENTS_FILE, comments)
    flash('评论成功！', 'success')
    return redirect(url_for('post_detail', post_id=post_id))


if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5000)