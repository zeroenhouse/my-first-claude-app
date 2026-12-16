"""本番起動用（gunicorn wsgi:app）。設定はすべて環境変数で渡す（.env.example を参照）。"""
from anylink.app import create_app

app = create_app()
