# --- 強制先載入官方 Blueprint 定義（防止覆寫）---
import flask.blueprints

import os
from datetime import date
from decimal import Decimal
from flask import Flask, redirect, request, session, url_for
from sqlalchemy import inspect, text
from werkzeug.middleware.proxy_fix import ProxyFix

from config import Config
from extensions import db, migrate

# AI 菜單採 additive model extension，不改掉既有團膳 model 語意。
import ai_models

# 藍圖
from blueprints.auth import auth_bp
from blueprints.kitchen_access import install_kitchen_access
from blueprints.punch import punch_bp
from blueprints.employees import emp_bp
from blueprints.records import rec_bp
from blueprints.export import exp_bp
from blueprints.import_employees import import_bp
from blueprints.order_tool import order_bp
# AI 菜單路由直接掛在 order_bp 上，必須在 register_blueprint 前載入。
import blueprints.ai_menu  # noqa: F401
import blueprints.ftrace_export  # noqa: F401
from blueprints.recipe_performance import install_recipe_performance_views
from blueprints.school_ingredient_export import school_ingredient_export_bp
from blueprints.nonregistered_menu_format import install_nonregistered_menu_export_format_fix
from blueprints.weekly_procurement import weekly_procurement_bp
from blueprints.practice_admin import practice_admin_bp


def _ensure_kitchen_schema_compatibility(app: Flask):
    """Apply only additive kitchen compatibility fixes when deploys skip Alembic.

    只讀工具可用 KITCHEN_SCHEMA_COMPAT=False 建立 app，避免光是載入程式就改 schema。
    """
    if not app.config.get("KITCHEN_SCHEMA_COMPAT", True):
        return

    with app.app_context():
        from models import KitchenDailyDishNote

        inspector = inspect(db.engine)
        with db.engine.begin() as connection:
            table_name = "kitchen_menu_assignment"
            if inspector.has_table(table_name):
                columns = {column["name"] for column in inspector.get_columns(table_name)}
                if "service_status" not in columns:
                    connection.execute(text(
                        "ALTER TABLE kitchen_menu_assignment "
                        "ADD COLUMN service_status VARCHAR(20) NOT NULL DEFAULT 'serving'"
                    ))
            school_table = "kitchen_school"
            if inspector.has_table(school_table):
                columns = {column["name"] for column in inspector.get_columns(school_table)}
                if "default_vegetarian_headcount" not in columns:
                    connection.execute(text(
                        "ALTER TABLE kitchen_school ADD COLUMN "
                        "default_vegetarian_headcount INTEGER NOT NULL DEFAULT 0"
                    ))
            # Local recipe changes belong to one menu item, not the shared master.
            menu_item_table = "kitchen_menu_plan_item"
            if inspector.has_table(menu_item_table):
                columns = {column["name"] for column in inspector.get_columns(menu_item_table)}
                if "ingredients_override_json" not in columns:
                    connection.execute(text(
                        "ALTER TABLE kitchen_menu_plan_item ADD COLUMN ingredients_override_json TEXT"
                    ))
                if "category_override" not in columns:
                    connection.execute(text(
                        "ALTER TABLE kitchen_menu_plan_item ADD COLUMN category_override VARCHAR(20)"
                    ))
            purchase_item_table = "kitchen_purchase_order_item"
            if inspector.has_table(purchase_item_table):
                columns = {column["name"] for column in inspector.get_columns(purchase_item_table)}
                additions = {
                    "source_type": "VARCHAR(20) NOT NULL DEFAULT 'menu'",
                    "per_person_amount": "NUMERIC(16, 4)",
                    "school_headcounts": "TEXT NOT NULL DEFAULT '{}'",
                    "dish_estimates_json": "TEXT NOT NULL DEFAULT '{}'",
                    "dish_adjustment_qty": "NUMERIC(16, 4)",
                }
                for column_name, definition in additions.items():
                    if column_name not in columns:
                        connection.execute(text(
                            f"ALTER TABLE {purchase_item_table} ADD COLUMN {column_name} {definition}"
                        ))

        # 日常表格的人工食材備註是空白可建的附加資料；
        # 部署若尚未執行 Alembic，仍可安全、重複地補上新表。
        KitchenDailyDishNote.__table__.create(bind=db.engine, checkfirst=True)
        daily_note_columns = {
            column["name"]
            for column in inspect(db.engine).get_columns("kitchen_daily_dish_note")
        }
        with db.engine.begin() as connection:
            for column_name in ("combo_count", "class_count", "bento_count", "small_bento_count"):
                if column_name not in daily_note_columns:
                    connection.execute(text(
                        f"ALTER TABLE kitchen_daily_dish_note ADD COLUMN {column_name} INTEGER"
                    ))
            if "school_class_counts" not in daily_note_columns:
                connection.execute(text(
                    "ALTER TABLE kitchen_daily_dish_note "
                    "ADD COLUMN school_class_counts TEXT NOT NULL DEFAULT '{}'"
                ))
            if "count_override_fields" not in daily_note_columns:
                connection.execute(text(
                    "ALTER TABLE kitchen_daily_dish_note "
                    "ADD COLUMN count_override_fields TEXT"
                ))

        # AI 菜單只增加營養欄位與自己的草稿表；全部 checkfirst / 欄位存在檢查。
        ai_models.ensure_schema(db.engine)
        from ftrace_models import ensure_schema as ensure_ftrace_schema
        ensure_ftrace_schema(db.engine)

        # Historical supplier prices already live in production.  Apply the
        # conservative, idempotent unit conversion after each deploy so a
        # pushed release updates zero-priced ingredient master rows as well.
        required_tables = {
            "kitchen_ingredient", "kitchen_supplier", "kitchen_supplier_item",
        }
        if all(inspector.has_table(table) for table in required_tables):
            from scripts.backfill_kitchen_unit_prices import backfill_prices

            selected = backfill_prices(
                date(2012, 1, 1),
                date(2025, 12, 31),
                Decimal("5"),
                Decimal("2000"),
                overwrite=False,
            )
            if selected:
                db.session.commit()


def create_app(config_overrides=None) -> Flask:
    app = Flask(__name__)
    app.config.from_object(Config)
    if config_overrides:
        app.config.update(config_overrides)

    # Existing tests should never touch the default local practice.db unless a
    # test explicitly supplies a practice bind of its own. Keep the bind
    # available, however, because Flask-SQLAlchemy retains bind metadata across
    # app instances and drop_all() expects an engine for every known bind.
    if app.config.get("TESTING") and (not config_overrides or "SQLALCHEMY_BINDS" not in config_overrides):
        app.config["SQLALCHEMY_BINDS"] = {
            "practice": app.config["SQLALCHEMY_DATABASE_URI"],
        }

    # 正式環境 fail closed：少了秘密或管理密碼就不要假裝安全上線。
    if app.config.get("PRODUCTION", False):
        if not app.config.get("SECRET_KEY_CONFIGURED", False):
            raise RuntimeError("PRODUCTION=1 時必須設定 SECRET_KEY。")
        if not (app.config.get("ADMIN_HR_PASSWORD") or app.config.get("ADMIN_MGR_PASSWORD")):
            raise RuntimeError("PRODUCTION=1 時至少要設定一組管理後台密碼。")
        if not app.config.get("KITCHEN_CSRF_ENABLED", True):
            raise RuntimeError("PRODUCTION=1 時不可關閉 KITCHEN_CSRF_ENABLED。")

    app.wsgi_app = ProxyFix(app.wsgi_app, x_for=1, x_proto=1, x_host=1)

    db.init_app(app)
    migrate.init_app(app, db)

    app.register_blueprint(auth_bp, url_prefix="/admin")
    app.register_blueprint(emp_bp, url_prefix="/admin")
    app.register_blueprint(rec_bp, url_prefix="/admin")
    app.register_blueprint(exp_bp, url_prefix="/admin")
    app.register_blueprint(import_bp, url_prefix="/admin")
    app.register_blueprint(order_bp, url_prefix="/admin/order-tool")
    app.register_blueprint(weekly_procurement_bp, url_prefix="/admin/order-tool")
    app.register_blueprint(school_ingredient_export_bp, url_prefix="/admin/order-tool")
    # Reuse the exact same views and features, but under a distinct URL
    # namespace. This is a different login/account, never a switch of the
    # formal /admin/order-tool pages into practice mode.
    app.register_blueprint(
        order_bp, name="practice_order_tool",
        url_prefix="/admin/order-tool/practice-workspace",
    )
    app.register_blueprint(
        weekly_procurement_bp, name="practice_weekly_procurement",
        url_prefix="/admin/order-tool/practice-workspace",
    )
    app.register_blueprint(
        school_ingredient_export_bp, name="practice_school_ingredient_export",
        url_prefix="/admin/order-tool/practice-workspace",
    )
    app.register_blueprint(practice_admin_bp, url_prefix="/admin/practice-users")
    app.register_blueprint(punch_bp)

    # Existing templates and views call url_for("order_tool.*") regardless
    # of the account type. Only on practice-workspace pages, resolve those
    # links to the practice endpoint. Formal links everywhere else are never
    # rewritten.
    original_url_for = app.url_for

    def account_scoped_url_for(endpoint, **values):
        if (request and request.path.startswith("/admin/order-tool/practice-workspace/")
                and endpoint.startswith((
                    "order_tool.", "weekly_procurement.",
                    "school_ingredient_export.",
                ))):
            endpoint = "practice_" + endpoint
        return original_url_for(endpoint, **values)

    app.url_for = account_scoped_url_for
    # Flask captures the URL builder in Jinja's globals at app creation time.
    # Update that reference too, or templates still generate *formal* links
    # even when the practice blueprint was used.
    app.jinja_env.globals["url_for"] = account_scoped_url_for

    # 非登合菜名範本本身有幾列格式不同；匯出前把所有資料列
    # 統一成第 2 列格式，避免日期、底色、框線在中間幾列跑掉。
    install_nonregistered_menu_export_format_fix(app)

    # 菜色配方清單會逐列計算 AP 生料；先把 BOM 與食材一次批次載入，
    # 避免正式站對遠端 PostgreSQL 產生每道菜一次的 N+1 查詢。
    install_recipe_performance_views(app)

    install_kitchen_access(app)

    @app.before_request
    def protect_admin_pages():
        practice_path = request.path.startswith("/admin/order-tool/practice-workspace/")
        account_login = request.endpoint == "practice_order_tool.ai_menu_practice_login"
        account_logout = request.endpoint == "practice_order_tool.ai_menu_practice_logout"

        # Compatibility for old public links: the old "practice login"
        # URL now takes people to the distinct practice account URL.
        if request.endpoint == "order_tool.ai_menu_practice_login":
            return redirect(url_for("practice_order_tool.ai_menu_practice_login"))
        if request.endpoint == "order_tool.ai_menu_practice":
            return redirect(url_for("practice_order_tool.index"))

        if practice_path and not (account_login or account_logout):
            from services.practice_database import clear_practice_session, touch_current_account
            if not session.get("practice_account_id") or touch_current_account() is None:
                clear_practice_session()
                return redirect(url_for("practice_order_tool.ai_menu_practice_login"))
            # Scope is selected by the URL, *never* by stale browser state.
            session["kitchen_practice"] = True
        else:
            # The formal menu always uses the formal database, even if the
            # same browser also has a practice account signed in.
            session["kitchen_practice"] = False

        kitchen_public = (
            request.path == "/admin/order-tool"
            or request.path.startswith("/admin/order-tool/")
        )
        if (request.path.startswith("/admin") and not kitchen_public
                and request.path not in {"/admin/login", "/admin/logout"}):
            if not session.get("role"):
                return redirect(url_for("auth.login", next=request.full_path.rstrip("?")))
        return None

    @app.after_request
    def clear_legacy_practice_mode_cookie(response):
        # Previous versions used a site-wide "practice mode" flag. Remove it
        # so old browsers do not redirect the *formal* procurement button.
        if request.path.startswith("/admin/order-tool"):
            response.delete_cookie("kitchen_practice_mode", path="/admin/order-tool")
        return response

    @app.cli.command("cleanup-practice-accounts")
    def cleanup_practice_accounts_command():
        """Delete named practice accounts inactive for the configured TTL."""
        from services.practice_database import cleanup_expired_accounts
        removed = cleanup_expired_accounts()
        print(f"Removed {removed} expired practice account(s).")

    @app.route("/")
    def home():
        return redirect(url_for("punch.qrcode_view"))

    # 本機 SQLite / 明確指定的測試環境可自動建正式資料表。
    # 練習 bind 一律在練習帳號第一次登入時才建立，避免啟動或測試誤碰沙盒。
    if app.config.get("AUTO_CREATE_DB", False):
        with app.app_context():
            db.create_all(bind_key=None)
    _ensure_kitchen_schema_compatibility(app)

    return app


if __name__ == "__main__":
    app = create_app()
    port = int(os.environ.get("PORT", 5000))
    debug = os.environ.get("FLASK_DEBUG", "0") == "1" and not app.config.get("PRODUCTION", False)
    app.run(host=os.environ.get("APP_HOST", "0.0.0.0"), port=port, debug=debug)
