from flask import Flask

from app.database import init_db
from app.routes import (
    dashboard_bp,
    excel_sync_bp,
    main_bp,
    milestones_bp,
    nien_liem_bp,
    payment_bp,
    settings_bp,
    spirits_bp,
)


def create_app():
    app = Flask(__name__)
    init_db()

    for blueprint in (
        main_bp,
        dashboard_bp,
        nien_liem_bp,
        milestones_bp,
        spirits_bp,
        payment_bp,
        settings_bp,
        excel_sync_bp,
    ):
        app.register_blueprint(blueprint)

    return app
