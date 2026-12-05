from app.routes.dashboard import bp as dashboard_bp
from app.routes.excel_sync import bp as excel_sync_bp
from app.routes.main import bp as main_bp
from app.routes.milestones import bp as milestones_bp
from app.routes.nien_liem import bp as nien_liem_bp
from app.routes.payment import bp as payment_bp
from app.routes.settings import bp as settings_bp
from app.routes.spirits import bp as spirits_bp

__all__ = [
    'dashboard_bp', 'excel_sync_bp', 'main_bp',
    'milestones_bp', 'nien_liem_bp', 'payment_bp', 'settings_bp', 'spirits_bp'
]
