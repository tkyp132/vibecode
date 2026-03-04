from datetime import datetime
from io import BytesIO

from flask import Flask, render_template, request, redirect, url_for, flash, send_file
from flask_sqlalchemy import SQLAlchemy
from openpyxl import Workbook


app = Flask(__name__)
app.config["SECRET_KEY"] = "change-me-in-production"
app.config["SQLALCHEMY_DATABASE_URI"] = "sqlite:///purchase_requests.db"
app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False

db = SQLAlchemy(app)


class PurchaseRequest(db.Model):
    __tablename__ = "purchase_requests"

    id = db.Column(db.Integer, primary_key=True)
    title = db.Column(db.String(200), nullable=False)
    description = db.Column(db.Text, nullable=True)
    requester = db.Column(db.String(120), nullable=False)
    department = db.Column(db.String(120), nullable=True)
    quantity = db.Column(db.Integer, nullable=False, default=1)
    unit = db.Column(db.String(50), nullable=True, default="шт.")
    estimated_price = db.Column(db.Float, nullable=True)
    status = db.Column(db.String(30), nullable=False, default="Новая")
    created_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)
    updated_at = db.Column(
        db.DateTime, nullable=False, default=datetime.utcnow, onupdate=datetime.utcnow
    )


@app.route("/", methods=["GET"])
def index():
    status_filter = request.args.get("status") or ""
    query = PurchaseRequest.query.order_by(PurchaseRequest.created_at.desc())
    if status_filter:
        query = query.filter_by(status=status_filter)
    requests_list = query.all()

    statuses = ["Новая", "На согласовании", "Одобрена", "Отклонена", "Закуплено"]

    return render_template(
        "index.html",
        requests=requests_list,
        statuses=statuses,
        current_status=status_filter,
    )


@app.route("/new", methods=["POST"])
def create_request():
    title = request.form.get("title", "").strip()
    requester = request.form.get("requester", "").strip()
    description = request.form.get("description", "").strip()
    department = request.form.get("department", "").strip()
    quantity_raw = request.form.get("quantity", "").strip()
    unit = request.form.get("unit", "").strip() or "шт."
    estimated_price_raw = request.form.get("estimated_price", "").strip()

    errors = []
    if not title:
        errors.append("Название обязательно.")
    if not requester:
        errors.append("Инициатор обязателен.")

    try:
        quantity = int(quantity_raw or "1")
        if quantity <= 0:
            raise ValueError
    except ValueError:
        errors.append("Количество должно быть положительным целым числом.")
        quantity = 1

    estimated_price = None
    if estimated_price_raw:
        try:
            estimated_price = float(estimated_price_raw.replace(",", "."))
        except ValueError:
            errors.append("Ориентировочная цена должна быть числом.")

    if errors:
        for e in errors:
            flash(e, "danger")
        return redirect(url_for("index"))

    pr = PurchaseRequest(
        title=title,
        requester=requester,
        description=description or None,
        department=department or None,
        quantity=quantity,
        unit=unit,
        estimated_price=estimated_price,
        status="Новая",
    )
    db.session.add(pr)
    db.session.commit()

    flash("Заявка успешно создана.", "success")
    return redirect(url_for("index"))


@app.route("/request/<int:request_id>/status", methods=["POST"])
def update_status(request_id: int):
    pr = PurchaseRequest.query.get_or_404(request_id)
    new_status = request.form.get("status", "").strip()
    allowed_statuses = ["Новая", "На согласовании", "Одобрена", "Отклонена", "Закуплено"]
    if new_status not in allowed_statuses:
        flash("Недопустимый статус.", "danger")
        return redirect(url_for("index"))

    pr.status = new_status
    db.session.commit()
    flash("Статус обновлён.", "success")
    return redirect(url_for("index"))


@app.route("/report", methods=["GET"])
def report():
    requests_list = PurchaseRequest.query.order_by(PurchaseRequest.created_at.desc()).all()

    statuses = ["Новая", "На согласовании", "Одобрена", "Отклонена", "Закуплено"]
    total_count = len(requests_list)
    by_status = {s: 0 for s in statuses}
    total_estimated = 0.0

    for r in requests_list:
        if r.status in by_status:
            by_status[r.status] += 1
        if r.estimated_price:
            total_estimated += r.estimated_price

    return render_template(
        "report.html",
        requests=requests_list,
        statuses=statuses,
        total_count=total_count,
        by_status=by_status,
        total_estimated=total_estimated,
    )


@app.route("/export/xls", methods=["GET"])
def export_xls():
    wb = Workbook()
    ws = wb.active
    ws.title = "Заявки"

    headers = [
        "ID",
        "Название",
        "Описание",
        "Инициатор",
        "Подразделение",
        "Количество",
        "Ед. изм.",
        "Оценка, ₽",
        "Статус",
        "Создано",
        "Обновлено",
    ]
    ws.append(headers)

    requests_list = PurchaseRequest.query.order_by(PurchaseRequest.created_at.asc()).all()
    for r in requests_list:
        ws.append(
            [
                r.id,
                r.title,
                r.description or "",
                r.requester,
                r.department or "",
                r.quantity,
                r.unit or "",
                r.estimated_price if r.estimated_price is not None else "",
                r.status,
                r.created_at.strftime("%Y-%m-%d %H:%M:%S"),
                r.updated_at.strftime("%Y-%m-%d %H:%M:%S"),
            ]
        )

    stream = BytesIO()
    wb.save(stream)
    stream.seek(0)

    filename = f"purchase_requests_{datetime.utcnow().strftime('%Y%m%d_%H%M%S')}.xlsx"

    return send_file(
        stream,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


if __name__ == "__main__":
    with app.app_context():
        db.create_all()
    app.run(debug=True)

