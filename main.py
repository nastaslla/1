from __future__ import annotations

import os
import sqlite3
import uuid
from datetime import date, datetime, timedelta
from functools import wraps
from pathlib import Path
from shutil import copyfile

from flask import (
    Flask,
    flash,
    g,
    redirect,
    render_template,
    request,
    session,
    url_for,
)
from openpyxl import load_workbook
from PIL import Image, UnidentifiedImageError
from werkzeug.utils import secure_filename


BASE_DIR = Path(__file__).resolve().parent
DATABASE_DIR = BASE_DIR / "database"
DATABASE_PATH = DATABASE_DIR / "toy_shop.sqlite3"
SCHEMA_PATH = BASE_DIR / "schema.sql"
IMPORT_DIR = (
    BASE_DIR
    / "Прил_В4_КОД 09.02.07-2-2026-ПУ"
    / "Модуль 1"
    / "Прил_2_ОЗ_КОД 09.02.07-2-2026-М1"
    / "import"
)
STATIC_IMAGES_DIR = BASE_DIR / "static" / "images"
PRODUCT_IMAGES_DIR = STATIC_IMAGES_DIR / "products"
UPLOAD_IMAGES_DIR = STATIC_IMAGES_DIR / "uploads"
DEFAULT_IMAGE_PATH = "images/picture.png"
ROLE_CODES = {
    "Администратор": "admin",
    "Менеджер": "manager",
    "Авторизированный клиент": "client",
}

app = Flask(__name__)
app.secret_key = os.environ.get("TOY_SHOP_SECRET_KEY", "demo-exam-local-secret")


def get_db() -> sqlite3.Connection:
    if "db" not in g:
        connection = sqlite3.connect(DATABASE_PATH)
        connection.row_factory = sqlite3.Row
        connection.execute("PRAGMA foreign_keys = ON")
        g.db = connection
    return g.db


@app.teardown_appcontext
def close_db(_: object) -> None:
    connection = g.pop("db", None)
    if connection is not None:
        connection.close()


def open_setup_connection() -> sqlite3.Connection:
    DATABASE_DIR.mkdir(exist_ok=True)
    connection = sqlite3.connect(DATABASE_PATH)
    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA foreign_keys = ON")
    return connection


def initialize_database() -> None:
    DATABASE_DIR.mkdir(exist_ok=True)
    with open_setup_connection() as connection:
        connection.executescript(SCHEMA_PATH.read_text(encoding="utf-8"))
        prepare_static_assets()
        import_done = connection.execute(
            "SELECT value FROM app_metadata WHERE key = ?",
            ("initial_import_done",),
        ).fetchone()
        products_count = connection.execute("SELECT COUNT(*) FROM products").fetchone()[0]
        if import_done is None and products_count == 0:
            import_initial_data(connection)
        if import_done is None:
            connection.execute(
                """
                INSERT OR REPLACE INTO app_metadata (key, value)
                VALUES (?, ?)
                """,
                ("initial_import_done", "1"),
            )
            connection.commit()


def prepare_static_assets() -> None:
    STATIC_IMAGES_DIR.mkdir(parents=True, exist_ok=True)
    PRODUCT_IMAGES_DIR.mkdir(parents=True, exist_ok=True)
    UPLOAD_IMAGES_DIR.mkdir(parents=True, exist_ok=True)

    assets = {
        "picture.png": "picture.png",
        "icon.png": "icon.png",
        "logo.png": "icon.png",
    }
    for destination_name, source_name in assets.items():
        source_path = IMPORT_DIR / source_name
        destination_path = STATIC_IMAGES_DIR / destination_name
        if source_path.exists() and not destination_path.exists():
            copyfile(source_path, destination_path)


def import_initial_data(connection: sqlite3.Connection) -> None:
    import_users(connection)
    import_products(connection)
    import_pickup_points(connection)
    import_orders(connection)
    connection.commit()


def read_rows(filename: str) -> list[tuple]:
    workbook = load_workbook(IMPORT_DIR / filename, data_only=True)
    worksheet = workbook.active
    rows = []
    for row in worksheet.iter_rows(values_only=True):
        values = tuple("" if value is None else value for value in row)
        if any(str(value).strip() for value in values):
            rows.append(values)
    return rows


def get_or_create_id(connection: sqlite3.Connection, table: str, name: str) -> int:
    clean_name = str(name).strip()
    row = connection.execute(f"SELECT id FROM {table} WHERE name = ?", (clean_name,)).fetchone()
    if row:
        return int(row["id"])
    cursor = connection.execute(f"INSERT INTO {table} (name) VALUES (?)", (clean_name,))
    return int(cursor.lastrowid)


def import_users(connection: sqlite3.Connection) -> None:
    rows = read_rows("user_import.xlsx")
    for role_name, full_name, login, password, *_ in rows[1:]:
        role_id = get_or_create_id(connection, "roles", role_name)
        connection.execute(
            """
            INSERT INTO users (role_id, full_name, login, password)
            VALUES (?, ?, ?, ?)
            """,
            (role_id, str(full_name).strip(), str(login).strip(), str(password).strip()),
        )


def import_products(connection: sqlite3.Connection) -> None:
    rows = read_rows("Tovar.xlsx")
    for row in rows[1:]:
        (
            article,
            name,
            unit_name,
            price,
            supplier_name,
            manufacturer_name,
            category_name,
            discount_percent,
            stock_quantity,
            description,
            photo_name,
            *_,
        ) = row
        image_path = copy_product_image(str(photo_name).strip())
        connection.execute(
            """
            INSERT INTO products (
                article, name, unit_id, price, supplier_id, manufacturer_id,
                category_id, discount_percent, stock_quantity, description, image_path
            )
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                str(article).strip(),
                str(name).strip(),
                get_or_create_id(connection, "units", unit_name),
                float(price),
                get_or_create_id(connection, "suppliers", supplier_name),
                get_or_create_id(connection, "manufacturers", manufacturer_name),
                get_or_create_id(connection, "categories", category_name),
                float(discount_percent),
                int(stock_quantity),
                str(description).strip(),
                image_path,
            ),
        )


def import_pickup_points(connection: sqlite3.Connection) -> None:
    rows = read_rows("Пункты выдачи_import.xlsx")
    for (address, *_) in rows:
        clean_address = str(address).strip()
        if clean_address:
            connection.execute("INSERT INTO pickup_points (address) VALUES (?)", (clean_address,))


def import_orders(connection: sqlite3.Connection) -> None:
    rows = read_rows("Заказ_import.xlsx")
    for row in rows[1:]:
        (
            order_number,
            items_text,
            order_date,
            delivery_date,
            pickup_point_id,
            client_name,
            receive_code,
            status_name,
            *_,
        ) = row
        status_id = get_or_create_id(connection, "order_statuses", str(status_name).strip())
        client_id = find_client_id(connection, str(client_name).strip())
        cursor = connection.execute(
            """
            INSERT INTO orders (
                order_number, client_id, pickup_point_id, receive_code,
                order_date, delivery_date, status_id
            )
            VALUES (?, ?, ?, ?, ?, ?, ?)
            """,
            (
                int(order_number),
                client_id,
                int(pickup_point_id),
                str(receive_code).strip(),
                normalize_date(order_date),
                normalize_date(delivery_date),
                status_id,
            ),
        )
        order_id = int(cursor.lastrowid)
        for article, quantity in parse_order_items(str(items_text)):
            product = connection.execute(
                "SELECT id FROM products WHERE article = ?",
                (article,),
            ).fetchone()
            if product:
                connection.execute(
                    """
                    INSERT INTO order_items (order_id, product_id, quantity)
                    VALUES (?, ?, ?)
                    """,
                    (order_id, int(product["id"]), quantity),
                )


def find_client_id(connection: sqlite3.Connection, full_name: str) -> int | None:
    row = connection.execute(
        """
        SELECT users.id
        FROM users
        JOIN roles ON roles.id = users.role_id
        WHERE users.full_name = ? AND roles.name = ?
        """,
        (full_name, "Авторизированный клиент"),
    ).fetchone()
    if row:
        return int(row["id"])
    fallback = connection.execute(
        "SELECT id FROM users WHERE full_name = ? ORDER BY id LIMIT 1",
        (full_name,),
    ).fetchone()
    return int(fallback["id"]) if fallback else None


def normalize_date(value: object) -> str | None:
    if value in ("", None):
        return None
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, (int, float)):
        return (datetime(1899, 12, 30) + timedelta(days=int(value))).date().isoformat()

    text = str(value).strip()
    for date_format in ("%d.%m.%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(text, date_format).date().isoformat()
        except ValueError:
            continue
    return None


def parse_order_items(items_text: str) -> list[tuple[str, int]]:
    parts = [part.strip() for part in items_text.split(",") if part.strip()]
    if len(parts) % 2 != 0:
        raise ValueError("Укажите артикулы и количество парами.")

    result = []
    for index in range(0, len(parts), 2):
        article = parts[index]
        try:
            quantity = int(parts[index + 1])
        except ValueError as error:
            raise ValueError(f"Количество для артикула {article} должно быть целым числом.") from error
        if quantity <= 0:
            raise ValueError(f"Количество для артикула {article} должно быть больше нуля.")
        result.append((article, quantity))
    return result


def find_import_image(filename: str) -> Path | None:
    requested_name = Path(filename).name.lower()
    for file_path in IMPORT_DIR.iterdir():
        if file_path.name.lower() == requested_name:
            return file_path
    return None


def copy_product_image(filename: str) -> str:
    source_path = find_import_image(filename)
    if source_path is None:
        return DEFAULT_IMAGE_PATH

    destination_name = f"{Path(filename).stem.lower()}.jpg"
    destination_path = PRODUCT_IMAGES_DIR / destination_name
    if not destination_path.exists():
        resize_image(source_path, destination_path)
    return f"images/products/{destination_name}"


def resize_image(source_path: Path, destination_path: Path) -> None:
    with Image.open(source_path) as image:
        image.thumbnail((300, 200))
        if image.mode not in ("RGB", "L"):
            image = image.convert("RGB")
        image.save(destination_path, format="JPEG", quality=90)


def get_role_code() -> str | None:
    return session.get("role_code")


def require_login(view):
    @wraps(view)
    def wrapped(*args, **kwargs):
        if get_role_code() is None:
            return redirect(url_for("login"))
        return view(*args, **kwargs)

    return wrapped


def require_admin(view):
    @wraps(view)
    def wrapped(*args, **kwargs):
        if get_role_code() != "admin":
            flash("Это действие доступно только администратору.", "error")
            return redirect(url_for("products"))
        return view(*args, **kwargs)

    return wrapped


def require_orders_access(view):
    @wraps(view)
    def wrapped(*args, **kwargs):
        if get_role_code() not in ("manager", "admin"):
            flash("Раздел заказов доступен менеджеру и администратору.", "error")
            return redirect(url_for("products"))
        return view(*args, **kwargs)

    return wrapped


@app.before_request
def ensure_database() -> None:
    initialize_database()


@app.context_processor
def inject_context() -> dict:
    return {
        "role_code": get_role_code(),
        "user_full_name": session.get("full_name"),
    }


@app.template_filter("money")
def money(value: object) -> str:
    number = float(value or 0)
    return f"{number:,.2f}".replace(",", " ").replace(".", ",")


@app.template_filter("percent")
def percent(value: object) -> str:
    number = float(value or 0)
    if number.is_integer():
        return str(int(number))
    return str(number).replace(".", ",")


@app.route("/", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        login_value = request.form.get("login", "").strip()
        password_value = request.form.get("password", "").strip()
        if not login_value or not password_value:
            flash("Введите логин и пароль.", "error")
            return render_template("login.html")

        user = get_db().execute(
            """
            SELECT users.id, users.full_name, users.login, roles.name AS role_name
            FROM users
            JOIN roles ON roles.id = users.role_id
            WHERE users.login = ? AND users.password = ?
            """,
            (login_value, password_value),
        ).fetchone()
        if user is None:
            flash("Пользователь с указанным логином и паролем не найден.", "error")
            return render_template("login.html")

        session.clear()
        session["user_id"] = int(user["id"])
        session["full_name"] = user["full_name"]
        session["role_name"] = user["role_name"]
        session["role_code"] = ROLE_CODES[user["role_name"]]
        return redirect(url_for("products"))

    return render_template("login.html")


@app.post("/guest")
def guest_login():
    session.clear()
    session["full_name"] = "Гость"
    session["role_name"] = "Гость"
    session["role_code"] = "guest"
    return redirect(url_for("products"))


@app.get("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


@app.get("/products")
@require_login
def products():
    controls_enabled = get_role_code() in ("manager", "admin")
    filters = {
        "search": request.args.get("search", "").strip() if controls_enabled else "",
        "supplier_id": request.args.get("supplier_id", "").strip() if controls_enabled else "",
        "sort": request.args.get("sort", "").strip() if controls_enabled else "",
    }
    return render_template(
        "products.html",
        products=fetch_products(filters),
        suppliers=fetch_suppliers(),
        filters=filters,
        controls_enabled=controls_enabled,
    )


@app.route("/products/new", methods=["GET", "POST"])
@require_login
@require_admin
def product_create():
    if request.method == "POST":
        product_id = save_product()
        if product_id is not None:
            flash("Товар добавлен.", "success")
            return redirect(url_for("products"))
    return render_template(
        "product_form.html",
        product=None,
        form_data=request.form,
        categories=fetch_lookup("categories"),
        suppliers=fetch_lookup("suppliers"),
    )


@app.route("/products/<int:product_id>/edit", methods=["GET", "POST"])
@require_login
@require_admin
def product_edit(product_id: int):
    product = fetch_product(product_id)
    if product is None:
        flash("Товар не найден.", "error")
        return redirect(url_for("products"))

    if request.method == "POST":
        updated_id = save_product(product_id)
        if updated_id is not None:
            flash("Товар обновлен.", "success")
            return redirect(url_for("products"))
        product = fetch_product(product_id)

    return render_template(
        "product_form.html",
        product=product,
        form_data=request.form if request.method == "POST" else product,
        categories=fetch_lookup("categories"),
        suppliers=fetch_lookup("suppliers"),
    )


@app.post("/products/<int:product_id>/delete")
@require_login
@require_admin
def product_delete(product_id: int):
    database = get_db()
    product = fetch_product(product_id)
    if product is None:
        flash("Товар не найден.", "error")
        return redirect(url_for("products"))

    usage_count = database.execute(
        "SELECT COUNT(*) FROM order_items WHERE product_id = ?",
        (product_id,),
    ).fetchone()[0]
    if usage_count:
        flash("Товар нельзя удалить, потому что он присутствует в заказе.", "error")
        return redirect(url_for("products"))

    database.execute("DELETE FROM products WHERE id = ?", (product_id,))
    database.commit()
    delete_app_image(product["image_path"])
    flash("Товар удален.", "success")
    return redirect(url_for("products"))


@app.get("/orders")
@require_login
@require_orders_access
def orders():
    return render_template("orders.html", orders=fetch_orders())


@app.route("/orders/new", methods=["GET", "POST"])
@require_login
@require_admin
def order_create():
    if request.method == "POST":
        order_id = save_order()
        if order_id is not None:
            flash("Заказ добавлен.", "success")
            return redirect(url_for("orders"))
    return render_template(
        "order_form.html",
        order=None,
        form_data=request.form,
        statuses=fetch_lookup("order_statuses"),
        pickup_points=fetch_pickup_points(),
        clients=fetch_clients(),
    )


@app.route("/orders/<int:order_id>/edit", methods=["GET", "POST"])
@require_login
@require_admin
def order_edit(order_id: int):
    order = fetch_order(order_id)
    if order is None:
        flash("Заказ не найден.", "error")
        return redirect(url_for("orders"))

    if request.method == "POST":
        updated_id = save_order(order_id)
        if updated_id is not None:
            flash("Заказ обновлен.", "success")
            return redirect(url_for("orders"))
        order = fetch_order(order_id)

    return render_template(
        "order_form.html",
        order=order,
        form_data=request.form if request.method == "POST" else order,
        statuses=fetch_lookup("order_statuses"),
        pickup_points=fetch_pickup_points(),
        clients=fetch_clients(),
    )


@app.post("/orders/<int:order_id>/delete")
@require_login
@require_admin
def order_delete(order_id: int):
    database = get_db()
    database.execute("DELETE FROM orders WHERE id = ?", (order_id,))
    database.commit()
    flash("Заказ удален.", "success")
    return redirect(url_for("orders"))


def fetch_products(filters: dict[str, str]) -> list[sqlite3.Row]:
    database = get_db()
    where_clauses = []
    params: list[object] = []

    supplier_id = filters.get("supplier_id", "")
    if supplier_id:
        where_clauses.append("products.supplier_id = ?")
        params.append(int(supplier_id))

    search = filters.get("search", "")
    text_columns = [
        "products.article",
        "products.name",
        "products.description",
        "units.name",
        "suppliers.name",
        "manufacturers.name",
        "categories.name",
    ]
    for token in search.lower().split():
        where_clauses.append(
            "(" + " OR ".join(f"LOWER({column}) LIKE ?" for column in text_columns) + ")"
        )
        params.extend([f"%{token}%"] * len(text_columns))

    sort_map = {
        "price_asc": "products.price ASC",
        "price_desc": "products.price DESC",
        "stock_asc": "products.stock_quantity ASC",
        "stock_desc": "products.stock_quantity DESC",
    }
    order_by = sort_map.get(filters.get("sort", ""), "products.name COLLATE NOCASE ASC")
    where_sql = f"WHERE {' AND '.join(where_clauses)}" if where_clauses else ""
    return database.execute(
        f"""
        SELECT
            products.*,
            units.name AS unit_name,
            suppliers.name AS supplier_name,
            manufacturers.name AS manufacturer_name,
            categories.name AS category_name
        FROM products
        JOIN units ON units.id = products.unit_id
        JOIN suppliers ON suppliers.id = products.supplier_id
        JOIN manufacturers ON manufacturers.id = products.manufacturer_id
        JOIN categories ON categories.id = products.category_id
        {where_sql}
        ORDER BY {order_by}
        """,
        params,
    ).fetchall()


def fetch_product(product_id: int) -> sqlite3.Row | None:
    return get_db().execute(
        """
        SELECT
            products.*,
            units.name AS unit_name,
            suppliers.name AS supplier_name,
            manufacturers.name AS manufacturer_name,
            categories.name AS category_name
        FROM products
        JOIN units ON units.id = products.unit_id
        JOIN suppliers ON suppliers.id = products.supplier_id
        JOIN manufacturers ON manufacturers.id = products.manufacturer_id
        JOIN categories ON categories.id = products.category_id
        WHERE products.id = ?
        """,
        (product_id,),
    ).fetchone()


def fetch_suppliers() -> list[sqlite3.Row]:
    return fetch_lookup("suppliers")


def fetch_lookup(table: str) -> list[sqlite3.Row]:
    return get_db().execute(f"SELECT id, name FROM {table} ORDER BY name COLLATE NOCASE").fetchall()


def fetch_pickup_points() -> list[sqlite3.Row]:
    return get_db().execute("SELECT id, address FROM pickup_points ORDER BY id").fetchall()


def fetch_clients() -> list[sqlite3.Row]:
    return get_db().execute(
        """
        SELECT users.id, users.full_name
        FROM users
        JOIN roles ON roles.id = users.role_id
        WHERE roles.name = ?
        ORDER BY users.full_name COLLATE NOCASE
        """,
        ("Авторизированный клиент",),
    ).fetchall()


def save_product(product_id: int | None = None) -> int | None:
    database = get_db()
    existing_product = fetch_product(product_id) if product_id is not None else None
    errors = []

    article = request.form.get("article", "").strip()
    name = request.form.get("name", "").strip()
    description = request.form.get("description", "").strip()
    manufacturer_name = request.form.get("manufacturer_name", "").strip()
    unit_name = request.form.get("unit_name", "").strip()
    category_id = request.form.get("category_id", "").strip()
    supplier_id = request.form.get("supplier_id", "").strip()
    price = parse_non_negative_float(request.form.get("price", ""), "Цена", errors)
    stock_quantity = parse_non_negative_int(
        request.form.get("stock_quantity", ""),
        "Количество на складе",
        errors,
    )
    discount_percent = parse_percent(request.form.get("discount_percent", ""), errors)

    if not article:
        errors.append("Укажите артикул товара.")
    if not name:
        errors.append("Укажите наименование товара.")
    if not category_id:
        errors.append("Выберите категорию товара.")
    if not supplier_id:
        errors.append("Выберите поставщика.")
    if not manufacturer_name:
        errors.append("Укажите производителя.")
    if not unit_name:
        errors.append("Укажите единицу измерения.")

    duplicate = database.execute("SELECT id FROM products WHERE article = ?", (article,)).fetchone()
    if duplicate and (product_id is None or int(duplicate["id"]) != product_id):
        errors.append("Товар с таким артикулом уже существует.")

    image_path = existing_product["image_path"] if existing_product else DEFAULT_IMAGE_PATH
    uploaded_file = request.files.get("image")
    new_image_path = None
    if uploaded_file and uploaded_file.filename:
        try:
            new_image_path = save_uploaded_image(uploaded_file, article or "product")
            image_path = new_image_path
        except ValueError as error:
            errors.append(str(error))

    if errors:
        for error in errors:
            flash(error, "error")
        if new_image_path:
            delete_app_image(new_image_path)
        return None

    unit_id = get_or_create_id(database, "units", unit_name)
    manufacturer_id = get_or_create_id(database, "manufacturers", manufacturer_name)
    if product_id is None:
        cursor = database.execute(
            """
            INSERT INTO products (
                article, name, unit_id, price, supplier_id, manufacturer_id,
                category_id, discount_percent, stock_quantity, description, image_path
            )
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                article,
                name,
                unit_id,
                price,
                int(supplier_id),
                manufacturer_id,
                int(category_id),
                discount_percent,
                stock_quantity,
                description,
                image_path,
            ),
        )
        database.commit()
        return int(cursor.lastrowid)

    old_image_path = existing_product["image_path"]
    database.execute(
        """
        UPDATE products
        SET article = ?, name = ?, unit_id = ?, price = ?, supplier_id = ?,
            manufacturer_id = ?, category_id = ?, discount_percent = ?,
            stock_quantity = ?, description = ?, image_path = ?
        WHERE id = ?
        """,
        (
            article,
            name,
            unit_id,
            price,
            int(supplier_id),
            manufacturer_id,
            int(category_id),
            discount_percent,
            stock_quantity,
            description,
            image_path,
            product_id,
        ),
    )
    database.commit()
    if new_image_path and old_image_path != new_image_path:
        delete_app_image(old_image_path)
    return product_id


def parse_non_negative_float(value: str, label: str, errors: list[str]) -> float:
    try:
        number = float(value.replace(",", "."))
    except ValueError:
        errors.append(f"{label} должна быть числом.")
        return 0
    if number < 0:
        errors.append(f"{label} не может быть отрицательной.")
    return number


def parse_non_negative_int(value: str, label: str, errors: list[str]) -> int:
    try:
        number = int(value)
    except ValueError:
        errors.append(f"{label} должно быть целым числом.")
        return 0
    if number < 0:
        errors.append(f"{label} не может быть отрицательным.")
    return number


def parse_percent(value: str, errors: list[str]) -> float:
    number = parse_non_negative_float(value or "0", "Скидка", errors)
    if number > 100:
        errors.append("Скидка не может быть больше 100%.")
    return number


def save_uploaded_image(uploaded_file, article: str) -> str:
    original_name = secure_filename(uploaded_file.filename or "")
    extension = Path(original_name).suffix.lower()
    if extension not in {".jpg", ".jpeg", ".png"}:
        raise ValueError("Загрузите изображение в формате JPG или PNG.")

    safe_article = secure_filename(article) or "product"
    destination_name = f"{safe_article}_{uuid.uuid4().hex[:8]}.jpg"
    destination_path = UPLOAD_IMAGES_DIR / destination_name
    try:
        with Image.open(uploaded_file.stream) as image:
            image.thumbnail((300, 200))
            if image.mode not in ("RGB", "L"):
                image = image.convert("RGB")
            image.save(destination_path, format="JPEG", quality=90)
    except UnidentifiedImageError as error:
        raise ValueError("Файл изображения поврежден или имеет неподдерживаемый формат.") from error
    return f"images/uploads/{destination_name}"


def delete_app_image(image_path: str | None) -> None:
    if not image_path or image_path == DEFAULT_IMAGE_PATH:
        return
    if not (image_path.startswith("images/products/") or image_path.startswith("images/uploads/")):
        return
    file_path = STATIC_IMAGES_DIR.parent / image_path
    if file_path.exists():
        file_path.unlink()


def fetch_orders() -> list[sqlite3.Row]:
    return get_db().execute(
        """
        SELECT
            orders.*,
            users.full_name AS client_name,
            pickup_points.address AS pickup_address,
            order_statuses.name AS status_name,
            GROUP_CONCAT(products.article || ' x' || order_items.quantity, ', ') AS items_text
        FROM orders
        LEFT JOIN users ON users.id = orders.client_id
        JOIN pickup_points ON pickup_points.id = orders.pickup_point_id
        JOIN order_statuses ON order_statuses.id = orders.status_id
        LEFT JOIN order_items ON order_items.order_id = orders.id
        LEFT JOIN products ON products.id = order_items.product_id
        GROUP BY orders.id
        ORDER BY orders.order_number
        """
    ).fetchall()


def fetch_order(order_id: int) -> sqlite3.Row | None:
    row = get_db().execute(
        """
        SELECT
            orders.*,
            GROUP_CONCAT(products.article || ', ' || order_items.quantity, ', ') AS items_input
        FROM orders
        LEFT JOIN order_items ON order_items.order_id = orders.id
        LEFT JOIN products ON products.id = order_items.product_id
        WHERE orders.id = ?
        GROUP BY orders.id
        """,
        (order_id,),
    ).fetchone()
    return row


def save_order(order_id: int | None = None) -> int | None:
    database = get_db()
    errors = []

    items_input = request.form.get("items_input", "").strip()
    status_id = request.form.get("status_id", "").strip()
    pickup_point_id = request.form.get("pickup_point_id", "").strip()
    client_id = request.form.get("client_id", "").strip() or None
    receive_code = request.form.get("receive_code", "").strip()
    order_date = validate_form_date(request.form.get("order_date", "").strip(), "Дата заказа", errors)
    delivery_date = validate_form_date(
        request.form.get("delivery_date", "").strip(),
        "Дата выдачи",
        errors,
    )

    if not status_id:
        errors.append("Выберите статус заказа.")
    if not pickup_point_id:
        errors.append("Выберите пункт выдачи.")
    if not items_input:
        errors.append("Укажите артикулы товаров и количество.")

    order_items = []
    if items_input:
        try:
            parsed_items = parse_order_items(items_input)
            order_items = resolve_order_items(database, parsed_items)
        except ValueError as error:
            errors.append(str(error))

    if errors:
        for error in errors:
            flash(error, "error")
        return None

    if order_id is None:
        next_number = database.execute(
            "SELECT COALESCE(MAX(order_number), 0) + 1 FROM orders"
        ).fetchone()[0]
        cursor = database.execute(
            """
            INSERT INTO orders (
                order_number, client_id, pickup_point_id, receive_code,
                order_date, delivery_date, status_id
            )
            VALUES (?, ?, ?, ?, ?, ?, ?)
            """,
            (
                int(next_number),
                int(client_id) if client_id else None,
                int(pickup_point_id),
                receive_code,
                order_date,
                delivery_date,
                int(status_id),
            ),
        )
        order_id = int(cursor.lastrowid)
    else:
        database.execute(
            """
            UPDATE orders
            SET client_id = ?, pickup_point_id = ?, receive_code = ?,
                order_date = ?, delivery_date = ?, status_id = ?
            WHERE id = ?
            """,
            (
                int(client_id) if client_id else None,
                int(pickup_point_id),
                receive_code,
                order_date,
                delivery_date,
                int(status_id),
                order_id,
            ),
        )
        database.execute("DELETE FROM order_items WHERE order_id = ?", (order_id,))

    for product_id, quantity in order_items:
        database.execute(
            "INSERT INTO order_items (order_id, product_id, quantity) VALUES (?, ?, ?)",
            (order_id, product_id, quantity),
        )
    database.commit()
    return order_id


def validate_form_date(value: str, label: str, errors: list[str]) -> str | None:
    if not value:
        return None
    try:
        return datetime.strptime(value, "%Y-%m-%d").date().isoformat()
    except ValueError:
        errors.append(f"{label} должна быть указана в формате ГГГГ-ММ-ДД.")
        return None


def resolve_order_items(
    database: sqlite3.Connection,
    parsed_items: list[tuple[str, int]],
) -> list[tuple[int, int]]:
    resolved: dict[int, int] = {}
    for article, quantity in parsed_items:
        product = database.execute(
            "SELECT id FROM products WHERE article = ?",
            (article,),
        ).fetchone()
        if product is None:
            raise ValueError(f"Товар с артикулом {article} не найден.")
        product_id = int(product["id"])
        resolved[product_id] = resolved.get(product_id, 0) + quantity
    return list(resolved.items())


if __name__ == "__main__":
    initialize_database()
    port = int(os.environ.get("PORT", "5000"))
    app.run(host="127.0.0.1", port=port, debug=True, use_reloader=False)
