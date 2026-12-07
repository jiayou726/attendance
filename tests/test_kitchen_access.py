from flask import Flask, session
from blueprints.kitchen_access import install_kitchen_access

def make_app():
    app = Flask(__name__)
    app.config.update(TESTING=True, SECRET_KEY="test-flask-secret",
                      KITCHEN_ACCESS_PASSWORD="test-only-password",
                      KITCHEN_SESSION_SECRET="test-only-signing-secret")
    install_kitchen_access(app)
    @app.get("/admin/order-tool/")
    def home():
        return "formal"
    @app.get("/admin/order-tool/recipes/1")
    def recipe():
        return "formal recipe"
    @app.post("/admin/order-tool/write")
    def write():
        return "formal write"
    @app.get("/admin/order-tool/practice-workspace/example")
    def practice():
        return "practice"
    @app.get("/punch/qrcode")
    def punch():
        return "punch"
    return app

def login(client, password, target="/admin/order-tool/recipes/1"):
    client.get("/admin/order-tool/login")
    with client.session_transaction() as sess:
        csrf = sess["_kitchen_access_csrf"]
    return client.post("/admin/order-tool/login", data={"csrf":csrf,"password":password,"next":target})

def test_gate_blocks_direct_access_and_preserves_other_routes():
    client = make_app().test_client()
    assert client.get("/admin/order-tool/").status_code == 302
    assert client.get("/admin/order-tool/recipes/1").status_code == 302
    assert client.post("/admin/order-tool/write").status_code == 401
    assert client.get("/punch/qrcode").status_code == 200
    assert client.get("/admin/order-tool/practice-workspace/example").status_code == 200
    assert login(client, "wrong").status_code == 401
    response = login(client, "test-only-password")
    assert response.status_code == 303
    assert client.get("/admin/order-tool/recipes/1").data == b"formal recipe"
    assert client.post("/admin/order-tool/write").status_code == 200

def test_login_rate_limit():
    client = make_app().test_client()
    for _ in range(5):
        assert login(client, "wrong").status_code == 401
    assert login(client, "test-only-password").status_code == 429

def test_no_external_redirect():
    client = make_app().test_client()
    response = login(client, "test-only-password", "//example.com/")
    assert response.headers["Location"] == "/admin/order-tool/"
