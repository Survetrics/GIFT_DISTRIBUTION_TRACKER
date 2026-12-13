"""Run from the project root:  python -m pytest tests"""
import io
import re
import sys
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import tracker  # noqa: E402
from tracker import create_app  # noqa: E402
from tracker.models import Record  # noqa: E402

HEAD = ["Branch Name", "Member Code", "Member Name", "Member Mobile Number", "Account Number", "Due", "Policy Amt",
        "Dist Status", "Remark"]
MEMORY = {"SQLALCHEMY_DATABASE_URI": "sqlite:///:memory:"}


def row(branch="Laxmi Nagar", code="M1", account="A1", due=0, status="", remark="", mobile="9"):
    return [branch, code, "Asha", mobile, account, due, 1000, status, remark]


@pytest.fixture
def app(monkeypatch):
    for name in ("DATABASE_URL", "RENDER", "SECRET_KEY"):
        monkeypatch.delenv(name, raising=False)
    monkeypatch.setenv("ADMIN_PASSWORD", "test-admin-1")
    return create_app(MEMORY)


def token(c, url):
    return re.search(r'name="csrf_token" value="([^"]+)"', c.get(url, follow_redirects=True).text).group(1)


def login(app, user="admin", password="test-admin-1"):
    c = app.test_client()
    c.post("/login", data={"username": user, "password": password, "csrf_token": token(c, "/login")})
    return c


def branch_user(app, admin, name, branch):
    admin.post("/users/add", data={"csrf_token": token(admin, "/users"), "username": name,
                                   "password": "branch-pass-1", "role": "user", "branch": branch})
    return login(app, name, "branch-pass-1")


def preview(c, rows, head=HEAD):
    book = Workbook()
    for r in [head] + rows:
        book.active.append(r)
    out = io.BytesIO()
    book.save(out)
    out.seek(0)
    return c.post("/upload", data={"csrf_token": token(c, "/upload"), "file": (out, "g.xlsx")},
                  content_type="multipart/form-data", follow_redirects=True)


def upload(c, rows, head=HEAD):
    page = preview(c, rows, head).text
    pending = re.search(r'name="token" value="([^"]+)"', page).group(1)
    c.post("/upload/confirm", data={"csrf_token": token(c, "/upload"), "token": pending})
    return page


def get(app, account="A1"):
    with app.app_context():
        return Record.query.filter_by(account_number=account).one()


def post(c, app, account, action, **data):
    return c.post(f"/record/{get(app, account).id}{action}", data={"csrf_token": token(c, "/account"), **data},
                  follow_redirects=True)


def form(app, account="A1", **changes):
    """What the Update page posts, including the state the record had when the page was opened."""
    return {"loaded": get(app, account).version(), "due": "3", "policy_amt": "1000", "dist_status": "Pending", "delivered_to": "", "mob": "",
            "kyc_status": "", "remark": "", **changes}


# --- one gift per member
def test_member_with_policies_in_two_branches_gets_one_gift(app):
    admin = login(app)
    upload(admin, [row(account="A1"), row("Burari", account="A2")])
    laxmi, burari = branch_user(app, admin, "lax", "Laxmi Nagar"), branch_user(app, admin, "bur", "Burari")
    post(laxmi, app, "A1", "/deliver", delivered_to="Asha")
    assert get(app, "A2").dist_status == "Delivered"
    assert "already received the gift" in post(burari, app, "A2", "/deliver", delivered_to="Second").text
    assert get(app, "A2").delivered_to == "Asha"


def test_new_policy_uploaded_by_another_branch_is_already_delivered(app):
    admin = login(app)
    upload(admin, [row(account="A1"), row("Burari", "M9", "A9")])
    post(admin, app, "A1", "/deliver", delivered_to="Asha")
    upload(branch_user(app, admin, "bur", "Burari"), [row("Burari", account="A2")])
    assert get(app, "A2").dist_status == "Delivered"


def test_delivery_listed_by_one_branch_reaches_the_other_branch(app):
    admin = login(app)
    upload(admin, [row(account="A1"), row("Burari", account="A2")])
    upload(branch_user(app, admin, "bur", "Burari"), [row("Burari", account="A2", status="Delivered")])
    assert get(app, "A1").dist_status == "Delivered"


def test_branch_user_does_not_see_the_other_branch_policy(app):
    admin = login(app)
    upload(admin, [row(account="A1"), row("Burari", account="BURARI-77")])
    laxmi = branch_user(app, admin, "lax", "Laxmi Nagar")
    assert "BURARI-77" not in laxmi.get(f"/record/{get(app, 'A1').id}").text
    assert "BURARI-77" in admin.get(f"/record/{get(app, 'A1').id}").text


# --- re-upload keeps the delivery
def test_reupload_saying_pending_keeps_the_delivery(app):
    admin = login(app)
    upload(admin, [row()])
    post(admin, app, "A1", "/deliver", delivered_to="Asha")
    upload(admin, [row(status="Pending")])
    assert (get(app).dist_status, get(app).delivered_to) == ("Delivered", "Asha")


# --- dues
def test_blank_due_means_nothing_is_due(app):
    page = upload(login(app), [row(due=None), row(code="M2", account="A2", due="  ")])
    assert "2 row(s) have a blank Due" in page and "no readable Due" not in page
    assert (get(app).due, get(app).remark) == (0, "Completely paid")
    assert get(app, "A2").due == 0


def test_file_without_a_due_column_does_not_mark_anyone_paid(app):
    admin = login(app)
    upload(admin, [row(due=3)])
    cut = lambda cells: cells[:5] + cells[6:]
    upload(admin, [cut(row()), cut(row(code="M2", account="A2"))], head=cut(HEAD))
    assert (get(app).due, get(app, "A2").due) == (3, None)


def test_backup_keeps_an_unreadable_due_unknown(app):
    admin = login(app)
    upload(admin, [row(due="2 months")])
    rows = [list(r) for r in load_workbook(io.BytesIO(admin.get("/export").data)).active.values]
    upload(admin, rows[1:], head=rows[0])
    assert (get(app).due, get(app).remark) == (None, "Due missing")


def test_unreadable_due_is_not_completely_paid(app):
    admin = login(app)
    page = upload(admin, [row(due="2 months")])
    assert "no readable Due" in page
    assert (get(app).due, get(app).remark) == (None, "Due missing")
    for url in ("/", "/dashboard", "/export", f"/record/{get(app).id}"):
        assert admin.get(url).status_code == 200


def test_zero_due_is_completely_paid(app):
    upload(login(app), [row(due=0)])
    assert get(app).remark == "Completely paid"


def test_blank_due_on_reupload_clears_the_old_due(app):
    admin = login(app)
    upload(admin, [row(due=3)])
    upload(admin, [row(due=None)])
    assert (get(app).due, get(app).remark) == (0, "Completely paid")


def test_saving_a_record_with_unknown_due_does_not_turn_it_into_paid(app):
    admin = login(app)
    upload(admin, [row(due="2 months")])
    post(admin, app, "A1", "", **form(app, due="", remark="Due missing"))
    assert (get(app).due, get(app).remark) == (None, "Due missing")


# --- remarks
def test_automatic_remark_follows_the_due(app):
    admin = login(app)
    upload(admin, [row(due=3)])
    post(admin, app, "A1", "", **form(app, due="0", remark=get(app).remark))
    assert get(app).remark == "Completely paid"


def test_remark_typed_by_a_person_is_kept(app):
    admin = login(app)
    upload(admin, [row(due=3)])
    post(admin, app, "A1", "", **form(app, remark="Come later"))
    post(admin, app, "A1", "", **form(app, due="0", remark="Come later"))
    assert get(app).remark == "Come later"


def test_old_automatic_remark_in_a_reuploaded_file_is_not_kept(app):
    admin = login(app)
    upload(admin, [row(due=3)])
    upload(admin, [row(due=0, remark=get(app).remark)])
    assert get(app).remark == "Completely paid"


# --- files PostgreSQL would refuse
def test_too_long_value_names_the_row_instead_of_crashing(app):
    page = preview(login(app), [row(), row(account="A2", mobile="9" * 31)]).text
    assert "Row 3" in page and "Member Mobile" in page


def test_backup_can_be_uploaded_again(app):
    admin = login(app)
    upload(admin, [row(due=3), row(code="M2", account="A2", due=None)])
    rows = list(load_workbook(io.BytesIO(admin.get("/export").data)).active.values)
    assert len(rows) == 3


# --- hosting
def test_online_start_is_refused_with_the_published_defaults(monkeypatch):
    monkeypatch.setenv("RENDER", "true")
    for name in ("SECRET_KEY", "ADMIN_PASSWORD", "DATABASE_URL"):
        monkeypatch.delenv(name, raising=False)
    with pytest.raises(RuntimeError, match="SECRET_KEY"):
        create_app(MEMORY)
    monkeypatch.setenv("SECRET_KEY", "s" * 40)
    for weak in ("admin123", "", "x"):
        monkeypatch.setenv("ADMIN_PASSWORD", weak)
        with pytest.raises(RuntimeError, match="ADMIN_PASSWORD"):
            create_app(MEMORY)
    monkeypatch.setenv("ADMIN_PASSWORD", "a-real-password")
    with pytest.raises(RuntimeError, match="DATABASE_URL"):
        create_app()


def test_no_data_folder_is_made_when_another_database_is_used(monkeypatch, tmp_path):
    monkeypatch.setattr(tracker, "BASE_DIR", str(tmp_path))
    monkeypatch.setenv("ADMIN_PASSWORD", "test-admin-1")
    create_app(MEMORY)
    assert not (tmp_path / "data").exists()


def test_health_check_needs_no_login(app):
    assert app.test_client().get("/healthz").text == "ok"


# --- found by the independent review
def test_an_old_page_cannot_cancel_a_delivery(app):
    admin = login(app)
    upload(admin, [row(account="A1"), row("Burari", account="A2")])
    opened_before = form(app, mob="98")
    post(admin, app, "A2", "/deliver", delivered_to="Asha")
    page = post(admin, app, "A1", "", **opened_before).text
    assert "changed by someone else" in page
    assert (get(app, "A1").dist_status, get(app, "A2").dist_status) == ("Delivered", "Delivered")


def test_update_page_carries_the_version(app):
    admin = login(app)
    upload(admin, [row()])
    assert f'name="loaded" value="{get(app).version()}"' in admin.get(f"/record/{get(app).id}").text


@pytest.mark.parametrize("status, expected", [
    ("Delivered", "Delivered"), ("YES", "Delivered"), ("Gift given", "Delivered"),
    ("Undelivered", "Pending"), ("Yet to be delivered", "Pending"), ("To be given", "Pending"),
    ("Non delivered", "Pending"), ("Delivery refused", "Pending")])
def test_only_clear_wording_counts_as_delivered(app, status, expected):
    upload(login(app), [row(status=status)])
    assert get(app).dist_status == expected


@pytest.mark.parametrize("due", [0.5, "nan", "inf", 20261125000])
def test_impossible_due_is_missing_not_paid(app, due):
    upload(login(app), [row(due=due)])
    assert (get(app).due, get(app).remark) == (None, "Due missing")


@pytest.mark.parametrize("due, remark, expected", [
    (0, "Amount pending: Rs. 2,000 (2 due)", "Completely paid"), ("2 months", "Completely paid", "Due missing")])
def test_automatic_wording_in_a_file_is_worked_out_again(app, due, remark, expected):
    upload(login(app), [row(due=due, remark=remark)])
    assert get(app).remark == expected
