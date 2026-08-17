import json
import os
import random
import sqlite3
import calendar
from contextlib import contextmanager
from functools import wraps
from datetime import date, datetime, timedelta
from pathlib import Path

from flask import Flask, jsonify, request, send_from_directory, session
from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException
from werkzeug.security import check_password_hash, generate_password_hash
from werkzeug.utils import secure_filename


BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = Path(os.environ.get("DATA_DIR", BASE_DIR / "data"))
DB_PATH = DATA_DIR / "asset_recovery.db"
DATA_DIR.mkdir(parents=True, exist_ok=True)

app = Flask(__name__, static_folder=None)
app.config["MAX_CONTENT_LENGTH"] = 30 * 1024 * 1024
app.config["SECRET_KEY"] = os.environ.get("SECRET_KEY", "change-this-secret-in-production")
app.config["SESSION_COOKIE_HTTPONLY"] = True
app.config["SESSION_COOKIE_SAMESITE"] = "Lax"


WORKFLOW_NODES = [
    ("receive", "接收", "action", 1, 70, 430),
    ("archive_handover", "档案交接", "action", 2, 300, 430),
    ("judicial_classification", "司法状态分类", "decision", 3, 540, 430),
    ("collection", "催收", "action", 4, 790, 190),
    ("pretrial_approval", "诉前审批", "action", 5, 1020, 190),
    ("legal_initiation", "诉讼/仲裁发起", "action", 6, 1250, 190),
    ("materials_submitted", "等待案号", "action", 7, 1020, 670),
    ("filing", "立案", "action", 8, 1490, 430),
    ("result_route", "判决或调解", "decision", 9, 1740, 430),
    ("judgement_result", "判决结果", "action", 10, 1740, 160),
    ("litigation_mediation", "诉讼调解", "action", 11, 1740, 720),
    ("mediation_agreement", "调解协议", "action", 12, 1980, 720),
    ("mediation_performed", "是否履约", "decision", 13, 2220, 720),
    ("apply_execution", "申请执行", "action", 14, 2240, 430),
    ("execution_route", "常规或和解流程", "decision", 15, 2480, 430),
    ("execution_termination", "执行终本", "action", 16, 3200, 160),
    ("external_collection", "委外催收", "action", 17, 3440, 160),
    ("execution_settlement", "执行和解", "action", 18, 2480, 720),
    ("settlement_agreement", "和解协议", "action", 19, 2720, 720),
    ("settlement_performed", "是否履约", "decision", 20, 2960, 720),
    ("reapply_execution", "申请执行", "action", 21, 2960, 430),
    ("close_case", "结案", "action", 22, 3200, 930),
]

WORKFLOW_EDGES = [
    ("receive", "archive_handover", ""),
    ("archive_handover", "judicial_classification", ""),
    ("judicial_classification", "collection", "未诉"),
    ("judicial_classification", "materials_submitted", "已诉"),
    ("collection", "pretrial_approval", ""),
    ("pretrial_approval", "legal_initiation", ""),
    ("materials_submitted", "filing", ""),
    ("legal_initiation", "filing", ""),
    ("filing", "result_route", ""),
    ("result_route", "judgement_result", "判决"),
    ("result_route", "litigation_mediation", "调解"),
    ("judgement_result", "apply_execution", ""),
    ("litigation_mediation", "mediation_agreement", ""),
    ("mediation_agreement", "mediation_performed", ""),
    ("mediation_performed", "close_case", "是"),
    ("mediation_performed", "apply_execution", "否"),
    ("apply_execution", "execution_route", ""),
    ("execution_route", "execution_termination", "常规"),
    ("execution_route", "execution_settlement", "和解"),
    ("execution_termination", "external_collection", "委外"),
    ("execution_settlement", "settlement_agreement", ""),
    ("settlement_agreement", "settlement_performed", ""),
    ("settlement_performed", "close_case", "是"),
    ("settlement_performed", "reapply_execution", "否"),
    ("reapply_execution", "execution_termination", "常规流程"),
]

SAMPLE_PROGRESS = [
    "未起诉",
    "待客户经理递交材料",
    "诉讼资料整理中",
    "诉讼资料已交律所",
    "已网上立案，待正式受理",
    "已立案，诉前调阶段",
    "已正式受理，待开庭",
    "已开庭，待生效立执行",
    "诉讼和解",
    "已判决",
    "已网上申请执行，未有案号",
    "执行和解",
    "执行中",
    "查封中",
    "询价中",
    "拍卖中",
    "已拍卖待回款",
    "已拍卖回款",
    "终结本次执行",
    "已流拍终本",
    "执无可执",
    "另案执行",
    "已暂缓诉讼",
]

DEFAULT_HEADERS = [
    "借据号", "借款人名称", "贷款类型", "业务类型", "贷款金额", "起始日", "贷款到期日",
    "主要担保方式", "抵质押物", "下调为不良时的余额", "本月末余额", "欠息", "本月五级分类",
    "借款人联系地址", "借款人联系电话", "保证人名称", "保证人联系地址", "保证人联系电话",
    "诉讼时效到期日", "案件案号", "开庭日期", "案件受理法院/仲裁委员会",
    "经办法官/仲裁员及联系电话", "已采取的司法保全措施", "第一次查封（冻结）到期日",
    "申请执行到期日", "执行案号", "执行法官及联系电话", "续查封（冻结）申请日",
    "续查封（冻结）到期日", "代理律所、律师及联系电话", "司法进程",
    "本月主要清收措施及结果", "下一步清收计划", "经办机构", "经办人", "是否核销",
    "核销金额", "是否税前扣除", "贷后管理人及联系电话", "现管户部门", "移入时间", "原部门",
]


@contextmanager
def db():
    connection = sqlite3.connect(DB_PATH)
    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA foreign_keys = ON")
    connection.execute("PRAGMA journal_mode = WAL")
    try:
        yield connection
        connection.commit()
    except Exception:
        connection.rollback()
        raise
    finally:
        connection.close()


def ensure_column(conn, table_name, column_name, definition):
    columns = {row["name"] for row in conn.execute(f"PRAGMA table_info({table_name})")}
    if column_name not in columns:
        conn.execute(f"ALTER TABLE {table_name} ADD COLUMN {column_name} {definition}")


def init_db():
    with db() as conn:
        conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS workflow_nodes (
                node_key TEXT PRIMARY KEY,
                node_name TEXT NOT NULL,
                node_type TEXT NOT NULL,
                sort_order INTEGER NOT NULL,
                canvas_x INTEGER NOT NULL,
                canvas_y INTEGER NOT NULL
            );
            CREATE TABLE IF NOT EXISTS users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                employee_no TEXT NOT NULL UNIQUE,
                display_name TEXT NOT NULL,
                password_hash TEXT NOT NULL,
                role_key TEXT NOT NULL CHECK(role_key IN ('branch','yc','asset')),
                is_admin INTEGER NOT NULL DEFAULT 0,
                enabled INTEGER NOT NULL DEFAULT 1,
                created_at TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS workflow_edges (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                from_node_key TEXT NOT NULL,
                to_node_key TEXT NOT NULL,
                decision_label TEXT NOT NULL DEFAULT '',
                UNIQUE(from_node_key, to_node_key, decision_label)
            );
            CREATE TABLE IF NOT EXISTS field_definitions (
                field_code TEXT PRIMARY KEY,
                field_name TEXT NOT NULL,
                ordinal INTEGER NOT NULL
            );
            CREATE TABLE IF NOT EXISTS import_batches (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                file_name TEXT NOT NULL,
                imported_count INTEGER NOT NULL DEFAULT 0,
                imported_by TEXT NOT NULL,
                created_at TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS cases (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                loan_no TEXT NOT NULL UNIQUE,
                borrower_name TEXT NOT NULL,
                loan_amount REAL NOT NULL DEFAULT 0,
                balance REAL NOT NULL DEFAULT 0,
                interest REAL NOT NULL DEFAULT 0,
                guarantee_type TEXT,
                case_no TEXT,
                court_name TEXT,
                agent_info TEXT,
                judicial_progress TEXT,
                institution TEXT,
                handler TEXT,
                writeoff_status TEXT,
                current_node_key TEXT NOT NULL,
                initial_node_key TEXT NOT NULL,
                initial_progress TEXT,
                mapped_initial_node_key TEXT,
                assigned_user_id INTEGER,
                transfer_status TEXT NOT NULL DEFAULT 'pending_receive',
                handover_status TEXT NOT NULL DEFAULT 'pending',
                handed_over_at TEXT,
                import_batch_id INTEGER,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL,
                FOREIGN KEY(import_batch_id) REFERENCES import_batches(id),
                FOREIGN KEY(assigned_user_id) REFERENCES users(id)
            );
            CREATE INDEX IF NOT EXISTS idx_cases_current_node ON cases(current_node_key);
            CREATE INDEX IF NOT EXISTS idx_cases_progress ON cases(judicial_progress);
            CREATE INDEX IF NOT EXISTS idx_cases_borrower ON cases(borrower_name);
            CREATE TABLE IF NOT EXISTS case_field_values (
                case_id INTEGER NOT NULL,
                field_code TEXT NOT NULL,
                field_value TEXT,
                PRIMARY KEY(case_id, field_code),
                FOREIGN KEY(case_id) REFERENCES cases(id) ON DELETE CASCADE,
                FOREIGN KEY(field_code) REFERENCES field_definitions(field_code)
            );
            CREATE TABLE IF NOT EXISTS case_node_states (
                case_id INTEGER NOT NULL,
                node_key TEXT NOT NULL,
                status TEXT NOT NULL,
                first_entered_at TEXT,
                last_updated_at TEXT NOT NULL,
                handled_by TEXT,
                PRIMARY KEY(case_id, node_key),
                FOREIGN KEY(case_id) REFERENCES cases(id) ON DELETE CASCADE
            );
            CREATE TABLE IF NOT EXISTS case_path_events (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                case_id INTEGER NOT NULL,
                event_seq INTEGER NOT NULL,
                from_node_key TEXT NOT NULL,
                to_node_key TEXT NOT NULL,
                decision_label TEXT,
                operator_name TEXT NOT NULL,
                note TEXT,
                occurred_at TEXT NOT NULL,
                UNIQUE(case_id, event_seq),
                FOREIGN KEY(case_id) REFERENCES cases(id) ON DELETE CASCADE
            );
            CREATE TABLE IF NOT EXISTS case_assignment_logs (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                case_id INTEGER NOT NULL,
                from_user_id INTEGER,
                to_user_id INTEGER,
                operator_user_id INTEGER NOT NULL,
                occurred_at TEXT NOT NULL,
                note TEXT,
                FOREIGN KEY(case_id) REFERENCES cases(id) ON DELETE CASCADE
            );
            CREATE TABLE IF NOT EXISTS case_change_logs (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                case_id INTEGER NOT NULL,
                field_code TEXT,
                field_name TEXT NOT NULL,
                old_value TEXT,
                new_value TEXT,
                operator_user_id INTEGER NOT NULL,
                operator_name TEXT NOT NULL,
                occurred_at TEXT NOT NULL,
                FOREIGN KEY(case_id) REFERENCES cases(id) ON DELETE CASCADE
            );
            CREATE TABLE IF NOT EXISTS case_payment_plans (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                case_id INTEGER NOT NULL,
                agreement_type TEXT NOT NULL CHECK(agreement_type IN ('mediation','settlement')),
                first_due_date TEXT NOT NULL,
                interval_value INTEGER NOT NULL,
                interval_unit TEXT NOT NULL CHECK(interval_unit IN ('day','month','quarter')),
                installment_amount REAL NOT NULL,
                active INTEGER NOT NULL DEFAULT 1,
                created_by INTEGER NOT NULL,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL,
                FOREIGN KEY(case_id) REFERENCES cases(id) ON DELETE CASCADE
            );
            CREATE INDEX IF NOT EXISTS idx_payment_plans_case ON case_payment_plans(case_id,active);
            CREATE TABLE IF NOT EXISTS schema_migrations (
                migration_key TEXT PRIMARY KEY,
                applied_at TEXT NOT NULL
            );
            CREATE TRIGGER IF NOT EXISTS prevent_path_event_update
            BEFORE UPDATE ON case_path_events
            BEGIN
                SELECT RAISE(ABORT, '路径事件只允许追加，不允许修改');
            END;
            CREATE TRIGGER IF NOT EXISTS prevent_path_event_delete
            BEFORE DELETE ON case_path_events
            BEGIN
                SELECT RAISE(ABORT, '路径事件只允许追加，不允许删除');
            END;
            """
        )
        ensure_column(conn, "users", "is_admin", "INTEGER NOT NULL DEFAULT 0")
        ensure_column(conn, "cases", "mapped_initial_node_key", "TEXT")
        ensure_column(conn, "cases", "assigned_user_id", "INTEGER")
        ensure_column(conn, "cases", "transfer_status", "TEXT NOT NULL DEFAULT 'pending_receive'")
        ensure_column(conn, "cases", "handover_status", "TEXT NOT NULL DEFAULT 'pending'")
        ensure_column(conn, "cases", "handed_over_at", "TEXT")
        conn.executemany(
            """INSERT INTO workflow_nodes
               (node_key,node_name,node_type,sort_order,canvas_x,canvas_y)
               VALUES(?,?,?,?,?,?)
               ON CONFLICT(node_key) DO UPDATE SET
               node_name=excluded.node_name,node_type=excluded.node_type,
               sort_order=excluded.sort_order,canvas_x=excluded.canvas_x,canvas_y=excluded.canvas_y""",
            WORKFLOW_NODES,
        )
        default_users = [
            ("BR001", "支行经办员", "branch", 0),
            ("YC001", "羊城支行管理员", "yc", 1),
            ("YC101", "贷后经理张敏", "yc", 0),
            ("YC102", "贷后经理李强", "yc", 0),
            ("AB001", "资产保全查看员", "asset", 0),
        ]
        now = datetime.now().isoformat(timespec="seconds")
        for employee_no, display_name, role_key, is_admin in default_users:
            conn.execute(
                """INSERT INTO users(employee_no,display_name,password_hash,role_key,is_admin,created_at)
                   VALUES(?,?,?,?,?,?) ON CONFLICT(employee_no) DO UPDATE SET
                   display_name=excluded.display_name,is_admin=excluded.is_admin""",
                (employee_no, display_name, generate_password_hash("123456"), role_key, is_admin, now),
            )
        conn.execute("DELETE FROM workflow_edges")
        conn.executemany(
            "INSERT INTO workflow_edges(from_node_key,to_node_key,decision_label) VALUES(?,?,?)",
            WORKFLOW_EDGES,
        )
        conn.execute(
            """UPDATE cases
               SET transfer_status='received',handover_status='confirmed',
                   handed_over_at=COALESCE(
                     handed_over_at,
                     (SELECT MIN(e.occurred_at) FROM case_path_events e WHERE e.case_id=cases.id),
                     updated_at
                   )
               WHERE transfer_status='pending_receive'
                 AND current_node_key NOT IN ('receive','archive_handover')
                 AND EXISTS(SELECT 1 FROM case_path_events e WHERE e.case_id=cases.id)"""
        )
        conn.executemany(
            """INSERT INTO case_node_states(case_id,node_key,status,last_updated_at)
               SELECT c.id,?,'unprocessed',? FROM cases c
               WHERE NOT EXISTS(
                 SELECT 1 FROM case_node_states s WHERE s.case_id=c.id AND s.node_key=?
               )""",
            [(node_key, now, node_key) for node_key, *_ in WORKFLOW_NODES],
        )
        migration_key = "20260731_assignment_handover_v1"
        if not conn.execute(
            "SELECT 1 FROM schema_migrations WHERE migration_key=?", (migration_key,)
        ).fetchone():
            manager_ids = [
                row["id"]
                for row in conn.execute(
                    "SELECT id FROM users WHERE employee_no IN ('YC101','YC102') ORDER BY employee_no"
                )
            ]
            untouched = conn.execute(
                """SELECT id,initial_node_key,loan_no FROM cases c
                   WHERE NOT EXISTS(
                     SELECT 1 FROM case_path_events e WHERE e.case_id=c.id
                   )"""
            ).fetchall()
            for index, item in enumerate(untouched):
                assigned_id = manager_ids[index % len(manager_ids)] if manager_ids else None
                conn.execute(
                    """UPDATE cases SET mapped_initial_node_key=?,current_node_key='archive_handover',
                       initial_node_key='archive_handover',assigned_user_id=?,
                       transfer_status='received',handover_status='pending',updated_at=?
                       WHERE id=?""",
                    (item["initial_node_key"], assigned_id, now, item["id"]),
                )
                conn.execute(
                    """UPDATE case_node_states SET status='unprocessed',
                       first_entered_at=NULL,last_updated_at=? WHERE case_id=?""",
                    (now, item["id"]),
                )
                conn.execute(
                    """UPDATE case_node_states SET status='processing',first_entered_at=?,
                       last_updated_at=? WHERE case_id=? AND node_key='archive_handover'""",
                    (now, now, item["id"]),
                )
            conn.execute(
                "INSERT INTO schema_migrations(migration_key,applied_at) VALUES(?,?)",
                (migration_key, now),
            )
        pending_cases = conn.execute(
            "SELECT id,judicial_progress FROM cases WHERE handover_status='pending'"
        ).fetchall()
        conn.executemany(
            "UPDATE cases SET mapped_initial_node_key=? WHERE id=?",
            [
                (initial_node_for_progress(item["judicial_progress"]), item["id"])
                for item in pending_cases
            ],
        )


def text_value(value):
    if value is None:
        return ""
    if isinstance(value, (date, datetime)):
        return value.isoformat()
    return str(value).strip()


def number_value(value):
    if value in (None, "", "-"):
        return 0.0
    if isinstance(value, (int, float)):
        return float(value)
    try:
        return float(str(value).replace(",", "").strip())
    except ValueError:
        return 0.0


def initial_node_for_progress(progress):
    value = text_value(progress)
    if not value or value == "未起诉":
        return "collection"

    # Confirmed business mapping rules take precedence over fuzzy fallbacks.
    if any(
        phrase in value
        for phrase in ("待客户经理递交材料", "诉讼资料整理中", "诉讼资料已交律所")
    ):
        return "legal_initiation"
    if "已网上立案" in value and any(phrase in value for phrase in ("待受理", "待正式受理")):
        return "materials_submitted"
    if "已立案" in value and any(phrase in value for phrase in ("诉前调阶段", "待开庭")):
        return "filing"
    if "已开庭" in value and "诉讼和解" in value:
        return "litigation_mediation"
    if "已开庭" in value and "已判决" in value:
        return "judgement_result"
    if "已网上申请执行" in value and "未有案号" in value:
        return "apply_execution"
    if "执行和解" in value:
        return "execution_settlement"
    if "终结本次执行" in value:
        return "execution_termination"
    if "执行中" in value:
        return "apply_execution"

    if "已起诉未进入执行阶段" in value:
        return "filing"
    if any(word in value for word in ("待客户经理", "资料整理")):
        return "legal_initiation"
    if "资料已交" in value:
        return "legal_initiation"
    if "网上立案" in value:
        return "materials_submitted"
    if any(word in value for word in ("已立案", "正式受理", "待开庭")):
        return "filing"
    if "已起诉" in value and "执行中" not in value:
        return "filing"
    if any(word in value for word in ("诉前调", "诉讼和解")):
        return "litigation_mediation"
    if any(word in value for word in ("已判决", "开庭", "待生效")):
        return "judgement_result"
    if any(word in value for word in ("申请执行", "未有案号")):
        return "apply_execution"
    if any(word in value for word in ("终本", "终结本次执行", "执无可执")):
        return "execution_termination"
    if any(word in value for word in ("查封", "询价", "拍卖", "另案执行")):
        return "execution_route"
    if "暂缓诉讼" in value:
        return "collection"
    return "judicial_classification"


def read_sheet2(path):
    workbook = load_workbook(path, read_only=True, data_only=True)
    sheet = workbook.worksheets[1] if len(workbook.worksheets) >= 2 else workbook.worksheets[0]
    header_row = None
    headers = []
    for row_number in range(1, min(sheet.max_row, 30) + 1):
        candidate = [text_value(cell.value) for cell in sheet[row_number]]
        if "借据号" in candidate and "司法进程" in candidate:
            header_row = row_number
            headers = candidate
            break
    if header_row is None:
        workbook.close()
        raise ValueError("未找到同时包含“借据号”和“司法进程”的表头行")
    records = []
    empty_streak = 0
    for row in sheet.iter_rows(min_row=header_row + 1, max_col=len(headers), values_only=True):
        values = [text_value(value) for value in row]
        if not values[0] and not values[1]:
            empty_streak += 1
            if empty_streak >= 500 and records:
                break
            continue
        empty_streak = 0
        records.append(dict(zip(headers, values)))
    workbook.close()
    return headers, records


def excel_column(index):
    value = ""
    number = index
    while number:
        number, remainder = divmod(number - 1, 26)
        value = chr(65 + remainder) + value
    return value


def insert_case(conn, record, headers, batch_id, loan_no_override=None):
    now = datetime.now().isoformat(timespec="seconds")
    loan_no = loan_no_override or text_value(record.get("借据号"))
    if not loan_no:
        raise ValueError("借据号不能为空")
    borrower = text_value(record.get("借款人名称")) or "未命名客户"
    progress = text_value(record.get("司法进程")) or "未起诉"
    mapped_initial_node = initial_node_for_progress(progress)
    initial_node = "receive"
    is_new = not conn.execute("SELECT 1 FROM cases WHERE loan_no=?", (loan_no,)).fetchone()
    values = (
        loan_no,
        borrower,
        number_value(record.get("贷款金额")),
        number_value(record.get("本月末余额")),
        number_value(record.get("欠息")),
        text_value(record.get("主要担保方式")),
        text_value(record.get("案件案号")),
        text_value(record.get("案件受理法院/仲裁委员会")),
        text_value(record.get("代理律所、律师及联系电话")),
        progress,
        text_value(record.get("经办机构")),
        text_value(record.get("经办人")),
        text_value(record.get("是否核销")),
        initial_node,
        initial_node,
        progress,
        mapped_initial_node,
        None,
        "pending_receive",
        "pending",
        batch_id,
        now,
        now,
    )
    cursor = conn.execute(
        """INSERT INTO cases(
           loan_no,borrower_name,loan_amount,balance,interest,guarantee_type,
           case_no,court_name,agent_info,judicial_progress,institution,handler,
           writeoff_status,current_node_key,initial_node_key,initial_progress,
           mapped_initial_node_key,assigned_user_id,transfer_status,handover_status,
           import_batch_id,created_at,updated_at)
           VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
           ON CONFLICT(loan_no) DO UPDATE SET
           borrower_name=excluded.borrower_name,loan_amount=excluded.loan_amount,
           balance=excluded.balance,interest=excluded.interest,
           guarantee_type=excluded.guarantee_type,case_no=excluded.case_no,
           court_name=excluded.court_name,agent_info=excluded.agent_info,
           judicial_progress=excluded.judicial_progress,institution=excluded.institution,
           handler=excluded.handler,writeoff_status=excluded.writeoff_status,
           mapped_initial_node_key=CASE WHEN cases.handover_status='pending'
             THEN excluded.mapped_initial_node_key ELSE cases.mapped_initial_node_key END,
           initial_progress=excluded.initial_progress,
           import_batch_id=excluded.import_batch_id,updated_at=excluded.updated_at""",
        values,
    )
    case_row = conn.execute("SELECT id,current_node_key FROM cases WHERE loan_no=?", (loan_no,)).fetchone()
    case_id = case_row["id"]
    for index, header in enumerate(headers, 1):
        code = excel_column(index)
        conn.execute(
            """INSERT INTO field_definitions(field_code,field_name,ordinal)
               VALUES(?,?,?) ON CONFLICT(field_code) DO UPDATE SET
               field_name=excluded.field_name,ordinal=excluded.ordinal""",
            (code, header or f"未命名字段{code}", index),
        )
        conn.execute(
            """INSERT INTO case_field_values(case_id,field_code,field_value)
               VALUES(?,?,?) ON CONFLICT(case_id,field_code) DO UPDATE SET
               field_value=excluded.field_value""",
            (case_id, code, text_value(record.get(header))),
        )
    if is_new:
        conn.executemany(
            """INSERT INTO case_node_states(
               case_id,node_key,status,first_entered_at,last_updated_at)
               VALUES(?,?,?,?,?)""",
            [
                (
                    case_id,
                    node_key,
                    "processing" if node_key == initial_node else "unprocessed",
                    now if node_key == initial_node else None,
                    now,
                )
                for node_key, *_ in WORKFLOW_NODES
            ],
        )
    return cursor.rowcount


def seed_samples():
    with db() as conn:
        if conn.execute("SELECT COUNT(*) FROM cases").fetchone()[0]:
            return
        headers = DEFAULT_HEADERS
        base = {header: "" for header in headers}
        now = datetime.now().isoformat(timespec="seconds")
        cursor = conn.execute(
            "INSERT INTO import_batches(file_name,imported_count,imported_by,created_at) VALUES(?,?,?,?)",
            ("系统虚拟样例", 100, "系统初始化", now),
        )
        random.seed(20260730)
        institutions = ["越秀支行", "天河支行", "海珠支行", "荔湾支行", "白云支行", "番禺支行"]
        for index in range(1, 101):
            record = dict(base)
            progress = SAMPLE_PROGRESS[(index - 1) % len(SAMPLE_PROGRESS)]
            record["借据号"] = f"YC-SAMPLE-{index:04d}"
            record["借款人名称"] = f"样例客户{index:03d}"
            record["贷款金额"] = str(random.randint(30, 900) * 10000)
            record["本月末余额"] = str(random.randint(10, 700) * 10000)
            record["欠息"] = str(random.randint(1, 80) * 1000)
            record["司法进程"] = progress
            record["经办机构"] = institutions[(index - 1) % len(institutions)]
            record["经办人"] = f"经办人{(index - 1) % 12 + 1:02d}"
            record["案件受理法院/仲裁委员会"] = "广州仲裁委员会" if index % 4 == 0 else "广州市中级人民法院"
            record["代理律所、律师及联系电话"] = "粤城律师事务所" if index % 3 == 0 else "自行诉讼"
            record["是否核销"] = "是" if index % 10 == 0 else "否"
            insert_case(conn, record, headers, cursor.lastrowid)


def case_type(row):
    return "仲裁案件" if "仲裁" in (row["court_name"] or "") else "诉讼案件"


def representation_type(row):
    agent = (row["agent_info"] or "").strip()
    return "委外律所" if agent and agent not in ("无", "自行诉讼", "-") else "自行诉讼"


def serialize_case(row):
    item = dict(row)
    item["legal_type"] = case_type(item)
    item["representation_type"] = representation_type(item)
    return item


ROLE_NAMES = {"branch": "支行", "yc": "羊城支行", "asset": "资产保全部"}


def current_user():
    employee_no = session.get("employee_no")
    if not employee_no:
        return None
    with db() as conn:
        return conn.execute(
            """SELECT id,employee_no,display_name,role_key,is_admin
               FROM users WHERE employee_no=? AND enabled=1""",
            (employee_no,),
        ).fetchone()


def public_user(user):
    role_name = ROLE_NAMES[user["role_key"]]
    if user["role_key"] == "yc":
        role_name = "羊城支行管理员" if user["is_admin"] else "贷后管理人"
    return {
        "id": user["id"],
        "employee_no": user["employee_no"],
        "display_name": user["display_name"],
        "role_key": user["role_key"],
        "role_name": role_name,
        "is_admin": bool(user["is_admin"]),
    }


def case_scope(user, alias="c"):
    if user and user["role_key"] == "yc" and not user["is_admin"]:
        return f"{alias}.assigned_user_id=?", [user["id"]]
    return "", []


def case_accessible(conn, case_id, user):
    clause, params = case_scope(user)
    where = f" AND {clause}" if clause else ""
    return conn.execute(
        f"SELECT 1 FROM cases c WHERE c.id=?{where}", [case_id, *params]
    ).fetchone()


def roles_required(*roles):
    def decorator(function):
        @wraps(function)
        def wrapped(*args, **kwargs):
            user = current_user()
            if not user:
                return jsonify(error="请先登录"), 401
            if roles and user["role_key"] not in roles:
                return jsonify(error="当前角色无权执行此操作"), 403
            return function(*args, **kwargs)

        return wrapped

    return decorator


@app.before_request
def require_api_login():
    if request.path.startswith("/api/") and not request.path.startswith("/api/auth/"):
        if not session.get("employee_no"):
            return jsonify(error="登录已失效，请重新登录"), 401


@app.post("/api/auth/login")
def login():
    payload = request.get_json(silent=True) or {}
    employee_no = text_value(payload.get("employee_no")).upper()
    password = text_value(payload.get("password"))
    role_key = text_value(payload.get("role_key"))
    with db() as conn:
        user = conn.execute(
            "SELECT * FROM users WHERE employee_no=? AND enabled=1", (employee_no,)
        ).fetchone()
    if not user or not check_password_hash(user["password_hash"], password):
        return jsonify(error="工号或密码错误"), 401
    if user["role_key"] != role_key:
        return jsonify(error="所选身份与工号所属角色不一致"), 403
    session.clear()
    session["employee_no"] = user["employee_no"]
    session.permanent = True
    return jsonify(ok=True, user=public_user(user))


@app.post("/api/auth/logout")
def logout():
    session.clear()
    return jsonify(ok=True)


@app.get("/api/auth/me")
def me():
    user = current_user()
    if not user:
        return jsonify(authenticated=False)
    return jsonify(authenticated=True, user=public_user(user))


@app.get("/")
def index():
    return send_from_directory(BASE_DIR, "index.html")


@app.get("/api/import-template")
@roles_required("branch")
def import_template():
    template = BASE_DIR / "上传模版.xlsx"
    if not template.exists():
        return jsonify(error="上传模板文件不存在"), 404
    return send_from_directory(BASE_DIR, template.name, as_attachment=True, download_name="不良贷款台账上传模板.xlsx")


@app.get("/api/bootstrap")
def bootstrap():
    user = current_user()
    scope, scope_params = case_scope(user)
    where = f" WHERE {scope}" if scope else ""
    with db() as conn:
        nodes = [dict(row) for row in conn.execute("SELECT * FROM workflow_nodes ORDER BY sort_order")]
        edges = [dict(row) for row in conn.execute("SELECT * FROM workflow_edges ORDER BY id")]
        totals = dict(
            conn.execute(
                f"""SELECT COUNT(*) case_count,COALESCE(SUM(balance),0) balance,
                   COALESCE(SUM(interest),0) interest,
                   COUNT(DISTINCT current_node_key) active_nodes FROM cases c{where}""",
                scope_params,
            ).fetchone()
        )
        node_counts = {
            row["current_node_key"]: row["count"]
            for row in conn.execute(
                f"SELECT current_node_key,COUNT(*) count FROM cases c{where} GROUP BY current_node_key",
                scope_params,
            )
        }
        latest_batch = conn.execute("SELECT * FROM import_batches ORDER BY id DESC LIMIT 1").fetchone()
        return jsonify(
            nodes=nodes,
            edges=edges,
            totals=totals,
            node_counts=node_counts,
            latest_batch=dict(latest_batch) if latest_batch else None,
        )


@app.get("/api/cases")
def list_cases():
    user = current_user()
    keyword = request.args.get("keyword", "").strip()
    node = request.args.get("node", "").strip()
    progress = request.args.get("progress", "").strip()
    page = max(int(request.args.get("page", 1)), 1)
    page_size = min(max(int(request.args.get("page_size", 30)), 1), 200)
    clauses, params = [], []
    scope, scope_params = case_scope(user)
    if scope:
        clauses.append(scope)
        params.extend(scope_params)
    if keyword:
        clauses.append("(loan_no LIKE ? OR borrower_name LIKE ? OR institution LIKE ? OR handler LIKE ?)")
        params.extend([f"%{keyword}%"] * 4)
    if node:
        clauses.append("current_node_key=?")
        params.append(node)
    if progress:
        clauses.append("judicial_progress=?")
        params.append(progress)
    where = " WHERE " + " AND ".join(clauses) if clauses else ""
    with db() as conn:
        total = conn.execute(f"SELECT COUNT(*) FROM cases c{where}", params).fetchone()[0]
        rows = conn.execute(
            f"""SELECT c.*,u.display_name assigned_manager_name,u.employee_no assigned_employee_no
                FROM cases c LEFT JOIN users u ON u.id=c.assigned_user_id{where}
                ORDER BY c.updated_at DESC,c.id DESC LIMIT ? OFFSET ?""",
            [*params, page_size, (page - 1) * page_size],
        ).fetchall()
        progress_options = [
            row[0]
            for row in conn.execute(
                f"SELECT DISTINCT judicial_progress FROM cases c{where} ORDER BY judicial_progress",
                params,
            )
        ]
    return jsonify(items=[serialize_case(row) for row in rows], total=total, page=page, progress_options=progress_options)


@app.get("/api/cases/<int:case_id>")
def case_detail(case_id):
    user = current_user()
    with db() as conn:
        if not case_accessible(conn, case_id, user):
            return jsonify(error="案件不存在或无权查看"), 404
        row = conn.execute(
            """SELECT c.*,u.display_name assigned_manager_name,u.employee_no assigned_employee_no
               FROM cases c LEFT JOIN users u ON u.id=c.assigned_user_id WHERE c.id=?""",
            (case_id,),
        ).fetchone()
        if not row:
            return jsonify(error="案件不存在"), 404
        fields = [
            dict(item)
            for item in conn.execute(
                """SELECT d.field_code,d.field_name,v.field_value
                   FROM field_definitions d LEFT JOIN case_field_values v
                   ON v.field_code=d.field_code AND v.case_id=?
                   ORDER BY d.ordinal""",
                (case_id,),
            )
        ]
        states = [
            dict(item)
            for item in conn.execute(
                """SELECT s.*,n.node_name FROM case_node_states s
                   JOIN workflow_nodes n ON n.node_key=s.node_key
                   WHERE s.case_id=? ORDER BY n.sort_order""",
                (case_id,),
            )
        ]
        events = [
            dict(item)
            for item in conn.execute(
                """SELECT e.*,f.node_name from_name,t.node_name to_name
                   FROM case_path_events e
                   JOIN workflow_nodes f ON f.node_key=e.from_node_key
                   JOIN workflow_nodes t ON t.node_key=e.to_node_key
                   WHERE e.case_id=? ORDER BY e.event_seq""",
                (case_id,),
            )
        ]
        next_nodes = [
            dict(item)
            for item in conn.execute(
                """SELECT e.to_node_key,e.decision_label,n.node_name,n.node_type
                   FROM workflow_edges e JOIN workflow_nodes n ON n.node_key=e.to_node_key
                   WHERE e.from_node_key=? ORDER BY e.id""",
                (row["current_node_key"],),
            )
        ]
        if row["current_node_key"] == "archive_handover" and row["handover_status"] != "confirmed":
            next_nodes = []
        plans = [
            dict(item)
            for item in conn.execute(
                """SELECT * FROM case_payment_plans WHERE case_id=?
                   ORDER BY active DESC,id DESC""",
                (case_id,),
            )
        ]
        changes = [
            dict(item)
            for item in conn.execute(
                """SELECT * FROM case_change_logs WHERE case_id=?
                   ORDER BY id DESC LIMIT 100""",
                (case_id,),
            )
        ]
        assignments = [
            dict(item)
            for item in conn.execute(
                """SELECT l.*,f.display_name from_name,t.display_name to_name,
                          o.display_name operator_name
                   FROM case_assignment_logs l
                   LEFT JOIN users f ON f.id=l.from_user_id
                   LEFT JOIN users t ON t.id=l.to_user_id
                   JOIN users o ON o.id=l.operator_user_id
                   WHERE l.case_id=? ORDER BY l.id DESC""",
                (case_id,),
            )
        ]
    return jsonify(
        case=serialize_case(row),
        fields=fields,
        states=states,
        events=events,
        next_nodes=next_nodes,
        plans=plans,
        changes=changes,
        assignments=assignments,
        can_edit=bool(user["role_key"] == "yc" and user["is_admin"]),
    )


@app.get("/api/yc/managers")
@roles_required("yc")
def yc_managers():
    user = current_user()
    if not user["is_admin"]:
        return jsonify(error="仅羊城支行管理员可查看人员列表"), 403
    with db() as conn:
        rows = conn.execute(
            """SELECT u.id,u.employee_no,u.display_name,COUNT(c.id) assigned_count
               FROM users u LEFT JOIN cases c ON c.assigned_user_id=u.id
               WHERE u.role_key='yc' AND u.is_admin=0 AND u.enabled=1
               GROUP BY u.id ORDER BY u.employee_no"""
        ).fetchall()
    return jsonify(items=[dict(row) for row in rows])


@app.get("/api/yc/intake")
@roles_required("yc")
def yc_intake():
    user = current_user()
    if not user["is_admin"]:
        return jsonify(error="仅羊城支行管理员可查看移交名单"), 403
    with db() as conn:
        rows = conn.execute(
            """SELECT c.*,u.display_name assigned_manager_name,u.employee_no assigned_employee_no
               FROM cases c LEFT JOIN users u ON u.id=c.assigned_user_id
               ORDER BY CASE c.transfer_status WHEN 'pending_receive' THEN 0 ELSE 1 END,
                        c.updated_at DESC,c.id DESC"""
        ).fetchall()
    return jsonify(items=[serialize_case(row) for row in rows])


@app.post("/api/yc/receive")
@roles_required("yc")
def receive_cases():
    user = current_user()
    if not user["is_admin"]:
        return jsonify(error="仅羊城支行管理员可接收移交名单"), 403
    payload = request.get_json(silent=True) or {}
    case_ids = payload.get("case_ids") or []
    completed, errors = 0, []
    with db() as conn:
        for case_id in case_ids:
            try:
                item = conn.execute("SELECT * FROM cases WHERE id=?", (int(case_id),)).fetchone()
                if not item:
                    raise ValueError("案件不存在")
                if item["transfer_status"] == "received":
                    continue
                now = datetime.now().isoformat(timespec="seconds")
                if item["current_node_key"] == "receive":
                    transition_case(
                        conn,
                        item["id"],
                        "archive_handover",
                        user["display_name"],
                        "确认接收支行移交名单",
                    )
                    handover_status = "pending"
                elif conn.execute(
                    "SELECT 1 FROM case_path_events WHERE case_id=? LIMIT 1", (item["id"],)
                ).fetchone():
                    handover_status = "confirmed"
                else:
                    raise ValueError("案件当前节点与移交状态不一致，请联系管理员核查")
                conn.execute(
                    """UPDATE cases SET transfer_status='received',handover_status=?,
                       handed_over_at=CASE WHEN ?='confirmed'
                         THEN COALESCE(handed_over_at,updated_at) ELSE handed_over_at END,
                       updated_at=? WHERE id=?""",
                    (handover_status, handover_status, now, item["id"]),
                )
                completed += 1
            except (ValueError, TypeError) as error:
                errors.append({"case_id": case_id, "error": str(error)})
    return jsonify(ok=not errors, completed=completed, errors=errors)


@app.post("/api/yc/assign")
@roles_required("yc")
def assign_cases():
    user = current_user()
    if not user["is_admin"]:
        return jsonify(error="仅羊城支行管理员可分配案件"), 403
    payload = request.get_json(silent=True) or {}
    case_ids = payload.get("case_ids") or []
    manager_id = payload.get("manager_id")
    note = text_value(payload.get("note"))
    with db() as conn:
        manager = conn.execute(
            """SELECT * FROM users WHERE id=? AND role_key='yc'
               AND is_admin=0 AND enabled=1""",
            (manager_id,),
        ).fetchone()
        if not manager:
            return jsonify(error="请选择有效的贷后管理人"), 400
        completed, auto_received, errors = 0, 0, []
        now = datetime.now().isoformat(timespec="seconds")
        for case_id in case_ids:
            item = conn.execute("SELECT * FROM cases WHERE id=?", (case_id,)).fetchone()
            if not item:
                errors.append({"case_id": case_id, "error": "案件不存在"})
                continue
            if item["transfer_status"] != "received":
                try:
                    if item["current_node_key"] == "receive":
                        transition_case(
                            conn,
                            item["id"],
                            "archive_handover",
                            user["display_name"],
                            "分配贷后管理人时自动接收支行移交名单",
                        )
                        handover_status = "pending"
                    elif conn.execute(
                        "SELECT 1 FROM case_path_events WHERE case_id=? LIMIT 1",
                        (item["id"],),
                    ).fetchone():
                        handover_status = "confirmed"
                    else:
                        raise ValueError("案件当前节点与移交状态不一致，请联系管理员核查")
                    conn.execute(
                        """UPDATE cases SET transfer_status='received',
                           handover_status=?,handed_over_at=CASE WHEN ?='confirmed'
                             THEN COALESCE(handed_over_at,updated_at) ELSE handed_over_at END,
                           updated_at=? WHERE id=?""",
                        (handover_status, handover_status, now, item["id"]),
                    )
                    auto_received += 1
                    item = conn.execute("SELECT * FROM cases WHERE id=?", (case_id,)).fetchone()
                except ValueError as error:
                    errors.append({"case_id": case_id, "error": str(error)})
                    continue
            conn.execute(
                "UPDATE cases SET assigned_user_id=?,updated_at=? WHERE id=?",
                (manager["id"], now, item["id"]),
            )
            conn.execute(
                """INSERT INTO case_assignment_logs(
                   case_id,from_user_id,to_user_id,operator_user_id,occurred_at,note)
                   VALUES(?,?,?,?,?,?)""",
                (item["id"], item["assigned_user_id"], manager["id"], user["id"], now, note),
            )
            completed += 1
    return jsonify(
        ok=not errors,
        completed=completed,
        auto_received=auto_received,
        errors=errors,
    )


@app.post("/api/cases/<int:case_id>/confirm-handover")
@roles_required("yc")
def confirm_handover(case_id):
    user = current_user()
    with db() as conn:
        if not case_accessible(conn, case_id, user):
            return jsonify(error="案件不存在或未分配给当前贷后管理人"), 404
        item = conn.execute("SELECT * FROM cases WHERE id=?", (case_id,)).fetchone()
        if not item["assigned_user_id"]:
            return jsonify(error="案件尚未分配贷后管理人"), 400
        if item["current_node_key"] != "archive_handover" or item["handover_status"] == "confirmed":
            return jsonify(error="案件不在待档案交接状态"), 400
        target = initial_node_for_progress(item["judicial_progress"])
        now = datetime.now().isoformat(timespec="seconds")
        sequence = conn.execute(
            "SELECT COALESCE(MAX(event_seq),0)+1 FROM case_path_events WHERE case_id=?",
            (case_id,),
        ).fetchone()[0]
        conn.execute(
            """UPDATE case_node_states SET status='completed',last_updated_at=?,handled_by=?
               WHERE case_id=? AND node_key='archive_handover'""",
            (now, user["display_name"], case_id),
        )
        conn.execute(
            """UPDATE case_node_states SET status='processing',first_entered_at=?,
               last_updated_at=?,handled_by=? WHERE case_id=? AND node_key=?""",
            (now, now, user["display_name"], case_id, target),
        )
        conn.execute(
            """INSERT INTO case_path_events(
               case_id,event_seq,from_node_key,to_node_key,decision_label,
               operator_name,note,occurred_at) VALUES(?,?,?,?,?,?,?,?)""",
            (
                case_id,
                sequence,
                "archive_handover",
                target,
                "按司法进程初始化",
                user["display_name"],
                f"确认档案交接；司法进程：{item['judicial_progress']}",
                now,
            ),
        )
        conn.execute(
            """UPDATE cases SET current_node_key=?,initial_node_key=?,
               mapped_initial_node_key=?,handover_status='confirmed',
               handed_over_at=?,updated_at=? WHERE id=?""",
            (target, target, target, now, now, case_id),
        )
    return jsonify(ok=True, initial_node_key=target)


CASE_COLUMN_BY_FIELD = {
    "借据号": "loan_no",
    "借款人名称": "borrower_name",
    "贷款金额": "loan_amount",
    "本月末余额": "balance",
    "欠息": "interest",
    "主要担保方式": "guarantee_type",
    "案件案号": "case_no",
    "案件受理法院/仲裁委员会": "court_name",
    "代理律所、律师及联系电话": "agent_info",
    "司法进程": "judicial_progress",
    "经办机构": "institution",
    "经办人": "handler",
    "是否核销": "writeoff_status",
}
NUMERIC_CASE_COLUMNS = {"loan_amount", "balance", "interest"}


@app.put("/api/cases/<int:case_id>/fields")
@roles_required("yc")
def update_case_fields(case_id):
    user = current_user()
    if not user["is_admin"]:
        return jsonify(error="仅羊城支行管理员可修改台账信息"), 403
    payload = request.get_json(silent=True) or {}
    values = payload.get("fields") or {}
    if not isinstance(values, dict):
        return jsonify(error="字段格式不正确"), 400
    now = datetime.now().isoformat(timespec="seconds")
    changed = 0
    with db() as conn:
        if not case_accessible(conn, case_id, user):
            return jsonify(error="案件不存在"), 404
        definitions = {
            row["field_code"]: row
            for row in conn.execute("SELECT * FROM field_definitions")
        }
        for field_code, new_value in values.items():
            definition = definitions.get(field_code)
            if not definition:
                continue
            new_text = text_value(new_value)
            old_row = conn.execute(
                "SELECT field_value FROM case_field_values WHERE case_id=? AND field_code=?",
                (case_id, field_code),
            ).fetchone()
            old_text = old_row["field_value"] if old_row else ""
            if (old_text or "") == new_text:
                continue
            conn.execute(
                """INSERT INTO case_field_values(case_id,field_code,field_value)
                   VALUES(?,?,?) ON CONFLICT(case_id,field_code) DO UPDATE SET
                   field_value=excluded.field_value""",
                (case_id, field_code, new_text),
            )
            column = CASE_COLUMN_BY_FIELD.get(definition["field_name"])
            if column:
                normalized = number_value(new_text) if column in NUMERIC_CASE_COLUMNS else new_text
                conn.execute(f"UPDATE cases SET {column}=?,updated_at=? WHERE id=?", (normalized, now, case_id))
            conn.execute(
                """INSERT INTO case_change_logs(
                   case_id,field_code,field_name,old_value,new_value,
                   operator_user_id,operator_name,occurred_at)
                   VALUES(?,?,?,?,?,?,?,?)""",
                (
                    case_id,
                    field_code,
                    definition["field_name"],
                    old_text,
                    new_text,
                    user["id"],
                    user["display_name"],
                    now,
                ),
            )
            changed += 1
        progress = conn.execute(
            "SELECT judicial_progress,handover_status FROM cases WHERE id=?", (case_id,)
        ).fetchone()
        if progress["handover_status"] == "pending":
            conn.execute(
                "UPDATE cases SET mapped_initial_node_key=? WHERE id=?",
                (initial_node_for_progress(progress["judicial_progress"]), case_id),
            )
    return jsonify(ok=True, changed=changed)


def add_period(value, interval_value, interval_unit):
    if interval_unit == "day":
        return value + timedelta(days=interval_value)
    months = interval_value * (3 if interval_unit == "quarter" else 1)
    month_index = value.month - 1 + months
    year = value.year + month_index // 12
    month = month_index % 12 + 1
    day = min(value.day, calendar.monthrange(year, month)[1])
    return date(year, month, day)


def next_due_date(plan):
    due = date.fromisoformat(plan["first_due_date"])
    today = date.today()
    while due < today:
        due = add_period(due, int(plan["interval_value"]), plan["interval_unit"])
    return due


@app.get("/api/reminders")
@roles_required("yc")
def reminders():
    user = current_user()
    scope, params = case_scope(user)
    where = f" AND {scope}" if scope else ""
    with db() as conn:
        rows = conn.execute(
            f"""SELECT p.*,c.borrower_name,c.loan_no,c.assigned_user_id
                FROM case_payment_plans p JOIN cases c ON c.id=p.case_id
                WHERE p.active=1{where}""",
            params,
        ).fetchall()
    items = []
    for row in rows:
        due = next_due_date(row)
        items.append(
            {
                **dict(row),
                "next_due_date": due.isoformat(),
                "days_left": (due - date.today()).days,
            }
        )
    return jsonify(items=sorted(items, key=lambda item: (item["days_left"], item["borrower_name"])))


def transition_case(conn, case_id, to_node, operator, note):
    item = conn.execute("SELECT * FROM cases WHERE id=?", (case_id,)).fetchone()
    if not item:
        raise ValueError("案件不存在")
    if item["current_node_key"] not in ("receive", "archive_handover") and item["handover_status"] != "confirmed":
        raise ValueError("请先完成档案交接确认")
    edge = conn.execute(
        """SELECT * FROM workflow_edges
           WHERE from_node_key=? AND to_node_key=?""",
        (item["current_node_key"], to_node),
    ).fetchone()
    if not edge:
        raise ValueError("目标节点不是当前节点允许的下一步")
    now = datetime.now().isoformat(timespec="seconds")
    sequence = conn.execute(
        "SELECT COALESCE(MAX(event_seq),0)+1 FROM case_path_events WHERE case_id=?", (case_id,)
    ).fetchone()[0]
    conn.execute(
        """UPDATE case_node_states SET status='completed',last_updated_at=?,handled_by=?
           WHERE case_id=? AND node_key=?""",
        (now, operator, case_id, item["current_node_key"]),
    )
    conn.execute(
        """INSERT INTO case_node_states(case_id,node_key,status,first_entered_at,last_updated_at,handled_by)
           VALUES(?,?,?,?,?,?) ON CONFLICT(case_id,node_key) DO UPDATE SET
           status='processing',last_updated_at=excluded.last_updated_at,
           handled_by=excluded.handled_by""",
        (case_id, to_node, "processing", now, now, operator),
    )
    conn.execute(
        """INSERT INTO case_path_events(
           case_id,event_seq,from_node_key,to_node_key,decision_label,operator_name,note,occurred_at)
           VALUES(?,?,?,?,?,?,?,?)""",
        (case_id, sequence, item["current_node_key"], to_node, edge["decision_label"], operator, note, now),
    )
    conn.execute(
        "UPDATE cases SET current_node_key=?,updated_at=? WHERE id=?",
        (to_node, now, case_id),
    )


@app.post("/api/cases/<int:case_id>/transition")
@roles_required("yc")
def transition(case_id):
    user = current_user()
    payload = request.get_json(silent=True) or {}
    to_node = payload.get("to_node", "")
    note = payload.get("note", "").strip()
    try:
        with db() as conn:
            if not case_accessible(conn, case_id, user):
                return jsonify(error="案件不存在或未分配给当前贷后管理人"), 404
            item = conn.execute("SELECT * FROM cases WHERE id=?", (case_id,)).fetchone()
            now = datetime.now().isoformat(timespec="seconds")
            if item["current_node_key"] == "materials_submitted":
                case_no = text_value(payload.get("case_no"))
                if not case_no:
                    return jsonify(error="请填写案号后再进入立案节点"), 400
                old_value = item["case_no"] or ""
                conn.execute("UPDATE cases SET case_no=?,updated_at=? WHERE id=?", (case_no, now, case_id))
                definition = conn.execute(
                    "SELECT * FROM field_definitions WHERE field_name='案件案号' LIMIT 1"
                ).fetchone()
                if definition:
                    conn.execute(
                        """INSERT INTO case_field_values(case_id,field_code,field_value)
                           VALUES(?,?,?) ON CONFLICT(case_id,field_code) DO UPDATE SET
                           field_value=excluded.field_value""",
                        (case_id, definition["field_code"], case_no),
                    )
                    if old_value != case_no:
                        conn.execute(
                            """INSERT INTO case_change_logs(
                               case_id,field_code,field_name,old_value,new_value,
                               operator_user_id,operator_name,occurred_at)
                               VALUES(?,?,?,?,?,?,?,?)""",
                            (
                                case_id,
                                definition["field_code"],
                                "案件案号",
                                old_value,
                                case_no,
                                user["id"],
                                user["display_name"],
                                now,
                            ),
                        )
            agreement_type = {
                "mediation_agreement": "mediation",
                "settlement_agreement": "settlement",
            }.get(item["current_node_key"])
            if agreement_type:
                plan = payload.get("payment_plan") or {}
                first_due_date = text_value(plan.get("first_due_date"))
                interval_value = int(plan.get("interval_value") or 0)
                interval_unit = text_value(plan.get("interval_unit"))
                installment_amount = number_value(plan.get("installment_amount"))
                if not first_due_date or interval_value < 1 or interval_unit not in ("day", "month", "quarter"):
                    return jsonify(error="请完整填写协议还款日期和周期"), 400
                try:
                    date.fromisoformat(first_due_date)
                except ValueError:
                    return jsonify(error="首次还款日期格式不正确"), 400
                if installment_amount <= 0:
                    return jsonify(error="每期还款金额必须大于0"), 400
                conn.execute(
                    "UPDATE case_payment_plans SET active=0,updated_at=? WHERE case_id=? AND agreement_type=?",
                    (now, case_id, agreement_type),
                )
                conn.execute(
                    """INSERT INTO case_payment_plans(
                       case_id,agreement_type,first_due_date,interval_value,interval_unit,
                       installment_amount,created_by,created_at,updated_at)
                       VALUES(?,?,?,?,?,?,?,?,?)""",
                    (
                        case_id,
                        agreement_type,
                        first_due_date,
                        interval_value,
                        interval_unit,
                        installment_amount,
                        user["id"],
                        now,
                        now,
                    ),
                )
            transition_case(conn, case_id, to_node, user["display_name"], note)
        return jsonify(ok=True)
    except (ValueError, TypeError) as error:
        return jsonify(error=str(error)), 400


@app.post("/api/batch-transition")
@roles_required("yc")
def batch_transition():
    user = current_user()
    payload = request.get_json(silent=True) or {}
    case_ids = payload.get("case_ids") or []
    to_node = payload.get("to_node", "")
    note = payload.get("note", "").strip()
    if not case_ids:
        return jsonify(error="请至少选择一条案件"), 400
    completed, errors = 0, []
    with db() as conn:
        for case_id in case_ids:
            try:
                case_id = int(case_id)
                if not case_accessible(conn, case_id, user):
                    raise ValueError("案件不存在或未分配给当前贷后管理人")
                item = conn.execute("SELECT current_node_key FROM cases WHERE id=?", (case_id,)).fetchone()
                if item["current_node_key"] in (
                    "materials_submitted",
                    "mediation_agreement",
                    "settlement_agreement",
                    "archive_handover",
                ):
                    raise ValueError("该节点需要逐笔填写信息，不能批量推进")
                transition_case(conn, case_id, to_node, user["display_name"], note)
                completed += 1
            except (ValueError, TypeError) as error:
                errors.append({"case_id": case_id, "error": str(error)})
    return jsonify(ok=not errors, completed=completed, errors=errors)


@app.post("/api/import")
@roles_required("branch")
def import_excel():
    uploaded = request.files.get("file")
    if not uploaded or not uploaded.filename:
        return jsonify(error="请选择 Excel 文件"), 400
    if not uploaded.filename.lower().endswith(".xlsx"):
        return jsonify(error="仅支持 .xlsx 文件"), 400
    upload_dir = DATA_DIR / "uploads"
    upload_dir.mkdir(exist_ok=True)
    safe_stem = secure_filename(Path(uploaded.filename).stem) or "import"
    file_name = f"{safe_stem}-{datetime.now():%Y%m%d%H%M%S%f}.xlsx"
    target = upload_dir / file_name
    uploaded.save(target)
    try:
        headers, records = read_sheet2(target)
        with db() as conn:
            now = datetime.now().isoformat(timespec="seconds")
            cursor = conn.execute(
                "INSERT INTO import_batches(file_name,imported_count,imported_by,created_at) VALUES(?,?,?,?)",
                (uploaded.filename, 0, request.form.get("operator", "支行导入"), now),
            )
            count = 0
            for record in records:
                insert_case(conn, record, headers, cursor.lastrowid)
                count += 1
            conn.execute("UPDATE import_batches SET imported_count=? WHERE id=?", (count, cursor.lastrowid))
        return jsonify(ok=True, imported=count)
    except (ValueError, OSError, InvalidFileException) as error:
        return jsonify(error=str(error)), 400
    finally:
        target.unlink(missing_ok=True)


@app.get("/api/summary")
@roles_required("asset")
def summary():
    with db() as conn:
        rows = conn.execute("SELECT * FROM cases").fetchall()
    grouped = {}
    phase_groups = {}
    legal_groups = {}
    representation_groups = {}
    institution_groups = {}
    guarantee_groups = {}
    phase_by_node = {
        "receive": "接收与分类",
        "archive_handover": "接收与分类",
        "judicial_classification": "接收与分类",
        "collection": "诉前阶段",
        "pretrial_approval": "诉前阶段",
        "legal_initiation": "诉前阶段",
        "materials_submitted": "诉前阶段",
        "filing": "诉讼阶段",
        "result_route": "诉讼阶段",
        "judgement_result": "诉讼阶段",
        "litigation_mediation": "诉讼阶段",
        "mediation_agreement": "诉讼阶段",
        "mediation_performed": "诉讼阶段",
        "apply_execution": "执行阶段",
        "reapply_execution": "执行阶段",
        "execution_route": "执行阶段",
        "execution_settlement": "执行阶段",
        "settlement_agreement": "执行阶段",
        "settlement_performed": "执行阶段",
        "execution_termination": "执行终本",
        "external_collection": "委外催收",
        "close_case": "已结案",
    }

    def add_group(collection, key, amount):
        item = collection.setdefault(key or "未填写", {"name": key or "未填写", "count": 0, "amount": 0})
        item["count"] += 1
        item["amount"] += amount

    for row in rows:
        progress = row["judicial_progress"] or "未填写"
        item = grouped.setdefault(
            progress,
            {
                "progress": progress,
                "total_count": 0,
                "total_amount": 0,
                "lawsuit_count": 0,
                "lawsuit_amount": 0,
                "arbitration_count": 0,
                "arbitration_amount": 0,
                "external_count": 0,
                "external_amount": 0,
                "self_count": 0,
                "self_amount": 0,
            },
        )
        amount = row["balance"] or 0
        item["total_count"] += 1
        item["total_amount"] += amount
        if case_type(row) == "仲裁案件":
            item["arbitration_count"] += 1
            item["arbitration_amount"] += amount
        else:
            item["lawsuit_count"] += 1
            item["lawsuit_amount"] += amount
        if representation_type(row) == "委外律所":
            item["external_count"] += 1
            item["external_amount"] += amount
        else:
            item["self_count"] += 1
            item["self_amount"] += amount
        add_group(phase_groups, phase_by_node.get(row["current_node_key"], "其他"), amount)
        add_group(legal_groups, case_type(row), amount)
        add_group(representation_groups, representation_type(row), amount)
        add_group(institution_groups, row["institution"], amount)
        add_group(guarantee_groups, row["guarantee_type"], amount)

    return jsonify(
        items=sorted(grouped.values(), key=lambda item: item["progress"]),
        phases=sorted(phase_groups.values(), key=lambda item: item["count"], reverse=True),
        legal_types=sorted(legal_groups.values(), key=lambda item: item["count"], reverse=True),
        representation_types=sorted(
            representation_groups.values(), key=lambda item: item["count"], reverse=True
        ),
        institutions=sorted(
            institution_groups.values(), key=lambda item: item["amount"], reverse=True
        )[:8],
        guarantee_types=sorted(
            guarantee_groups.values(), key=lambda item: item["count"], reverse=True
        )[:6],
    )


init_db()
seed_samples()


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", "8001")), debug=False)
