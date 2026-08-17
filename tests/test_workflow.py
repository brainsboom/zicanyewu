import os
import tempfile
import unittest
from datetime import date, timedelta


TEST_DATA_DIR = tempfile.TemporaryDirectory(ignore_cleanup_errors=True)
os.environ["DATA_DIR"] = TEST_DATA_DIR.name

from app import app, db, initial_node_for_progress  # noqa: E402


class WorkflowTest(unittest.TestCase):
    def setUp(self):
        self.client = app.test_client()

    def login(self, employee_no, role_key="yc"):
        response = self.client.post(
            "/api/auth/login",
            json={"role_key": role_key, "employee_no": employee_no, "password": "123456"},
        )
        self.assertEqual(response.status_code, 200)
        return response.get_json()["user"]

    def logout(self):
        self.client.post("/api/auth/logout")

    def test_confirmed_judicial_progress_mapping(self):
        mappings = {
            "待客户经理递交材料": "legal_initiation",
            "诉讼资料整理中": "legal_initiation",
            "诉讼资料已交律所": "legal_initiation",
            "已网上立案，待受理": "materials_submitted",
            "已网上立案，待正式受理": "materials_submitted",
            "已立案，诉前调阶段": "filing",
            "已立案，待开庭": "filing",
            "已开庭，待生效立执行 - 诉讼和解": "litigation_mediation",
            "已开庭，待生效立执行 - 已判决": "judgement_result",
            "已网上申请执行，未有案号": "apply_execution",
            "执行中": "apply_execution",
            "执行和解": "execution_settlement",
            "终结本次执行": "execution_termination",
        }
        for progress, expected_node in mappings.items():
            with self.subTest(progress=progress):
                self.assertEqual(initial_node_for_progress(progress), expected_node)

    def test_assignment_handover_case_number_plan_and_audit(self):
        admin = self.login("YC001")
        managers = self.client.get("/api/yc/managers").get_json()["items"]
        self.assertEqual(len(managers), 2)

        with db() as conn:
            case = conn.execute(
                "SELECT * FROM cases ORDER BY id LIMIT 1"
            ).fetchone()
            case_id = case["id"]
            conn.execute(
                """UPDATE cases SET transfer_status='pending_receive',
                   assigned_user_id=NULL,current_node_key='receive',
                   handover_status='pending' WHERE id=?""",
                (case_id,),
            )
            conn.execute(
                "UPDATE case_node_states SET status='unprocessed' WHERE case_id=?",
                (case_id,),
            )
            conn.execute(
                """UPDATE case_node_states SET status='processing'
                   WHERE case_id=? AND node_key='receive'""",
                (case_id,),
            )

        assigned = self.client.post(
            "/api/yc/assign",
            json={"case_ids": [case_id], "manager_id": managers[0]["id"]},
        )
        self.assertEqual(assigned.status_code, 200)
        self.assertEqual(assigned.get_json()["completed"], 1)
        self.assertEqual(assigned.get_json()["auto_received"], 1)

        self.logout()
        manager = self.login(managers[0]["employee_no"])
        own_cases = self.client.get("/api/cases?page_size=200").get_json()["items"]
        self.assertTrue(own_cases)
        self.assertTrue(all(item["assigned_user_id"] == manager["id"] for item in own_cases))

        handover = self.client.post(f"/api/cases/{case_id}/confirm-handover")
        self.assertEqual(handover.status_code, 200)

        with db() as conn:
            conn.execute(
                """UPDATE cases SET current_node_key='materials_submitted',
                   handover_status='confirmed' WHERE id=?""",
                (case_id,),
            )
        missing_number = self.client.post(
            f"/api/cases/{case_id}/transition", json={"to_node": "filing"}
        )
        self.assertEqual(missing_number.status_code, 400)
        with_number = self.client.post(
            f"/api/cases/{case_id}/transition",
            json={"to_node": "filing", "case_no": "（2026）粤01民初100号"},
        )
        self.assertEqual(with_number.status_code, 200)

        with db() as conn:
            conn.execute(
                "UPDATE cases SET current_node_key='mediation_agreement' WHERE id=?",
                (case_id,),
            )
        first_due = (date.today() + timedelta(days=6)).isoformat()
        planned = self.client.post(
            f"/api/cases/{case_id}/transition",
            json={
                "to_node": "mediation_performed",
                "payment_plan": {
                    "first_due_date": first_due,
                    "interval_value": 1,
                    "interval_unit": "month",
                    "installment_amount": 50000,
                },
            },
        )
        self.assertEqual(planned.status_code, 200)
        reminders = self.client.get("/api/reminders").get_json()["items"]
        self.assertTrue(any(item["case_id"] == case_id and item["days_left"] == 6 for item in reminders))

        self.logout()
        self.login("YC001")
        detail = self.client.get(f"/api/cases/{case_id}").get_json()
        field = detail["fields"][0]
        changed = self.client.put(
            f"/api/cases/{case_id}/fields",
            json={"fields": {field["field_code"]: f"{field['field_value']}-已核验"}},
        )
        self.assertEqual(changed.status_code, 200)
        self.assertEqual(changed.get_json()["changed"], 1)
        detail = self.client.get(f"/api/cases/{case_id}").get_json()
        self.assertTrue(detail["changes"])
        self.assertTrue(detail["assignments"])

    def test_legacy_progressed_case_can_be_assigned_without_rollback(self):
        self.login("YC001")
        manager = self.client.get("/api/yc/managers").get_json()["items"][0]
        with db() as conn:
            case = conn.execute(
                """SELECT * FROM cases
                   WHERE id NOT IN (SELECT case_id FROM case_path_events)
                   ORDER BY id LIMIT 1"""
            ).fetchone()
            case_id = case["id"]
            now = "2026-07-31T10:00:00"
            conn.execute(
                """UPDATE cases SET transfer_status='pending_receive',
                   handover_status='pending',assigned_user_id=NULL,
                   current_node_key='legal_initiation' WHERE id=?""",
                (case_id,),
            )
            conn.execute(
                """INSERT INTO case_path_events(
                   case_id,event_seq,from_node_key,to_node_key,decision_label,
                   operator_name,note,occurred_at)
                   VALUES(?,1,'pretrial_approval','legal_initiation','',
                          '历史操作人','迁移前已推进',?)""",
                (case_id, now),
            )

        assigned = self.client.post(
            "/api/yc/assign",
            json={"case_ids": [case_id], "manager_id": manager["id"]},
        )
        self.assertEqual(assigned.status_code, 200)
        self.assertEqual(assigned.get_json()["completed"], 1)
        with db() as conn:
            updated = conn.execute("SELECT * FROM cases WHERE id=?", (case_id,)).fetchone()
        self.assertEqual(updated["current_node_key"], "legal_initiation")
        self.assertEqual(updated["transfer_status"], "received")
        self.assertEqual(updated["handover_status"], "confirmed")


if __name__ == "__main__":
    unittest.main()
