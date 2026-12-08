
import math
from datetime import datetime, timedelta, timezone


def current_month():
    return datetime.now(
        timezone(timedelta(hours=5))
    ).strftime("%Y-%m")


def init_kpi(conn):
    conn.execute("""
        CREATE TABLE IF NOT EXISTS agent_kpi (
            agent_id INTEGER NOT NULL,
            month TEXT NOT NULL,
            sales_target REAL NOT NULL DEFAULT 0,
            akb_target INTEGER NOT NULL DEFAULT 0,
            visit_target INTEGER NOT NULL DEFAULT 0,
            bonus REAL NOT NULL DEFAULT 0,
            PRIMARY KEY (agent_id, month)
        )
    """)


def save_kpi(conn, agent_id, month,
             sales_target, akb_target,
             visit_target, bonus):

    datetime.strptime(month, "%Y-%m")

    values = [
        float(sales_target),
        float(akb_target),
        float(visit_target),
        float(bonus)
    ]

    if any(
        not math.isfinite(v) or v < 0
        for v in values
    ):
        raise ValueError("Reja yoki bonus noto‘g‘ri")

    agent = conn.execute("""
        SELECT tg_id FROM users
        WHERE tg_id = ? AND role = 'agent'
    """, (agent_id,)).fetchone()

    if not agent:
        raise ValueError("Agent topilmadi")

    init_kpi(conn)

    conn.execute("""
        INSERT INTO agent_kpi (
            agent_id, month, sales_target,
            akb_target, visit_target, bonus
        )
        VALUES (?, ?, ?, ?, ?, ?)
        ON CONFLICT(agent_id, month)
        DO UPDATE SET
            sales_target = excluded.sales_target,
            akb_target = excluded.akb_target,
            visit_target = excluded.visit_target,
            bonus = excluded.bonus
    """, (
        agent_id,
        month,
        values[0],
        int(values[1]),
        int(values[2]),
        values[3]
    ))


def percentage(actual, target):
    if target <= 0:
        return 0

    return round(actual * 100 / target, 1)


def get_kpi(conn, month=None):

    month = month or current_month()
    datetime.strptime(month, "%Y-%m")

    init_kpi(conn)

    agents = conn.execute("""
        SELECT tg_id, name
        FROM users
        WHERE role = 'agent'
        ORDER BY name
    """).fetchall()

    result = []

    for agent in agents:

        agent_id = agent["tg_id"]
        name = agent["name"]

        plan = conn.execute("""
            SELECT * FROM agent_kpi
            WHERE agent_id = ? AND month = ?
        """, (agent_id, month)).fetchone()

        sales_target = (
            plan["sales_target"] if plan else 0
        )

        akb_target = (
            plan["akb_target"] if plan else 0
        )

        visit_target = (
            plan["visit_target"] if plan else 0
        )

        bonus = plan["bonus"] if plan else 0

        orders = conn.execute("""
            SELECT
                COUNT(*) AS order_count,
                COALESCE(SUM(total_sum), 0) AS sales,
                COUNT(DISTINCT shop_name) AS akb
            FROM orders
            WHERE agent_name = ?
              AND substr(date, 1, 7) = ?
              AND status = 'Yetkazildi'
        """, (name, month)).fetchone()

        visits = conn.execute("""
            SELECT COUNT(*) FROM (
                SELECT DISTINCT
                    shop_id,
                    substr(visit_date, 1, 10)
                FROM shop_visits
                WHERE agent_name = ?
                  AND substr(visit_date, 1, 7) = ?
            )
        """, (name, month)).fetchone()[0]

        sales = float(orders["sales"] or 0)
        akb = int(orders["akb"] or 0)

        sales_percent = percentage(
            sales, sales_target
        )

        akb_percent = percentage(
            akb, akb_target
        )

        visit_percent = percentage(
            visits, visit_target
        )

        scores = []

        if sales_target > 0:
            scores.append(sales_percent)

        if akb_target > 0:
            scores.append(akb_percent)

        if visit_target > 0:
            scores.append(visit_percent)

        total_percent = (
            round(
                sum(min(s, 100) for s in scores)
                / len(scores), 1
            )
            if scores else 0
        )

        completed = bool(scores) and all(
            s >= 100 for s in scores
        )

        earned_bonus = bonus if completed else 0

        if not scores:
            status = "Reja belgilanmagan"
            color = "secondary"
        elif completed:
            status = "Bajarildi"
            color = "success"
        elif total_percent >= 70:
            status = "Rejaga yaqin"
            color = "warning"
        else:
            status = "Reja bajarilmagan"
            color = "danger"

        result.append({
            "agent_id": agent_id,
            "name": name,
            "month": month,
            "sales": sales,
            "sales_target": sales_target,
            "sales_percent": sales_percent,
            "akb": akb,
            "akb_target": akb_target,
            "akb_percent": akb_percent,
            "visits": visits,
            "visit_target": visit_target,
            "visit_percent": visit_percent,
            "order_count": orders["order_count"],
            "total_percent": total_percent,
            "bonus": bonus,
            "earned_bonus": earned_bonus,
            "status": status,
            "color": color
        })

    result.sort(
        key=lambda x: (
            x["total_percent"],
            x["sales"]
        ),
        reverse=True
    )

    for rank, row in enumerate(result, 1):
        row["rank"] = rank

    return result
