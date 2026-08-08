"""Athena POS <-> AI Team (Fraud) deck: architecture + async activity.

One .pptx, two slides, bare titles, team-color coded. Built on archdiagram.
"""
from archdiagram import (Diagram, Line, FONT_EN, WHITE, BLACK, GREEN, AI_RED,
                         GRAY, GREEN_TINT, RED_TINT, GRAY_TINT, SLIDE_BG)


def build_architecture_slide(d):
    d.add_label("title1", "Fraud Detection - System Architecture",
                0.4, 0.1, 12.5, 0.5, font_size=20, bold=True, color=BLACK)

    # Athena column
    d.add_box("athena_pos", 0.4, 1.2, 3.2, 1.5,
              [Line("Athena POS", bold=True), "2,300 stations", "POST /alert webhook"],
              fill=GREEN, border_color=GREEN)

    # Core Infra (neutral gray)
    d.add_container("core_infra", 4.0, 1.0, 3.6, 3.9, title="Core Infra",
                    fill=GRAY_TINT, border_color=GRAY)
    d.add_box("kong", 4.2, 1.4, 3.2, 0.8, ["Kong Gateway"], fill=GRAY, border_color=GRAY)
    d.add_box("redis", 4.2, 2.45, 3.2, 1.1,
              ["Redis", "velocity:* \u00b7 idem keys"], fill=GRAY, border_color=GRAY)
    d.add_box("queue", 4.2, 3.8, 3.2, 0.8, ["Queue"], fill=GRAY, border_color=GRAY)

    # AI Team (fraud)
    d.add_container("ai_team", 7.9, 1.0, 5.0, 3.9, title="AI Team (Fraud)",
                    fill=RED_TINT, border_color=AI_RED)
    d.add_container("fraud_api", 8.1, 1.35, 4.6, 1.6, title="Fraud API",
                    fill=WHITE, border_color=AI_RED)
    d.add_box("rule_engine", 8.3, 2.0, 2.0, 0.8, ["Rule Engine"],
              fill=AI_RED, border_color=AI_RED)
    d.add_box("anomaly_engine", 10.5, 2.0, 2.0, 0.8, ["Anomaly Engine"],
              fill=AI_RED, border_color=AI_RED)
    d.add_box("worker", 8.1, 3.2, 2.2, 1.4,
              ["Background Worker", "Rule + Anomaly"], fill=AI_RED, border_color=AI_RED)
    d.add_box("dispatcher", 10.5, 3.2, 2.2, 1.4, ["Webhook Dispatcher"],
              fill=AI_RED, border_color=AI_RED)

    # Grouped periphery
    d.add_container("external", 0.4, 5.6, 2.5, 1.4,
                    title="External Systems\nCRM \u00b7 Pricing \u00b7 HR \u00b7 IoT",
                    fill=WHITE, border_color=GRAY)
    d.add_container("ctx_ingest", 3.3, 5.6, 2.7, 1.4, title="Context Ingestion",
                    fill=WHITE, border_color=GRAY)
    d.add_container("noise", 6.4, 5.6, 2.8, 1.4,
                    title="Noise Reduction\n(Suppression)", fill=WHITE, border_color=GRAY)
    d.add_container("dashboard", 9.6, 5.6, 3.3, 1.4,
                    title="Dashboard /\nManagement API", fill=WHITE, border_color=GRAY)

    # Edges
    d.add_edge("athena_pos", "kong", label="POST /api/v1/check")
    d.add_edge("kong", "fraud_api", label="via Kong")
    d.add_edge("fraud_api", "redis", label="velocity:* \u00b7 idem keys", both_ends=True)
    d.add_edge("fraud_api", "queue",
               waypoints=[(8.1, 2.2), (7.6, 2.2), (7.6, 4.2), (7.4, 4.2)])
    d.add_edge("queue", "worker", waypoints=[(7.4, 4.2), (7.4, 3.9), (8.1, 3.9)])
    d.add_edge("worker", "dispatcher")
    d.add_edge("dispatcher", "athena_pos", label="POST /alert",
               waypoints=[(10.5, 4.35), (10.5, 5.25), (2.0, 5.25), (2.0, 2.7)])
    d.add_edge("external", "ctx_ingest", label="threshold overrides")
    d.add_edge("ctx_ingest", "noise", label="context")
    d.add_edge("dashboard", "noise", label="suppression rules")

    d.add_label("footnote1",
                "Sync mode (\u00a71.3) also exists: POST /check \u2192 200, <200ms   \u00b7   "
                "Webhook retry +30s, +2m, +5m, +10m \u2192 dead-letter",
                0.4, 7.15, 12.5, 0.3, font_size=7, color=BLACK)


def build_activity_slide(d):
    d.add_label("title2", "Multi-Athena /check - Async Webhook Activity",
                0.4, 0.1, 12.5, 0.5, font_size=20, bold=True, color=BLACK)

    d.add_container("athena_lane", 0.4, 0.7, 12.5, 2.6, title="Athena Team",
                    fill=GREEN_TINT, border_color=GREEN)
    d.add_container("ai_lane", 0.4, 3.5, 12.5, 3.0, title="AI Team (Fraud)",
                    fill=RED_TINT, border_color=AI_RED)

    d.add_box("athena_check", 1.0, 1.2, 2.2, 1.1,
              ["Athena POS", "POST /api/v1/check"], fill=GREEN, border_color=GREEN)
    d.add_box("athena_webhook", 10.2, 1.2, 2.3, 1.1,
              ["Athena POS", "webhook receiver"], fill=GREEN, border_color=GREEN)
    d.add_box("fraud_api", 2.6, 4.0, 2.0, 1.2, ["Fraud API", "/api/v1/check"],
              fill=AI_RED, border_color=AI_RED)
    d.add_box("queue", 5.2, 4.0, 1.6, 1.2, ["Queue"], fill=AI_RED, border_color=AI_RED)
    d.add_box("worker", 7.2, 4.0, 2.2, 1.2,
              ["Background Worker", "Rule + Anomaly"], fill=AI_RED, border_color=AI_RED)
    d.add_box("dispatcher", 10.2, 4.0, 2.3, 1.2, ["Webhook Dispatcher"],
              fill=AI_RED, border_color=AI_RED)

    d.add_edge("athena_check", "fraud_api", label="POST /api/v1/check \u00b7 via Kong",
               waypoints=[(3.2, 1.75), (3.2, 4.0)])
    d.add_edge("fraud_api", "athena_check", label='200 {"status":"ok"}',
               waypoints=[(3.9, 4.0), (3.9, 1.4), (3.2, 1.4)])
    d.add_edge("fraud_api", "queue", label="push (async)")
    d.add_edge("queue", "worker")
    d.add_edge("worker", "dispatcher", label="fraud detected")
    d.add_edge("dispatcher", "athena_webhook", label="POST /alert (HMAC)",
               waypoints=[(10.8, 4.0), (10.8, 2.3)])
    d.add_edge("athena_webhook", "dispatcher", label="200 {received}",
               waypoints=[(11.8, 2.3), (11.8, 4.0)])

    d.add_label("footnote2",
                "Retry: +30s, +2m, +5m, +10m \u2192 dead-letter   \u00b7   "
                "HMAC-signed   \u00b7   webhook_id idempotency",
                0.4, 6.85, 12.5, 0.35, font_size=7, color=BLACK)


if __name__ == "__main__":
    d = Diagram(background=SLIDE_BG)
    build_architecture_slide(d)
    d.add_slide()
    build_activity_slide(d)
    out = "output/Athena_AI_Fraud_Deck.pptx"
    d.save(out)
    print("Saved: %s" % out)
