"""
PTT Digital Dev Environment Architecture Diagram - v2.
Rebuilt on archdiagram.py; output is equivalent to the standalone version
(output/PTT_Digital_Dev_Architecture_v2.pptx, 48 shapes).
"""
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN

from archdiagram import (
    Diagram, Line, SLIDE_BG, WHITE, BLACK, GREEN, RED, ORANGE, MAGENTA,
    CYAN, DARK_CYAN, DARK_ORANGE, DARK_BLUE, DOCKER_BLUE, GRAY, LIGHT_GRAY,
    LIGHT_CYAN_BG, AI_RED, FONT_EN,
)


def create_diagram():
    d = Diagram(background=SLIDE_BG)

    # ==================== TITLE & BRANDING ====================
    d.add_label("title", "To be (dev environment)", 0.3, 0.1, 4.5, 0.6,
                font_size=22, bold=True, color=BLACK, font_name=FONT_EN)
    d.add_label("brand", "ptt DIGITAL", 11.0, 0.1, 2.0, 0.5,
                font_size=14, bold=True, color=DARK_ORANGE,
                align=PP_ALIGN.RIGHT, font_name=FONT_EN)
    d.add_label("copyright", "Copyright\u00a9 2025 by PTT Digital Solutions Company Limited. All rights reserved.",
                0.3, 7.05, 5.5, 0.35, font_size=6, color=GREEN)

    # ==================== TOP SECTION ====================
    d.add_label("docker1", "\U0001f433 docker", 5.9, 0.55, 0.9, 0.25,
                font_size=6, color=DOCKER_BLUE)
    d.add_label("docker2", "\U0001f433 docker", 9.0, 0.55, 0.9, 0.25,
                font_size=6, color=DOCKER_BLUE)
    d.add_box("ticket_mgmt", 5.3, 0.85, 2.3, 1.15,
              [Line("Ticket", bold=True), "management", "website", "10.224.183.63"],
              fill=CYAN, border_color=DARK_CYAN, border_width=2)
    d.add_box("ai", 8.7, 0.85, 1.5, 1.0,
              [Line("AI", bold=True), "10.224.247.63"],
              fill=CYAN, border_color=DARK_CYAN, border_width=2)
    d.add_box("ai_icon", 10.3, 0.95, 0.5, 0.5, [Line("AI", bold=True)], fill=AI_RED)

    # ==================== API LABELS ====================
    d.add_label("api_label", "API : Post update status", 0.3, 0.8, 2.2, 0.3,
                font_size=8, color=ORANGE, bold=True)

    # ==================== STATION (LEFT) ====================
    d.add_box("station", 0.3, 2.7, 2.2, 1.2,
              [Line("\u26fd Lavender station", bold=True),
               "SITE CODE : T999", "IP SIM : 10.125.31.63"],
              fill=WHITE, border_color=ORANGE, border_width=2.5,
              fixed_font_color=BLACK)
    d.add_box("lavga", 0.8, 3.95, 1.1, 0.35, [Line("LAVGA", bold=True)],
              fill=RGBColor(0x33, 0x33, 0x33))
    d.add_label("station_data_right", "- Dispenser\n- Tank gauge\n- Web Config",
                2.6, 2.95, 1.2, 0.8, font_size=7, color=BLACK)
    d.add_label("station_data_up", "- Pump real time\n- Commands bk\n- Transactions",
                1.3, 1.7, 1.6, 0.9, font_size=7, color=BLACK)

    # ==================== CENTER ZONE (RabbitMQ, MongoDB, GAIA) ====================
    d.add_container("center_zone", 3.7, 3.1, 6.0, 2.9,
                    fill=LIGHT_CYAN_BG, border_color=CYAN, border_width=2)
    d.add_box("rabbitmq", 3.9, 3.3, 1.6, 1.1,
              [Line("\U0001f430 RabbitMQ", bold=True), "", "10.224.183.20",
               "gaia-", "dev.pttdigital.com"],
              fill=WHITE, border_color=GRAY, border_width=1,
              fixed_font_color=BLACK, align=PP_ALIGN.CENTER)
    d.add_label("mongodb_label", "\U0001f343 mongoDB", 6.3, 3.0, 1.2, 0.25,
                font_size=7, color=GREEN)
    d.add_box("mongodb", 5.7, 3.3, 2.2, 2.4,
              [Line("10.224.185.40:27017", bold=True),
               "LAVGA - DB Collection",
               Line("DATA_Lavga_Config", bullet=True),
               Line("DATA_Lavga_Dispenser", bullet=True),
               Line("DATA_Lavga_Tank", bullet=True),
               Line("Lavga_metric", bullet=True),
               "GAIA - DB Collection",
               Line("Master Station (COCO,", bullet=True),
               Line("Dealer)", indent=1)],
              fill=DARK_BLUE, border_color=DARK_BLUE,
              fixed_font_color=BLACK, align=PP_ALIGN.LEFT,
              shape=MSO_SHAPE.RECTANGLE)
    d.add_box("gaia_features", 8.1, 3.3, 1.5, 1.5,
              [Line("Features", bold=True),
               Line("Realtime (Dispenser,", bullet=True),
               Line("Transaction )", indent=1),
               Line("Station monitoring", bullet=True),
               Line("(Metric Logs)", indent=1),
               Line("Config log", bullet=True)],
              fill=WHITE, border_color=GRAY, border_width=1,
              fixed_font_color=BLACK, align=PP_ALIGN.LEFT,
              shape=MSO_SHAPE.RECTANGLE)
    d.add_label("gaia", "gaia", 8.5, 3.0, 0.8, 0.25, font_size=9, color=GREEN, bold=True)

    # ==================== DATA FLOW LABELS ====================
    d.add_label("flow_labels", "- Pump log\n- Transactions bk\n- tanks\n- hoses\n- Station",
                4.3, 2.0, 1.6, 1.1, font_size=7, color=BLACK)
    d.add_box("add_ticket", 7.3, 2.2, 1.0, 0.3, ["Add Ticket"],
              fill=RGBColor(0xE8, 0xFF, 0xE8), border_color=GREEN,
              border_width=1, fixed_font_color=BLACK, fixed_font_size=7)
    d.add_label("ai_inputs", "- Pump log\n- Transactions bk\n- tanks\n- hoses\n- Pump real time\n- Commands bk\n- Transactions",
                10.6, 1.6, 2.0, 1.9, font_size=7, color=BLACK)

    # ==================== BOTTOM SECTION ====================
    d.add_box("service_xx_left", 0.3, 4.95, 1.3, 0.4, [Line("Service XX", bold=True)],
              fill=ORANGE)
    d.add_box("service_tracking", 0.3, 5.75, 1.9, 0.4,
              [Line("Service Tracking", bold=True)], fill=MAGENTA)
    d.add_box("service_tracking_db", 0.3, 6.35, 1.9, 0.4,
              [Line("Service Tracking DB", bold=True)], fill=MAGENTA)
    d.add_box("service_xx_mid", 3.0, 5.75, 1.4, 0.4, [Line("Service XX", bold=True)],
              fill=ORANGE)
    d.add_box("ai_ps", 3.0, 6.3, 1.6, 0.7,
              [Line("AI (PS,P-H-G)", bold=True), "10.224.187.54"],
              fill=AI_RED, border_color=RED, border_width=1.5)
    d.add_label("docker_ai_ps", "\U0001f433 docker", 4.7, 6.3, 0.8, 0.25,
                font_size=6, color=DOCKER_BLUE)
    d.add_label("write_ticket", "Write new ticket", 4.6, 5.65, 1.0, 0.3,
                font_size=7, color=GREEN, bold=True)
    d.add_label("api_post_ticket", "API : Post new ticket", 2.0, 5.4, 1.8, 0.3,
                font_size=7, color=ORANGE, bold=True)
    d.add_box("database_ai", 7.5, 5.7, 2.2, 0.85,
              [Line("\U0001f5c4 Database AI", bold=True), "10.224.186.42"],
              fill=LIGHT_GRAY, border_color=GRAY, border_width=1.5,
              fixed_font_color=BLACK)
    d.add_label("mongodb_db_ai", "\U0001f343 mongoDB", 9.7, 5.6, 1.0, 0.25,
                font_size=6, color=GREEN)

    # ==================== TEAM LABELS ====================
    d.add_box("team_tracking", 11.3, 5.2, 1.6, 0.32, [Line("Service Tracking", bold=True)], fill=MAGENTA)
    d.add_box("team_ai", 11.3, 5.6, 1.6, 0.32, [Line("AI Team", bold=True)], fill=AI_RED)
    d.add_box("team_gaia", 11.3, 6.0, 1.6, 0.32, [Line("GAIA Team", bold=True)], fill=GREEN)
    d.add_box("team_lavender", 11.3, 6.4, 1.6, 0.32, [Line("Lavender Team", bold=True)], fill=ORANGE)

    # ==================== CONNECTIONS (Orthogonal with joints) ====================
    d.add_edge("station", "ticket_mgmt", color=BLACK,
               points=[(2.5, 2.7), (3.0, 2.7), (3.0, 1.4), (5.3, 1.4)])
    d.add_edge("api_label", "ticket_mgmt", color=ORANGE,
               points=[(2.5, 0.95), (5.3, 0.95), (5.3, 1.1)])
    d.add_edge("ticket_mgmt", "ai", color=BLACK,
               points=[(7.6, 1.4), (8.7, 1.4)])
    d.add_edge("station", "rabbitmq", color=BLACK,
               points=[(2.5, 3.85), (3.9, 3.85)])
    d.add_edge("rabbitmq", "mongodb", color=BLACK,
               points=[(5.5, 3.9), (5.7, 3.9)])
    d.add_edge("mongodb", "ticket_mgmt", color=BLACK,
               points=[(6.2, 3.3), (6.2, 2.0)])
    d.add_edge("service_tracking", "service_xx_mid", color=BLACK,
               points=[(2.2, 5.95), (3.0, 5.95)])
    d.add_edge("service_xx_mid", "database_ai", color=GREEN,
               points=[(4.4, 6.0), (6.0, 6.0), (6.0, 6.1), (7.5, 6.1)])
    d.add_edge("ai_ps", "database_ai", color=RED,
               points=[(4.6, 6.65), (6.0, 6.65), (6.0, 6.3), (7.5, 6.3)])
    d.add_edge("station", "service_xx_left", color=BLACK,
               points=[(2.0, 3.9), (2.0, 4.6), (0.95, 4.6), (0.95, 4.95)])
    d.add_edge("ai", "database_ai", color=BLACK,
               points=[(9.5, 1.85), (10.0, 1.85), (10.0, 5.4), (9.5, 5.4), (9.5, 5.7)])
    d.add_edge("database_ai", "team_gaia", color=GRAY,
               points=[(9.7, 6.1), (11.3, 6.1)])

    return d


if __name__ == "__main__":
    d = create_diagram()
    out = "output/PTT_Digital_Dev_Architecture_v2.pptx"
    d.save(out)
    print("Saved: %s" % out)
