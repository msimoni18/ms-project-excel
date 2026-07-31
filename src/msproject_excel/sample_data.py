"""A worked example that ships in the workbook.

Chosen to exercise every feature at least once, so opening the file is also a
smoke test: three outline levels, all three link types, lag, a milestone, a
start-no-earlier-than constraint, partial progress, and a deliberate resource
over-allocation in the build phase.
"""

# (level, name, duration, predecessors, snet, pct, resource, units)
TASKS = [
    (1, "Website Relaunch", None, "", None, None, "", None),
    (2, "Discovery", None, "", None, None, "", None),
    (3, "Stakeholder interviews", 5, "", None, 1.0, "Priya Raman", 1.0),
    (3, "Analytics review", 3, "", None, 1.0, "Tom Alvarez", 0.5),
    (3, "Requirements sign-off", 0, "3,4", None, 1.0, "Priya Raman", None),
    (2, "Design", None, "", None, None, "", None),
    (3, "Wireframes", 6, "5", None, 1.0, "Mei Chen", 1.0),
    (3, "Visual design", 8, "7", None, 0.6, "Mei Chen", 1.0),
    (3, "Design review", 2, "8FS+2", None, 0.0, "Priya Raman", 0.5),
    (2, "Build", None, "", None, None, "", None),
    (3, "Front-end build", 15, "8", None, 0.25, "Sam Okafor", 1.0),
    (3, "CMS integration", 10, "11SS+3", None, 0.1, "Dan Whitfield", 1.0),
    (3, "Content migration", 12, "11SS", None, 0.0, "Dan Whitfield", 1.0),
    (3, "Accessibility pass", 4, "11FF", None, 0.0, "Sam Okafor", 0.5),
    (2, "Launch", None, "", None, None, "", None),
    (3, "QA and fixes", 8, "11,12,13", None, 0.0, "Tom Alvarez", 1.0),
    (3, "Client UAT", 5, "16FS+1", None, 0.0, "Priya Raman", 0.5),
    (3, "Production deploy", 1, "17", None, 0.0, "Sam Okafor", 1.0),
    (3, "Go live", 0, "18", None, 0.0, "", None),
    (3, "Post-launch review", 2, "19FS+5", None, 0.0, "Priya Raman", 0.5),
]

# (name, role, hours per day, cost per hour)
RESOURCES = [
    ("Priya Raman", "Project lead", 8, 95),
    ("Mei Chen", "Designer", 8, 80),
    ("Sam Okafor", "Engineer", 8, 90),
    ("Dan Whitfield", "Engineer", 8, 90),
    ("Tom Alvarez", "Analyst / QA", 6, 70),
]

PROJECT_TITLE = "Website Relaunch"


def holidays(project_start):
    """A couple of non-working days inside the sample's date range, so the
    scheduler visibly steps over them."""
    import datetime as dt
    return [project_start + dt.timedelta(days=17),
            project_start + dt.timedelta(days=45)]
