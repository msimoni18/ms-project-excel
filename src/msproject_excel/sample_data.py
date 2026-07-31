"""A worked example that ships in the workbook.

Three small personal projects rather than one big one, because that is the shape
the planner is for. Between them they exercise every feature, so opening the
file is also a smoke test: three outline levels, both ways of entering dates
(start + duration, start + end), a milestone, an unscheduled row, partial
progress, and owners other than me.

Day offsets are counted from the workbook's timeline start, so the demo always
sits around today.
"""

# (level, name, owner, start offset, end offset, duration, % done)
# Exactly one of `end offset` / `duration` is normally set; a row with neither
# is one day long, and a row with no start at all is Unscheduled.
TASKS = [
    (1, "Kitchen Renovation", "", None, None, None, None),
    (2, "Planning", "", None, None, None, None),
    (3, "Measure and sketch layout", "Me", 0, None, 2, 1.0),
    (3, "Collect three quotes", "Me", 2, 11, None, 1.0),
    (3, "Pick cabinets and worktop", "Sam", 7, None, 5, 0.6),
    (2, "Works", "", None, None, None, None),
    (3, "Strip out old units", "Contractor", 21, None, 3, 0.0),
    (3, "Electrics and plumbing", "Contractor", 24, None, 4, 0.0),
    (3, "Fit units and worktop", "Contractor", 28, 39, None, 0.0),
    (3, "Tiling and paint", "Me", 42, None, 4, 0.0),
    (2, "Sign-off", "", None, None, None, None),
    (3, "Snagging list", "Me", 48, None, 2, 0.0),
    (3, "Final payment", "Me", 51, None, 0, 0.0),

    (1, "Tax Return", "", None, None, None, None),
    (2, "Gather receipts and statements", "Me", 5, None, 10, 0.35),
    (2, "Book accountant call", "Me", 12, None, 1, 0.0),
    (2, "Review draft return", "Me", 25, None, 3, 0.0),
    (2, "File it", "Me", 33, None, 0, 0.0),

    (1, "Home Lab Migration", "", None, None, None, None),
    (2, "Back up the old NAS", "Me", 3, None, 2, 1.0),
    (2, "Rack and cable new box", "Me", 14, 18, None, 0.2),
    (2, "Move services across", "Me", 19, None, 8, 0.0),
    (2, "Decommission old hardware", "Me", None, None, None, None),
]

PROJECT_TITLE = "My Projects"


def holidays(project_start):
    """A couple of non-working days inside the sample's date range, so the
    scheduler visibly steps over them."""
    import datetime as dt
    return [project_start + dt.timedelta(days=17),
            project_start + dt.timedelta(days=45)]
