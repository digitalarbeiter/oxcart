#!/usr/bin/env python3
""" oxcart usage demo script. """
# pylint: disable=invalid-name,unused-variable,unused-import,no-member
import codecs
import datetime as dt
import time

import oxcart

def print_appointments(header, appointments):
    """ ... """
    print(header)
    for appt in appointments:
        print(appt)
    print("")


def cli():
    """ ... """
    with oxcart.Server(
        "https://office.mailbox.org/ajax",
        "schemitz@mailbox.org",
        codecs.decode("dhv7Knvq", "rot13"),
        debug=True,
    ) as ox:
        start = dt.datetime(year=2023, month=7, day=31)
        end = dt.datetime(year=2023, month=8, day=5)
        start = dt.datetime(year=2023, month=8, day=20)
        end = dt.datetime(year=2023, month=8, day=30)
        appointments = oxcart.Appointments(ox, start=start, end=end)
        print("Calendars:", appointments.calendars)
        print_appointments("Appointments before:", appointments)
        meeting = oxcart.Appointment(
            id=None,
            calendar=26,
            title="Oxcart Review",
            location="Desk",
            start=dt.datetime(year=2023, month=8, day=25, hour=10, minute=0),
            end=dt.datetime(year=2023, month=8, day=25, hour=10, minute=30),
            entire_day=False,
            recurrence=oxcart.OxRecurrence.Once(),
        )
        #meeting = appointments.add(meeting, allow_conflicts=True)
        #time.sleep(5)
        #appointments.refresh()
        #print_appointments("appointments after add:", appointments)
        #appointments.delete(meeting)
        #print_appointments("appointments after delete:", appointments)


cli()
