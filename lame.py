#!/usr/bin/env python3
""" oxcart usage demo script. """
# pylint: disable=invalid-name,unused-variable,unused-import,no-member
import codecs
import datetime as dt
import time

import oxcart

def print_objects(header, objects):
    """ ... """
    print(header)
    for o in objects:
        print(o)
    print("")


def cli_appointments():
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
        print_objects("Appointments before:", appointments)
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
        meeting = appointments.add(meeting, allow_conflicts=True)
        time.sleep(5)
        appointments.refresh()
        print_objects("appointments after add:", appointments)
        appointments.delete(meeting)
        print_objects("appointments after delete:", appointments)


def cli_contacts():
    """ Showcase contacts API. """
    with oxcart.Server(
        "https://office.mailbox.org/ajax",
        "schemitz@mailbox.org",
        codecs.decode("dhv7Knvq", "rot13"),
        debug=True,
    ) as ox:
        contacts = oxcart.Contacts(ox, addressbook=27)
        print_objects("Contacts:", contacts)
        contact = oxcart.Contact(
            addressbook=27,
            last_name="Schlumpf",
            first_name="Papa",
            cellphone="+491234567890",
            company="Bad Company",
            business_address=oxcart.Address(
                "business",
                street="Alfred-E.-Neuman-Weg 1",
                city="Mannheim",
                state="Baden",
                postal_code="72800",
                country="Deutschland",
            ),
        )
        print(str(contact))
        contact = contacts.add(contact)
        contacts.refresh()
        print_objects("Contacts with new one:", contacts)
        contacts.delete(contact)
        contacts.refresh()
        print_objects("Contacts without new one:", contacts)


cli_contacts()
