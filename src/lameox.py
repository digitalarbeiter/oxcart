#!/usr/bin/env python3
# pylint: disable=no-member,import-error,invalid-name,line-too-long
"""OpenXchange command line client for contacts and calendar.
"""
import codecs
import datetime
import os
import re
import stat

import click
import colorful as cf
import pytz

import oxcart


def read_credentials():
    """ Read credentials from config. """
    token_path = os.environ.get("HOME") + "/.config/oxcart/token"
    mode = stat.S_IMODE(os.stat(token_path).st_mode)
    if mode != 0o600:
        raise PermissionError(f"Token file must have permissions 0600: {token_path}")
    with open(token_path, encoding="utf8") as token_file:
        token = codecs.encode(token_file.read(), "rot13").strip()
    username, _, password = token.partition("|")
    return username, password



def clense(s):
    """ Strip weird characters. TODO: should use unicode? """
    return "".join(c for c in s if ord(c) < 10000)


def date_time(date_time_input):
    """ Try to convert whatever we get into a datetime. """
    if isinstance(date_time_input, datetime.datetime):
        return date_time_input
    if isinstance(date_time_input, datetime.date):
        return datetime.datetime(date_time_input.year, date_time_input.month, date_time_input.day)
    try:
        return datetime.datetime.strptime(date_time_input, "%Y-%m-%dT%H:%M")
    except:  # pylint: disable=bare-except
        pass
    try:
        return datetime.datetime.strptime(date_time_input, "%Y-%m-%d %H:%M")
    except:  # pylint: disable=bare-except
        pass
    return datetime.datetime.strptime(date_time_input, "%Y-%m-%d")


def get_ox_server_params(ctx):
    """ OpenXchange server params. """
    username, password = read_credentials()
    return {
        "base_url": ctx.obj["server"],
        "debug": ctx.obj["debug"],
        #"verbose": ctx.obj["verbose"],
        "username": username,
        "password": password,
    }


@click.group()
@click.option("--debug", is_flag=True)
@click.option("--verbose", is_flag=True)
@click.option("--server", help="OX server Ajax API URL", show_default=True, default="https://office.mailbox.org/ajax")
@click.pass_context
def cli(ctx, debug, verbose, server):
    """ OpenExchange (OX) command line client. """
    ctx.ensure_object(dict)
    ctx.obj["debug"] = debug
    ctx.obj["verbose"] = verbose
    ctx.obj["server"] = server


@cli.group()
@click.pass_context
def calendar(ctx):  # pylint: disable=unused-argument
    """ OX Calendar related commands. """


@calendar.command()
@click.option(
    "--start",
    help="start date (default: today)",
    type=date_time,
    default=datetime.date.today(),
)
@click.option(
    "--end",
    help="end date (default: the following 7 days)",
    type=date_time,
    default=datetime.date.today()+datetime.timedelta(days=7),
) # pylint: disable=redefined-builtin
@click.pass_context
def list(ctx, start, end):
    """ List all calendar appointments between start and end date. """
    with oxcart.Server(**get_ox_server_params(ctx)) as ox:
        appointments = oxcart.Appointments(
            ox,
            start=date_time(start),
            end=date_time(end),
        )
        click.echo(cf.cyan("All calendars:"))
        for folder_id, cal in sorted(appointments.calendars.items()):
            click.echo(f"{cf.green(cal)} ({folder_id})")
        click.echo(f"Appointments from {start} to {end}")
        for appt in appointments:
            click.echo(str(appt))


@calendar.command()
@click.option("--pattern", help="appointment title pattern")
@click.pass_context
def search(ctx, pattern):
    """ Search for calendar appointments. """
    with oxcart.Server(**get_ox_server_params(ctx)) as ox:
        appointments = oxcart.Appointments(
            ox,
            pattern=pattern,
        )
        click.echo(f"Appointments matching {pattern}")
        for appt in appointments:
            click.echo(appt)


@calendar.command()
@click.option("--title", help="appointment title", prompt=True, required=True)
@click.option("--location", help="location of appointment (default: none)", prompt=True)
@click.option("--notes", help="notes for the appointment (default: none)", prompt=True)
@click.option(
    "--calendar",
    help="calendar for the appointment (default: the one calendar, if it exists)",
    type=int,
    prompt=True,
)
@click.option("--start", help="start date of the appointment", type=date_time, required=True, prompt=True)
@click.option("--end", help="end date of the appointment", type=date_time, required=True, prompt=True)
@click.pass_context
def create(ctx, title, start, end, location, notes, calendar):
    """ Create an appointment. """
    with oxcart.Server(**get_ox_server_params(ctx)) as ox:
        appointments = oxcart.Appointments(
            ox,
            pattern="very rare appointment title with no matches (i hope)",
        )
        default_calendar = sorted(appointments.calendars.items())[0] # lowest calendar id
        print("default calendar:", default_calendar)
        meeting = oxcart.Appointment(
            calendar=calendar or default_calendar[0],
            title=title,
            location=location,
            notes=notes,
            start=date_time(start),
            end=date_time(end),
            entire_day=False,
            recurrence=oxcart.OxRecurrence.Once(),
        )
        meeting = appointments.add(meeting, allow_conflicts=True)
    click.echo(f"add appointment {title}")


def parse_owa_headers_de_DE(header):
    """ German (de_DE) OWA header line structure:
        (title) (weekday) (date) (time) - (time)(location)
        AuSu-Daily Do 28.07.2022 10:30 - 11:00Gather AuSu-Tisch
    """
    title, _weekday, start_day, start_time, end_time, location = re.match(
        r"^(.*?) (\S+) (\d\d.\d\d.\d\d\d\d) (\d\d:\d\d) - (\d\d:\d\d)(.*)$",
        header,
    ).groups()
    start_date = datetime.datetime.strptime(start_day+" "+start_time, "%d.%m.%Y %H:%M")
    end_date = datetime.datetime.strptime(start_day+" "+end_time, "%d.%m.%Y %H:%M")
    return title, start_date, end_date, location


PARSE_OWA_HEADERS = {
    "de_DE": parse_owa_headers_de_DE,
}


@calendar.command()
@click.option("--folder", help="calendar folder for the appointment (default: the one calendar, if it exists)", type=int)
@click.option("--locale", help="OWA locale (for parsing date/time)", default="de_DE")
@click.option("--list-locales", help="List supported OWA locales", is_flag=True)
@click.option("--yes/-y", help="auto-create appointment without confirmation prompt", is_flag=True)
@click.option("--timezone", help="time zone for appointment date/time (default: system tz)", default=None)
@click.argument("file", type=click.File())
@click.pass_context
def paste_owa(ctx, folder, file, locale, list_locales, yes, timezone):
    """ Create an appointment from OWA copy/paste.

        To parse the OWA header, the locale is needed to recognize the dates.
        Currently there's only a parser for German OWA settings (leading weekday,
        mm.dd.yyyy date format, 24h clock). To extend, write a header parser for
        the desired locale, and put it into PARSE_OWA_HEADERS.
    """
    if list_locales:
        click.echo("Avaliable OWA locales:")
        for loc in sorted(PARSE_OWA_HEADERS.keys()):
            click.echo(f"    * {loc}")
        return

    ox = ctx.obj["ox"]
    contents = [clense(line) for line in file]
    header = contents[0].strip()
    title, start_date, end_date, location = PARSE_OWA_HEADERS[locale](header)
    if len(contents) > 1 and contents[1].strip() != "":
        click.echo(f"{cf.yellow('second line should be empty:')} {contents[1]}")
    if len(contents) > 2:
        notes = "\n".join(line.strip() for line in contents[2:])
    else:
        notes = None
    create_appointment(ox, yes, folder, title, start_date, end_date, timezone, location, notes)


@calendar.command()
@click.option("--folder", help="calendar folder for the appointment (default: the one calendar, if it exists)", type=int)
@click.option("--locale", help="OWA locale (for parsing date/time)", default="de_DE")
@click.option("--list-locales", help="List supported OWA locales", is_flag=True)
@click.option("--yes/-y", help="auto-create appointment without confirmation prompt", is_flag=True)
@click.option("--timezone", help="time zone for appointment date/time (default: system tz)", default=None)
@click.argument("file", type=click.File())
@click.pass_context
def paste_office365_de(ctx, folder, file, locale, list_locales, yes, timezone):
    """ Create an appointment from Office 365 copy/paste.

        To parse the Office 365 header, the locale is needed to recognize the dates.

        German examples:

        Follow-Up: APIv2-Abschaltung
        Do, 2022-08-25 14:00 – 15:00
        https://solute.whereby.com/ausu

        Team-Connection
        Fr, 2022-08-26 13:30 – 14:00
        Serie
        https://solute.whereby.com/ausu
    """
    SERIES = {
        "de_DE": "Serie",
        "en_US": "Series",
    }
    ox = ctx.obj["ox"]
    contents = [clense(line).strip() for line in file]
    contents = [line for line in contents if line]
    title = contents[0]
    if locale == "de_DE":
        _weekday, start_day, start_time, end_time = re.match(
            r"^(\S+), (\d\d\d\d-\d\d-\d\d) (\d\d:\d\d) – (\d\d:\d\d)$",
            contents[1],
        ).groups()
        start_date = datetime.datetime.strptime(start_day+" "+start_time, "%Y-%m-%d %H:%M")
        end_date = datetime.datetime.strptime(start_day+" "+end_time, "%Y-%m-%d %H:%M")
    else:
        # TODO: more date locales; even the German one is weird...
        raise ValueError(f"cannot handle dates for locale {locale}")
    if contents[2] == SERIES[locale]:
        location = contents[3] if len(contents) > 3 else "(somewhere)"
    else:
        location = contents[2] if len(contents) > 2 else "(somewhere)"
    notes = None
    create_appointment(ox, yes, folder, title, start_date, end_date, timezone, location, notes)


def create_appointment(ox, yes, folder, title, start_date, end_date, timezone, location, notes):
    click.echo(
        f"{cf.cyan('appointment from copy/paste:')} {title} {cf.cyan('from')} "
        f"{start_date} {cf.cyan('to')} {end_date} {cf.cyan('at')} {location}"
    )
    if notes:
        click.echo(f"{cf.cyan('notes')}:\n{notes}")
    # Time zones with OX are weird. Even when given the time zone for start and
    # end time, we have to adjust start and end time by the offset of the time
    # zone against UTC. The OX docs are a bit thin here; I just tinkered with
    # the OX API until it seemed to work :-/
    # See section 3. in the docs:
    # https://documentation.open-xchange.com/components/middleware/http/7.10.1/index.html
    if not timezone:
        timezone = open("/etc/timezone").read().strip()
    tz = pytz.timezone(timezone)
    time_displacement = pytz.utc.localize(start_date) - tz.localize(start_date)
    if yes or click.prompt(f"{cf.cyan('create appointment? [y/n]')}").lower() == "y":
        appointment = oxcart.OxAppointment(
            id=None,
            folder=folder,
            title=title,
            start_date=start_date + time_displacement,
            end_date=end_date + time_displacement,
            timezone=timezone,
            full_time=False,
            location=location,
            note=notes,
            recurrence=None,
            raw=None,
        )
        ox.calendar.create(appointment)
        click.echo(f"{cf.green('appointment created.')}")
    else:
        click.echo(f"{cf.yellow('appointment not created.')}")


if __name__ == "__main__":
    cli(obj={})
