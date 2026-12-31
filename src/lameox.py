#!/usr/bin/env python3
# pylint: disable=no-member,import-error,invalid-name,line-too-long,fixme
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


def pytz_timezone(tz):
    """ Return matching pytz timezone or None. """
    return pytz.timezone(tz) if tz else None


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
    type=oxcart.date_time,
    default=datetime.date.today(),
)
@click.option(
    "--end",
    help="end date (default: the following 7 days)",
    type=oxcart.date_time,
    default=datetime.date.today()+datetime.timedelta(days=7),
)
@click.pass_context
def list(ctx, start, end):  # pylint: disable=redefined-builtin
    """ List all calendar appointments between start and end date. """
    with oxcart.Server(**get_ox_server_params(ctx)) as ox:
        appointments = oxcart.Appointments(
            ox,
            start=oxcart.date_time(start),
            end=oxcart.date_time(end),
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
@click.option("--calendar", help="calendar for the appointment (default: first cal. folder)", type=int, default=None, prompt=True)
@click.option("--start", help="start date of the appointment", type=oxcart.date_time, required=True, prompt=True)
@click.option("--end", help="end date of the appointment", type=oxcart.date_time, required=True, prompt=True)
@click.option("--timezone", help="time zone for appointment date/time (default: system tz)", type=pytz_timezone, default=None)
@click.option("--yes/-y", help="auto-create appointment without confirmation prompt", is_flag=True)
@click.pass_context
def create(ctx, title, start, end, location, notes, timezone, calendar, yes):  # pylint: disable=too-many-arguments,too-many-positional-arguments,redefined-outer-name
    """ Create an appointment. """
    with oxcart.Server(**get_ox_server_params(ctx)) as ox:
        create_appointment(
            ox=ox,
            yes=yes,
            folder=calendar,
            title=title,
            start_date=oxcart.date_time(start),
            end_date=oxcart.date_time(end),
            timezone=timezone,
            location=location,
            notes=notes,
        )


@calendar.command()
@click.option("--calendar", help="calendar for the appointment (default: first cal. folder)", type=int, default=None)
@click.option("--timezone", help="time zone for appointment date/time (default: system tz)", type=pytz_timezone, default=None)
@click.option("--yes/-y", help="auto-create appointment without confirmation prompt", is_flag=True)
@click.argument("file", type=click.File())
@click.pass_context
def paste_owa_de(ctx, calendar, timezone, yes, file):  # pylint: disable=too-many-locals,redefined-outer-name
    """ Create an appointment from OWA copy/paste.

        To parse the OWA header, the locale is needed to recognize the dates.
        Currently there's only a parser for German OWA settings (leading weekday,
        mm.dd.yyyy date format, 24h clock). To extend, write a header parser for
        the desired locale, and put it into PARSE_OWA_HEADERS.
    """
    ox = ctx.obj["ox"]
    contents = [clense(line) for line in file]
    header = contents[0].strip()
    # German (de_DE) OWA header line structure:
    # (title) (weekday) (date) (time) - (time)(location)
    # AuSu-Daily Do 28.07.2022 10:30 - 11:00Gather AuSu-Tisch
    title, _weekday, start_day, start_time, end_time, location = re.match(
        r"^(.*?) (\S+) (\d\d.\d\d.\d\d\d\d) (\d\d:\d\d) - (\d\d:\d\d)(.*)$",
        header,
    ).groups()
    start_date = f"{start_day} {start_time}"
    end_date   = f"{start_day} {end_time}"
    if len(contents) > 1 and contents[1].strip() != "":
        click.echo(f"{cf.yellow('second line should be empty:')} {contents[1]}")
    if len(contents) > 2:
        notes = "\n".join(line.strip() for line in contents[2:])
    else:
        notes = None
    create_appointment(
        ox=ox,
        yes=yes,
        folder=calendar,
        title=title,
        start_date=start_date,
        end_date=end_date,
        timezone=timezone,
        location=location,
        notes=notes,
    )


@calendar.command()
@click.option("--calendar", help="calendar for the appointment (default: first cal. folder)", type=int, default=None)
@click.option("--timezone", help="time zone for appointment date/time (default: system tz)", type=pytz_timezone, default=None)
@click.option("--yes/-y", help="auto-create appointment without confirmation prompt", is_flag=True)
@click.argument("file", type=click.File())
@click.pass_context
def paste_office365_de(ctx, calendar, timezone, yes, file):  # pylint: disable=too-many-locals,redefined-outer-name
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
    contents = [clense(line).strip() for line in file]
    contents = [line for line in contents if line]
    title = contents[0]
    _weekday, start_day, start_time, end_time = re.match(
        r"^(\S+), (\d\d\d\d-\d\d-\d\d) (\d\d:\d\d) – (\d\d:\d\d)$",
        contents[1],
    ).groups()
    start_date = f"{start_day} {start_time}"
    end_date   = f"{start_day} {end_time}"
    if len(contents) > 2 and contents[2] == "Serie":
        location = contents[3] if len(contents) > 3 else "(somewhere)"
    else:
        location = contents[2] if len(contents) > 2 else "(somewhere)"
    notes = None
    with oxcart.Server(**get_ox_server_params(ctx)) as ox:
        create_appointment(
            ox=ox,
            yes=yes,
            folder=calendar,
            title=title,
            start_date=start_date,
            end_date=end_date,
            timezone=timezone,
            location=location,
            notes=notes,
        )


def create_appointment(*, ox, yes, folder, title, start_date, end_date, timezone, location, notes):  # pylint: disable=too-many-arguments
    """ Actually create OX appointment on server. """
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
    appointments = oxcart.Appointments(
        ox,
        pattern="very rare appointment title with no matches (i hope)",
    )
    default_calendar = sorted(appointments.calendars.items())[0] # lowest calendar id
    appointment = oxcart.Appointment(
        calendar=folder or default_calendar[0],
        title=title,
        location=location,
        notes=notes,
        start=oxcart.date_time(start_date, timezone),
        end=oxcart.date_time(end_date, timezone),
        timezone=timezone,
        entire_day=False,
        recurrence=oxcart.OxRecurrence.Once(),
    )
    if yes or click.prompt(f"{cf.cyan('create appointment? [y/n]')}").lower() == "y":
        meeting = appointments.add(appointment, allow_conflicts=True)
        click.echo(f"{cf.green('appointment created:')} {meeting.title}")
    else:
        click.echo(f"{cf.yellow('appointment not created.')}")


if __name__ == "__main__":
    cli(obj={})  # pylint: disable=no-value-for-parameter
