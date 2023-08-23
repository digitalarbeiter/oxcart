"""
oxcart OpenXchange Python client library.
"""
# pylint: disable=invalid-name,fixme

from dataclasses import dataclass
import datetime as dt
from enum import IntEnum
import json
import time
from typing import List
import urllib

import colorful as cf  # pylint: disable=import-error
import pytz  # pylint: disable=import-error
import requests


def system_timezone():
    """ Timezone as configured on this system. """
    return open("/etc/timezone").read().strip()


class OXError(Exception):
    """Any OpenXchange error. """
    def __init__(self, user, url, *, post_data=None, response):
        # response is something like this: {
        #    'error': 'Your session expired. Please login again.',
        #    'error_params': ['b023e74cd29b40a0bc8348334a84d2ea'],
        #    'categories': 'TRY_AGAIN',  # may also be list of str
        #    'category': 4,
        #    'code': 'SES-0203',
        #    'error_id': '82558447-5082714',
        #    'error_desc': 'Your session b023e7a expired. Please start a new browser session.',
        # }
        super().__init__()
        self.user = user
        self.url = url
        self.post_data = post_data
        self.error = response["error"]
        self.error_id = response["error_id"]
        self.response = response

    def __str__(self):
        result = []
        result.append(f"OXError({self.user}@{self.url}")
        if self.post_data:
            result.append("Request data:")
            result.append(json.dumps(self.post_data, indent=4, sort_keys=True))
        result.append("OpenXchange full response:")
        result.append(json.dumps(self.response, indent=4, sort_keys=True))
        return "\n".join(result)


class Inspector:
    """ Represent an OpenXchange object visually, for easier develpment. """
    # FIXME: inherit dict, maybe?

    def __init__(self, **kwargs):
        self.data = kwargs

    def __str__(self):
        return json.dumps(self.data, indent=4, sort_keys=True)

    def __len__(self):
        return len(self.data)

    def __contains__(self, key):
        return key in self.data

    def __getitem__(self, key):
        return self.data[key]

    @staticmethod
    def from_ox(resp):
        """ Build Inspector from OpenXchange response. """
        return Inspector(**resp)


def nop(*args, **kwargs):  # pylint: disable=unused-argument, missing-function-docstring
    pass


class User:
    """ OpenXchange User. """
    def __init__(self, *, username, user_id, locale):
        self.username = username
        self.user_id = user_id
        self.locale = locale

    def __str__(self):
        return self.username

    @staticmethod
    def from_ox(resp):
        """ Construct User from OpenXchange response. """
        return User(
            username=resp["user"],
            user_id=resp["user_id"],
            locale=resp["locale"],
        )


class Server:
    """ OpenXchange server session.

        This will create the server connection you need for all sorts of
        OpenXchange operations, like reading of creating appointments etc.
        You probably only ever pass instances of this to other oxcart
        classes, and not use its functions directly.

        It's best to use this like other resources with the `with` statement:

            with oxcart.Server(...) as ox:
                appointments = oxcart.Appointments(ox, ...)

        This will automatically log out of OpenXchange when done.
    """
    def __init__(self, base_url, username, password, *, debug=False, info=True):
        """ Create a server session.

            Parameters:
             - base_url (str): OpenXchange AJAX endpoint, e.g. https://office.mailbox.org/ajax
             - username, password (str): login data.
             - debug, info (bool): control output verbosity.
        """
        # Documentation on OX login process:
        # https://documentation.open-xchange.com/7.10.3/middleware/login_and_sessions/session_lifecycle.html
        self.debug = print if debug else nop
        self.info = print if info else self.debug
        self._base_url = base_url
        self._session_id = None
        self._session = requests.Session()
        resp = self.post(
            "/login",
            params={
                "action": "login",
                "client": "open-xchange-oxcart",
                "staySignedIn": True,
            },
            data={
                "name": username,
                "password": password,
            }
        )
        # response looks like this (plus some cookies): {
        #     "session":"f0fb8c2565cf46edbb4c728072a98187",
        #     "user":"schemitz@mailbox.org",
        #     "user_id":3,
        #     "context_id":7667555,
        #     "locale":"de_DE",
        # }
        assert resp["user"] == username, f"Wrong user: {resp}"
        self._session_id = resp["session"]
        self.user = User.from_ox(resp)
        self.info(cf.green(f"logged in as {self.user}"))

    def __str__(self):
        return f"{self.user}@{self._base_url}"

    def __enter__(self):
        return self

    def __exit__(self, _, __, ___):
        self.logout()

    def logout(self):
        """ Log out of OpenXchange server.

            This happens automatically when using the server connection
            with the `with` keyword.
        """
        if not self._session:
            raise ValueError("Not logged in.")
        self.get(
            "/login",
            params={
                "action": "logout",
            }
        )
        self.info(cf.green(f"logged out {self.user}"))
        self._session = None
        self._session_id = None
        self.user = None

    def post(self, url, *, params, data): # pylint: disable=invalid-name
        """ HTTP POST request to OpenXchange server. """
        return self._request("POST", url, params=params, data=data)

    def put(self, url, *, params, data): # pylint: disable=invalid-name
        """ HTTP PUT request to OpenXchange server. """
        return self._request("PUT", url, params=params, json=data)

    def get(self, url, *, params): # pylint: disable=invalid-name
        """ HTTP GET request to OpenXchange server. """
        return self._request("GET", url, params=params, json=None)

    def _request(self, method, url, *, params=None, data=None, json=None):  # pylint: disable=redefined-outer-name
        if not params:
            params = {}
        if self._session_id:
            params["session"] = self._session_id
        url = f"{self._base_url}{url}"
        if params:
            url += "?" + urllib.parse.urlencode(params)
        self.debug(f"{cf.cyan(method)} {cf.blue(url)} {data or json}")
        req = {
            "method": method,
            "url": url,
        }
        if data:
            req["data"] = data
        if json:
            req["json"] = json
        resp = None
        while not resp:
            resp = self._session.request(**req)
            if resp.status_code != 200:
                self.info(
                    cf.red(str(resp.status_code)),
                    f"HTTP {method} {url} data={data}",
                    cf.red(resp.content),
                )
                resp.raise_for_status()
            self.debug(cf.cyan("    response:"), resp.text)  # resp.cookies
            if not resp.text:
                return None
            resp = resp.json()
            if "error" in resp:
                if resp.get("categories") != "TRY_AGAIN":
                    self.info(f"HTTP {method} {url} data={data}", cf.red(resp["error_desc"]))
                    raise OXError(self.user, url, post_data=data, response=resp)
                self.info(cf.yellow("TRY_AGAIN in 1 second"))
                time.sleep(1)
                resp = None
        if "data" in resp:
            return resp["data"]
        return resp


class Folders:
    """ OpenXchange Folders access. """
    def __init__(self, ox, *, type, access=None): # pylint: disable=redefined-builtin
        """ access = ["public", "private"]
            type = ["calendar", "contacts", ...] TODO
        """
        if access is None:
            access = ["public", "private"]
        self.ox = ox
        resp = self.ox.get(
            "/folders",
            params={"action": "allVisible", "columns": "1,2,3,4,100,102", "content_type": type},
        )
        self.items = []
        for acc in access:
            self.items.extend(resp.get(acc, []))
        self.pos = None

    def __iter__(self):
        self.pos = 0
        return self

    def __next__(self):
        if self.pos is None:
            raise StopIteration
        item = self[self.pos]
        self.pos += 1
        if self.pos >= len(self.items):
            self.pos = None
        return item

    def __len__(self):
        return len(self.items)

    def __getitem__(self, idx):
        folder_id = self.items[idx][0]
        resp = self.ox.get("/folders", params={"action": "get", "id": folder_id})
        return Inspector.from_ox(resp)  # TODO: figure out what folders are for


class OxRecurrenceInterval(IntEnum):
    """ Appointment recurrence interval options. """
    NONE = 0
    DAILY = 1
    WEEKLY = 2
    MONTHLY = 3
    YEARLY = 4


@dataclass
class OxRecurrence:
    """ Appointment recurrence settings. """
    id: str
    interval: OxRecurrenceInterval
    start: dt.datetime
    end: dt.datetime
    days: list
    # TODO sequence

    def to_ox(self):
        """ Convert to internal OpenXchange format. """
        ox = {
            "recurrence_type": int(self.interval),
        }
        if self.interval >= OxRecurrenceInterval.WEEKLY:
            ox.days = sum(2**((n+1)%7) for n in self.days)
        # TODO all the rest of it
        return ox

    @staticmethod
    def Once():
        """ Recurrance: once factory. """
        return OxRecurrence(
            id=None,
            interval=OxRecurrenceInterval.NONE,
            start=None,
            end=None,
            days=[],
        )

    @staticmethod
    def Daily(start, end):
        """ Recurrance: daily factory. """
        return OxRecurrence(
            id=None,
            interval=OxRecurrenceInterval.DAILY,
            start=start,
            end=end,
            days=[],
        )

    @staticmethod
    def Weekly(start, end, days):
        """ Recurrance: weekly factory. """
        return OxRecurrence(
            id=None,
            interval=OxRecurrenceInterval.WEEKLY,
            start=start,
            end=end,
            days=days,
        )

    @staticmethod
    def from_ox(resp):
        """ Convert OpenXchange internal representation to OxRecurrance. """
        # In Python datetime, Monday is 0 and Sunday is 6.
        # (Source: https://docs.python.org/3/library/datetime.html#datetime.datetime.weekday)
        # In OpenXchange, bit 0 [is] indicating sunday.
        # (Source: https://documentation.open-xchange.com/components/middleware/http/7.10.1/index.html#!/Calendar/createAppointment_0) pylint: disable=line-too-long
        if resp["recurrence_type"] == OxRecurrenceInterval.NONE:
            return None

        # Example data, retrieved from mailbox.org OX API:
        #
        # Daily recurrence:
        #    "recurrence_type":1,
        #    "interval":1,
        #    "occurrences":10,
        #    "recurrence_id":10,
        #    "recurrence_start":"1656633600000",
        #
        # Weekly recurrence, with days (4 = bit 3 = tuesday):
        #    'recurrence_type':2,
        #    'days':4,
        #    'interval':1,
        #    'recurrence_id':5,
        #    'recurrence_start':'1655769600000',
        days = []
        if resp["recurrence_type"] > int(OxRecurrenceInterval.DAILY):
            for n in range(0, 7):
                if resp["days"] & (1 << n):
                    days.append((n+6)%7)  # correct to Python style weekday (Monday=0)
        return OxRecurrence(
            id=resp["id"],
            interval=OxRecurrenceInterval(resp["recurrence_type"]),
            start=dt.datetime.fromtimestamp(int(resp["recurrence_start"])/1000, tz=dt.timezone.utc),  # FIXME is there pytz.utc?
            days=days,
        )


class Confirmation(IntEnum):
    """ Participant confirmation status. """
    NONE = 0
    ACCEPTED = 1
    DECLINED = 2
    TENTATIVE = 3


class ParticipantType(IntEnum):
    """ Participant user type. """
    THIS_USER = 0
    USER = 1
    USER_GROUP = 2
    RESOURCE = 3
    RESOURCE_GROUP = 4
    EXTERNAL_USER = 5


class Participant:
    """ Appointment Participant. """
    def __init__(
        self,
        *,
        id: int=None,
        type: ParticipantType,
        mail: str,
        name: str=None,
        confirmation_status: Confirmation=Confirmation.NONE,
        confirmation_message: str=None,
    ): # pylint: disable=redefined-builtin
        self.id = id
        self.type = type
        self.name = name
        self.mail = mail
        self.confirmation_status = confirmation_status
        self.confirmation_message = confirmation_message

    def __str__(self):
        return f"{self.name} <{self.mail}> ({str(self.type)}, {str(self.confirmation_status)})"

    @staticmethod
    def from_ox(resp):
        """ Participants from OpenXchange response. """
        participants = []
        for conf in resp.get("confirmations", []):
            participants.append(Participant(
                id=None,
                type=ParticipantType(conf["type"]),
                name=conf["display_name"],
                mail=conf["mail"],
                confirmation_status=Confirmation(conf["status"]),
                confirmation_message=conf.get("message"),
            ))
        return participants


class Appointment: # pylint: disable=too-many-instance-attributes
    """ OpenXchange Appointment. """
    def __init__(
        self,
        *,
        id: int=None, # pylint: disable=redefined-builtin
        title: str,
        calendar: int,
        start: dt.datetime,
        end: dt.datetime,
        entire_day: bool=False,
        timezone: str=None,
        location: str=None,
        notes: str=None,
        recurrence: OxRecurrence=None,
        organizer: str=None,
        participants: List[Participant]=None,
    ):
        self.id = id
        self.title = title
        self.calendar = calendar
        self.start = start
        self.end = end
        self.timezone = timezone or system_timezone()
        self.entire_day = entire_day
        self.location = location
        self.notes = notes
        self.recurrence = recurrence or OxRecurrence.Once()
        self.organizer = organizer
        self.participants = participants or []
        self._ox_object = None  # for debugging purposes

    def __str__(self):
        return f"{self.start:%Y-%m-%d %H:%M} - {self.end:%Y-%m-%d %H:%M} ({self.timezone}): {self.title}\n{self.location}\n{', '.join(str(p) for p in self.participants)}\n{self.notes}\n{self._ox_object}" # pylint: disable=line-too-long

    def to_ox(self):
        """ Convert to internal OpenXchange representation. """
        ox = {
            "title": self.title,
            "folder_id": self.calendar,
            "start_date": int(self.start.strftime("%s")) * 1000,
            "end_date": int(self.end.strftime("%s")) * 1000,
            "timezone": self.timezone,
            "full_time": self.entire_day or False,
        }
        if self.id:
            ox["id"] = self.id # new appointment might not have one yet
        if self.location:
            ox["location"] = self.location
        if self.notes:
            ox["note"] = self.notes
        ox.update(self.recurrence.to_ox())
        return ox

    @staticmethod
    def from_ox(resp):
        """ Convert from internal OpenXchange representation. """
        # OX times are weird: the start_date is a timestamp that when converted
        # to UTC is the start %H:%M but in the given time zone o_O
        #
        # Example: in the web interface, create an appointment from 13:00-14:00
        # local time. For me, that would be CEST = UTC-2h. This appointment will
        # sync correctly to your phone, reminder will be at 13:00 CEST.
        # However, the start_date in the OX response is a timestamp for 13:00
        # *UTC*, times 1000 (so, milliseconds; for whatever reason).
        #
        # Further fields:
        #    alarm: int   Minutes of advance notice
        #    color_label: int   Color code
        #    private_flag: bool
        #    shown_as: int  NO IDEA
        #    number_of_attachments: int
        #
        # Recurrance; example: daily appointment:
        #{
        #    "recurrence_type":1,
        #    "interval":1,
        #    "occurrences":10,
        #    "sequence":0,
        #    "recurrence_id":10,
        #    "recurrence_start":"1656633600000",
        #}
        timezone = resp["timezone"]
        start = dt.datetime.fromtimestamp(resp["start_date"]/1000, tz=pytz.utc)
        start = start.replace(tzinfo=pytz.timezone(timezone))
        end = dt.datetime.fromtimestamp(resp["end_date"]/1000, tz=pytz.utc)
        end = end.replace(tzinfo=pytz.timezone(timezone))
        appointment = Appointment(
            id=resp["id"],
            calendar=resp["folder_id"],
            title=resp["title"],
            start=start,
            end=end,
            entire_day=resp.get("full_time"),
            timezone=timezone,
            location=resp.get("location", None),
            notes=resp.get("note", None),
            recurrence=OxRecurrence.from_ox(resp),
            participants=Participant.from_ox(resp),
            organizer=resp["organizer"],
        )
        appointment._ox_object = resp # pylint: disable=protected-access
        return appointment


class Appointments:
    """ Appointments. """
    def __init__(self, ox, *, start: dt.datetime=None, end: dt.datetime=None, pattern: str=None):
        if bool(start and end) == bool(pattern):  # functionally an XOR
            raise ValueError(f"Must specify EITHER start/end OR pattern but got: {start}/{end} and {pattern}") # pylint: disable=line-too-long
        self.ox = ox
        self.calendars = {}
        for folder in Folders(ox, type="calendar", access=["public", "private"]):
            self.calendars[int(folder["id"])] = folder["title"]
        self._config = {"start": start, "end": end, "pattern": pattern}
        self._appointments = []  # (appointment_id, folder_id) tuples
        self._ptr = None
        self.refresh()

    def refresh(self):
        """ Refresh view on appointments. """
        if self._config["pattern"]:
            params = {
                "action": "search",
                "columns": "1,20",
            }
            data = {
                "pattern": self._config["pattern"],
            }
            self._appointments = list(self.ox.put("/calendar", params=params, data=data))
            self._ptr = 0
        else:
            params = {
                "action": "all",
                "columns": "1,20",
                "start": int(self._config["start"].strftime("%s")) * 1000,
                "end": int(self._config["end"].strftime("%s")) * 1000,
            }
            self._appointments = list(self.ox.get("/calendar", params=params))
            self._ptr = 0

    def __iter__(self):
        self._ptr = 0
        return self

    def __next__(self):
        if self._ptr < len(self._appointments):
            appointment = self.get(self._appointments[self._ptr])
            self._ptr += 1
            return appointment
        raise StopIteration

    def __len__(self):
        return len(self._appointments)

    def add(self, appointment, *, allow_conflicts=True):
        """ Add an appointment, and return it.

            The returned appointment has an ID and all the other server-side
            fields, so it's best to discard the input appointment. Recommended
            use is thus:

                appt = appointments.add(appt, allow_conflicts=...)

        """
        appointment = appointment.to_ox()
        assert appointment["folder_id"] in self.calendars
        if allow_conflicts:
            appointment["ignore_conflicts"] = True
        resp = self.ox.put("/calendar", params={"action": "new"}, data=appointment)
        if "conflicts" in resp:
            raise OXError(self.ox.user, None, response=resp)  # FIXME structured conflict data
        return self.get((resp["id"], appointment["folder_id"]))

    def delete(self, appointment):
        """ Delete an appointment. """
        params = {
            "action": "delete",
            "timestamp": int(time.time() * 1000),  # needs a timestamp, _any_ timestamp m(
        }
        if isinstance(appointment, Appointment):
            params["id"] = appointment.id
            data = {
                "id": appointment.id,
                "folder": int(appointment.folder),
            }
        elif isinstance(appointment, dict):
            params["id"] = appointment["id"]
            data = {
                "id": appointment["id"],
                "folder": appointment["folder_id"],
            }
        else:
            assert len(appointment) == 2, f"invalid appointment: {appointment}"
            params["id"] = appointment[0]
            data = {
                "id": appointment[0],
                "folder": appointment[1],
            }
        self.ox.put("/calendar", params=params, data=[data])

    def get(self, appointment_id):
        """ Get appointment with given (id, folder). """
        # PUT action=list is a bit like a multi get, but one needs to specify which
        # columns one wants (and returns them as a list, in column order), whereas GET
        # action=get always returns the entire appointment as a dict.
        appt_id, folder_id = appointment_id
        resp = self.ox.get(
            "/calendar",
            params={"action": "get", "id": appt_id, "folder": folder_id},
        )
        return Appointment.from_ox(resp)
