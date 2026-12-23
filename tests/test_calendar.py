"""Offline calendar tests, with a stand-in for the Kerio server."""

import time as clock
import unittest
from datetime import date, datetime, timedelta
from unittest import mock

from tests.test_review_fixes import (  # noqa: F401 (tearDownModule is used by unittest)
    NO, YES, WindowTestCase, answers, spin, tearDownModule, wait, warnings
)

from PySide6.QtCore import QPoint, QPointF, Qt
from PySide6.QtTest import QTest

from mailbench.calendar_data import (
    DAY, SCOPE_ALL, SCOPE_FOLLOWING, SCOPE_THIS, all_day_end_offset, assign_columns, assign_lanes,
    format_datetime, is_custom_rule, make_rule, parse_datetime, parse_event, read_rule, to_kerio
)
from mailbench.kerio_client import KerioError
from mailbench.views import event_dialog

HOUR = timedelta(hours=1)


def raw_event(event_id, start, end, **values):
    return {"id": event_id, "eventId": f"series-{event_id}", "folderId": "own", "summary": event_id,
            "start": format_datetime(start), "end": format_datetime(end), "isAllDay": False,
            "access": "EAccessCreator", **values}


class FakeServer:
    """Answers like the documented API, and rejects calls that don't fit it."""

    def __init__(self):
        self.calls = []
        self.events = []
        self.errors = []
        self.busy = []
        self.time_range_form = ("GreaterEq", "LessThan", False)
        self.folders = [
            {"id": "inbox", "name": "Inbox", "type": "FMail", "access": "FAccessAdmin"},
            {"id": "extra", "name": "Travel", "type": "FCalendar", "access": "FAccessAdmin",
             "placeType": "FPlaceMailbox", "color": "#188038"},
            {"id": "own", "name": "Calendar", "type": "FCalendar", "access": "FAccessAdmin",
             "placeType": "FPlaceMailbox", "subType": "FSubDefault", "color": "#1a73e8"}]
        self.shared = [{"subscribedFolderIds": ["ann"], "folders": [
            {"id": "ann", "name": "Calendar", "type": "FCalendar", "access": "FAccessReadOnly",
             "placeType": "FPlacePeople", "ownerName": "Ann"},
            {"id": "other", "name": "Not subscribed", "type": "FCalendar", "access": "FAccessReadOnly"}]}]

    def call(self, method, params=None):
        self.calls.append((method, params))
        return getattr(self, method.replace(".", "_"))(**(params or {}))

    def sent(self, method):
        return [params for name, params in self.calls if name == method]

    def Folders_get(self):
        return {"list": self.folders}

    def Folders_getSubscribed(self):
        return {"list": self.shared}

    def Occurrences_get(self, folderIds, query):
        start, end = query["conditions"]
        if (start["comparator"], end["comparator"], start["value"].endswith("Z")) != self.time_range_form:
            raise KerioError("Condition must have valid start and end times.")
        after, before = (parse_datetime(c["value"])[0] for c in (start, end))
        assert after < before
        found = [e for e in self.events if e["folderId"] in folderIds
                 and parse_datetime(e["start"])[0] >= after and parse_datetime(e["end"])[0] < before]
        page = found[query["start"]:query["start"] + query["limit"]]
        return {"list": [{k: v for k, v in e.items() if k not in ("rule", "reminder")} for e in page],
                "totalItems": len(found)}

    def Occurrences_getById(self, ids):
        return {"errors": [], "result": [e for e in self.events if e["id"] in ids]}

    def Contacts_getResources(self, query):
        return {"list": [{"name": "Van", "address": "van@x.com", "type": "ResourceEquipment"},
                         {"name": "Room South", "address": "south@x.com", "type": "ResourceRoom"},
                         {"name": "Room North", "address": "north@x.com", "type": "ResourceRoom"}],
                "totalItems": 3}

    def FreeBusy_get(self, userAddresses, start, end):
        if self.busy is None:
            raise KerioError("No access")
        return {"list": [self.busy if address == "south@x.com" else [] for address in userAddresses]}

    def _change(self):
        return {"errors": self.errors, "result": []}

    def Events_create(self, events):
        return self._change()

    def Events_set(self, events):
        return self._change()

    def Occurrences_set(self, occurrences):
        return self._change()

    def Occurrences_remove(self, occurrences):
        return self._change()

    def Occurrences_setPartStatus(self, id, response):
        return {}


class DataTests(unittest.TestCase):
    def setUp(self):
        if not hasattr(clock, "tzset"):  # Windows can't change it for one program
            if format_datetime(datetime(2026, 7, 5, 9)) != "20260705T090000-0500":
                self.skipTest("Needs the time zone of Chicago")
            return
        # A zone with daylight saving time, whatever this computer uses
        patcher = mock.patch.dict("os.environ", {"TZ": "America/Chicago"})
        patcher.start()
        clock.tzset()
        self.addCleanup(clock.tzset)
        self.addCleanup(patcher.stop)

    def test_dates(self):
        self.assertEqual(format_datetime(datetime(2026, 1, 5, 9)), "20260105T090000-0600")
        self.assertEqual(format_datetime(datetime(2026, 7, 5, 9)), "20260705T090000-0500")
        self.assertEqual(parse_datetime("20260705T140000Z")[0], datetime(2026, 7, 5, 9))
        self.assertEqual(parse_datetime("20260105T170000+0200")[0], datetime(2026, 1, 5, 9))
        with self.assertRaises(ValueError):
            parse_datetime("")

    def test_all_day_events_in_each_possible_notation(self):
        day = datetime(2026, 1, 5)
        for offset in (timedelta(0), DAY - timedelta(seconds=1), DAY - timedelta(minutes=1), DAY):
            one = {"isAllDay": True, "start": format_datetime(day), "end": format_datetime(day + offset)}
            self.assertEqual(all_day_end_offset(one), offset)
            three = {**one, "end": format_datetime(day + 2 * DAY + offset)}
            self.assertIsNone(all_day_end_offset(three))
            for raw, last in ((one, 5), (three, 7)):
                event = parse_event(raw, offset)
                self.assertEqual((event.first_day, event.last_day), (date(2026, 1, 5), date(2026, 1, last)))
                sent = to_kerio({"start": event.start, "end": event.end, "all_day": True}, offset)
                self.assertEqual((sent["start"], sent["end"]), (raw["start"], raw["end"]))

    def test_all_day_events_stay_on_their_day_in_other_zones(self):
        for text in ("20260105T000000+0100", "20260105T060000Z"):
            event = parse_event({"isAllDay": True, "start": text, "end": text})
            self.assertEqual((event.first_day, event.last_day), (date(2026, 1, 5), date(2026, 1, 5)))

    def test_rules(self):
        self.assertEqual(make_rule(None), {"isSet": False})
        rule = make_rule("Weekly", 2, date(2026, 7, 1))
        self.assertEqual(read_rule(rule), ("Weekly", 2, date(2026, 7, 1)))
        self.assertEqual(rule["endBy"]["date"], "20260701T235959-0500")
        self.assertFalse(is_custom_rule(rule))
        self.assertTrue(is_custom_rule({"isSet": True, "preciseBy": {"byDay": [1, 3]}}))

    def test_layout(self):
        self.assertEqual(assign_columns([(0, 60), (30, 90), (60, 120), (120, 180)]),
                         [(0, 2), (1, 2), (0, 2), (0, 1)])
        start = datetime(2026, 1, 5)
        events = [parse_event(raw_event("short", start + 9 * HOUR, start + 10 * HOUR)),
                  parse_event(raw_event("long", start - DAY, start + 2 * DAY)),
                  parse_event(raw_event("later", start + 3 * DAY, start + 3 * DAY + HOUR)),
                  parse_event(raw_event("outside", start + 9 * DAY, start + 9 * DAY + HOUR))]
        self.assertEqual([(e.id, *place) for e, *place in assign_lanes(events, start.date(), 7)],
                         [("long", 0, 0, 1), ("short", 1, 0, 0), ("later", 0, 3, 3)])


class CalendarTests(WindowTestCase):
    def setUp(self):
        super().setUp()
        self.server = FakeServer()
        self.account_id = self.window._current_account_id
        self.window.kerio_pool._sessions[self.account_id] = self.server
        self.window.connected_accounts.add(self.account_id)
        self.view = self.window._calendar_view
        self.today = datetime.combine(date.today(), datetime.min.time())

    def open_calendar(self, mode="week", *events):
        self.server.events = list(events)
        self.view.set_mode(mode)
        self.window._module_switcher._buttons["calendar"].click()
        wait(lambda: self.server.sent("Occurrences.get"))
        wait(lambda: len(self.view._events) == len(events))
        self.window.show()
        spin(0.1)

    def open_event(self):
        self.view.open_event(self.view._events[0])
        wait(lambda: self.view._dialog)
        return self.view._dialog

    def test_loads_calendars_and_remembers_hidden_ones(self):
        self.open_calendar("month", raw_event("A", self.today + 9 * HOUR, self.today + 10 * HOUR),
                           raw_event("B", self.today, self.today + HOUR, folderId="ann"))
        self.assertEqual([c["name"] for c in self.view._manager.calendars],
                         ["Calendar", "Travel", "Ann – Calendar"])
        self.assertEqual([c["folder_id"] for c in self.view._manager.writable_calendars()], ["own", "extra"])

        self.view._calendar_list.item(2).setCheckState(Qt.CheckState.Unchecked)
        wait(lambda: [e.id for e in self.view._events] == ["A"])
        self.view.reload_calendars()
        wait(lambda: self.view._calendar_list.count() == 3)
        self.assertEqual(self.view._calendar_list.item(2).checkState(), Qt.CheckState.Unchecked)

    def test_loads_more_than_one_page(self):
        events = [raw_event(str(i), self.today + 9 * HOUR, self.today + 10 * HOUR) for i in range(501)]
        self.open_calendar("agenda", *events)
        self.assertEqual(self.view._agenda.topLevelItemCount(), 501)

    def test_finds_the_time_range_form_the_server_accepts(self):
        self.server.time_range_form = ("GreaterEq", "LessEq", True)
        # Started before the shown days, so it needs the wider request
        event = raw_event("A", self.today - 8 * DAY, self.today + HOUR)
        with mock.patch("builtins.print"):
            self.open_calendar("week", event)
        tried = len(self.server.sent("Occurrences.get"))
        self.assertEqual(tried, 6)
        self.view.refresh()
        wait(lambda: len(self.server.sent("Occurrences.get")) > tried)
        spin(0.1)
        self.assertEqual(len(self.server.sent("Occurrences.get")), tried + 1)

    def test_works_without_shared_calendars(self):
        with mock.patch.object(FakeServer, "Folders_getSubscribed", side_effect=RuntimeError("no")), \
                mock.patch("builtins.print"):
            self.open_calendar()
            wait(lambda: self.view._ready)
        self.assertEqual(len(self.view._manager.calendars), 2)

    def test_late_answer_for_another_period_is_ignored(self):
        self.open_calendar()
        requests = []
        self.window.sync_manager.fetch_occurrences = lambda *args: requests.append(args[-1])
        self.view.go_to(date(2026, 1, 5))
        self.view.go_to(date(2026, 3, 2))
        requests[1](True, None, [raw_event("new", datetime(2026, 3, 2, 9), datetime(2026, 3, 2, 10))])
        requests[0](True, None, [raw_event("old", datetime(2026, 1, 5, 9), datetime(2026, 1, 5, 10))])
        self.assertEqual([e.id for e in self.view._events], ["new"])

    def test_mail_actions_are_off_while_the_calendar_is_open(self):
        self.open_calendar()
        self.window._message_list.selectAll()
        with mock.patch.object(self.window.sync_manager, "delete_message") as delete:
            QTest.keyClick(self.window, Qt.Key.Key_Delete)
            delete.assert_not_called()
        self.window._new_message()
        self.assertEqual(self.window._current_module, "mail")
        self.assertTrue(all(shortcut.isEnabled() for shortcut in self.window._mail_shortcuts))

    def test_create_by_dragging_over_hours(self):
        self.open_calendar("day")
        hours = self.view._grid_view.hours

        def at(minutes):
            return QPoint(300, int(hours.y_of(minutes)) + 3)

        QTest.mousePress(hours, Qt.MouseButton.LeftButton, pos=at(9 * 60))
        QTest.mouseMove(hours, at(10 * 60))
        hours.mouseMoveEvent(mock.Mock(position=lambda: QPointF(at(10 * 60))))
        QTest.mouseRelease(hours, Qt.MouseButton.LeftButton, pos=at(10 * 60))
        dialog = self.view._dialog
        dialog._summary_edit.setText("Lunch")
        dialog._guests_edit.setText('"Doe, Ann" <ann@x.com>')
        dialog._save()
        wait(lambda: self.view._dialog is None)
        event = self.server.sent("Events.create")[0]["events"][0]
        self.assertEqual((event["summary"], event["folderId"], event["isAllDay"]), ("Lunch", "own", False))
        self.assertEqual(event["start"], format_datetime(self.today + 9 * HOUR))
        self.assertEqual(event["end"], format_datetime(self.today + 10.5 * HOUR))
        self.assertEqual(event["attendees"], [
            {"displayName": "Doe, Ann", "emailAddress": "ann@x.com", "role": "RoleRequiredAttendee"}])

    def test_edit_sends_only_changes(self):
        self.open_calendar("week", raw_event("A", self.today + 9 * HOUR, self.today + 10 * HOUR,
                                             description="keep", reminder={"isSet": True, "minutesBeforeStart": 7}))
        dialog = self.open_event()
        dialog._save()  # Nothing changed
        self.assertEqual(self.server.sent("Events.set"), [])

        dialog = self.open_event()
        dialog._location_combo.setEditText("Somewhere")
        dialog._start_time.setTime(dialog._start_time.time().addSecs(3600))
        dialog._save()
        wait(lambda: self.view._dialog is None)
        self.assertEqual(self.server.sent("Events.set"), [{"events": [{
            "id": "series-A", "location": "Somewhere", "isAllDay": False,
            "start": format_datetime(self.today + 10 * HOUR), "end": format_datetime(self.today + 11 * HOUR)}]}])

    def test_location_offers_and_books_resources(self):
        organizer = {"emailAddress": "me@x.com", "role": "RoleOrganizer"}
        ann = {"emailAddress": "ann@x.com", "role": "RoleRequiredAttendee", "partStatus": "PartAccepted"}
        south = {"displayName": "Room South", "emailAddress": "south@x.com", "role": "RoleRoom"}
        north = {"displayName": "Room North", "emailAddress": "north@x.com", "role": "RoleRoom"}
        self.open_calendar("week", raw_event("A", self.today, self.today + HOUR, location="Room South",
                                             attendees=[organizer, south, ann]))
        wait(lambda: self.view._manager.resources)

        self.view.new_event()
        dialog = self.view._dialog
        combo = dialog._location_combo
        self.assertEqual([combo.itemText(i) for i in range(combo.count())], ["Room North", "Room South", "Van"])
        self.assertEqual(combo.currentText(), "")
        dialog._summary_edit.setText("New")
        combo.setCurrentIndex(1)
        dialog._save()
        wait(lambda: self.view._dialog is None)
        event = self.server.sent("Events.create")[0]["events"][0]
        self.assertEqual((event["location"], event["attendees"]), ("Room South", [south]))

        def edit(change):
            count = len(self.server.sent("Events.set"))
            dialog = self.open_event()
            self.assertEqual(dialog._guests_edit.text(), "ann@x.com")
            change(dialog)
            dialog._save()
            wait(lambda: self.view._dialog is None)
            self.assertEqual(len(self.server.sent("Events.set")), count + 1)
            return self.server.sent("Events.set")[-1]["events"][0]

        # Another room replaces the booked one, another place releases it
        self.assertEqual(edit(lambda d: d._location_combo.setCurrentIndex(0))["attendees"],
                         [organizer, north, ann])
        self.assertEqual(edit(lambda d: d._location_combo.setEditText("Cafe"))["attendees"], [organizer, ann])
        self.assertEqual(edit(lambda d: d._guests_edit.clear())["attendees"], [organizer, south])
        self.assertNotIn("attendees", edit(lambda d: d._summary_edit.setText("B")))

    def busy(self, start, end, status="Busy"):
        return {"status": status, "start": format_datetime(self.today + start * HOUR),
                "end": format_datetime(self.today + end * HOUR)}

    def new_event_in(self, room, start=9, end=10):
        wait(lambda: self.view._manager.resources)
        self.view._create_at(self.today + start * HOUR, self.today + end * HOUR, False)
        dialog = self.view._dialog
        dialog._summary_edit.setText("New")
        dialog._location_combo.setEditText(room)
        return dialog

    def test_warns_when_the_room_is_busy(self):
        self.open_calendar()
        # Free times, and bookings that only touch the event, don't matter
        self.server.busy = [self.busy(8, 9), self.busy(9, 9.25, "Free"), self.busy(9.5, 11)]
        dialog = self.new_event_in("Room South")
        self.assertEqual(dialog._room_label.text(), "Checking if it is free...")
        wait(lambda: dialog._room_label.text() == "Busy 9:30 AM – 10:00 AM")

        with mock.patch.object(event_dialog.QMessageBox, "warning", lambda *args: NO):
            dialog._save()
        self.assertEqual(self.server.sent("Events.create"), [])
        dialog._location_combo.setEditText("Room North")
        wait(lambda: dialog._room_label.text() == "Free at this time")
        dialog._location_combo.setEditText("Cafe")
        self.assertTrue(dialog._room_label.isHidden())

        dialog._location_combo.setEditText("Room South")
        wait(lambda: dialog._room_busy)
        with mock.patch.object(event_dialog.QMessageBox, "warning", lambda *args: YES):
            dialog._save()
        wait(lambda: self.server.sent("Events.create"))

    def test_saving_waits_for_the_room_check(self):
        self.open_calendar()
        self.server.busy = [self.busy(9, 10)]
        asked = []
        dialog = self.new_event_in("Room South")
        with mock.patch.object(event_dialog.QMessageBox, "warning", lambda *args: asked.append(args[2]) or NO):
            dialog._save()
            self.assertFalse(dialog._form.isEnabled())
            wait(lambda: asked)
        self.assertIn("Busy 9:00 AM – 10:00 AM", asked[0])
        self.assertTrue(dialog._form.isEnabled())
        self.assertEqual(self.server.sent("Events.create"), [])

    def test_failed_room_check_does_not_block_saving(self):
        self.open_calendar()
        self.server.busy = None
        dialog = self.new_event_in("Room South")
        wait(lambda: dialog._room_label.text() == "Couldn't check if it is free")
        dialog._save()
        wait(lambda: self.view._dialog is None)
        self.assertEqual(len(self.server.sent("Events.create")), 1)

    def test_own_booking_is_not_a_conflict(self):
        self.open_calendar("week", raw_event("A", self.today + 9 * HOUR, self.today + 10 * HOUR,
                                             location="Room South"))
        wait(lambda: self.view._manager.resources)
        self.server.busy = [self.busy(9, 10)]
        dialog = self.open_event()
        self.assertTrue(dialog._room_label.isHidden())
        dialog._start_time.setTime(dialog._start_time.time().addSecs(1800))
        wait(lambda: dialog._room_label.text() == "Free at this time")
        self.server.busy = [self.busy(9, 10), self.busy(11, 12)]
        dialog._start_time.setTime(dialog._start_time.time().addSecs(3600))
        wait(lambda: dialog._room_label.text() == "Busy 11:00 AM – 11:30 AM")

    def test_closing_the_form_during_a_room_check(self):
        self.open_calendar()
        dialog = self.new_event_in("Room South")
        dialog._room_timer.stop()
        with mock.patch.object(self.window.sync_manager, "fetch_busy_times") as fetch:
            dialog._check_room()
        with answers(YES):
            dialog.reject()
        spin(0.1)
        fetch.call_args.args[-1](True, None, [])

    def test_repeating_events_ask_what_to_change(self):
        self.open_calendar("week", raw_event("A", self.today, self.today + HOUR, isRecurrent=True,
                                             rule=make_rule("Weekly")))
        dialog = self.open_event()
        dialog._summary_edit.setText("New")
        with mock.patch.object(event_dialog, "ask_scope", lambda *args, allow_this: allow_this and SCOPE_THIS):
            dialog._save()
        wait(lambda: self.view._dialog is None)
        self.assertEqual(self.server.sent("Occurrences.set"), [
            {"occurrences": [{"id": "A", "modification": "modifyThis", "summary": "New"}]}])

        dialog = self.open_event()
        dialog._interval_spin.setValue(2)
        with mock.patch.object(event_dialog, "ask_scope",
                               lambda *args, allow_this: self.assertFalse(allow_this) or SCOPE_ALL):
            dialog._save()
        wait(lambda: self.view._dialog is None)
        self.assertEqual(self.server.sent("Occurrences.set")[1]["occurrences"][0]["rule"], make_rule("Weekly", 2))

        with mock.patch("mailbench.views.calendar_view.ask_scope", return_value=SCOPE_FOLLOWING):
            self.view._delete(self.view._events[0])
        wait(lambda: self.server.sent("Occurrences.remove"))
        self.assertEqual(self.server.sent("Occurrences.remove"), [
            {"occurrences": [{"id": "A", "modification": "modifyAllFollowing"}]}])

    def test_failed_save_keeps_the_form(self):
        self.open_calendar("week", raw_event("A", self.today, self.today + HOUR))
        self.server.errors = [{"id": "A", "errorMessage": {"message": "Access to %1 denied",
                                                           "positionalParameters": ["A"]}}]
        dialog = self.open_event()
        dialog._summary_edit.setText("New")
        with warnings() as shown:
            dialog._save()
            wait(lambda: shown)
        self.assertIn("Access to A denied", shown[0])
        self.assertIs(self.view._dialog, dialog)
        self.assertEqual(dialog._summary_edit.text(), "New")
        self.assertTrue(dialog._summary_edit.isEnabled())
        with answers(NO):
            dialog.reject()
        self.assertIs(self.view._dialog, dialog)
        with answers(YES):
            dialog.reject()
        self.assertIsNone(self.view._dialog)

    def test_invalid_input_is_not_sent(self):
        self.open_calendar("week")
        self.view.new_event()
        dialog = self.view._dialog
        with warnings() as shown:
            dialog._save()
            dialog._summary_edit.setText("A")
            dialog._guests_edit.setText("Smith, John <js@x.com>")
            dialog._save()
            dialog._guests_edit.clear()
            dialog._end_date.setDate(dialog._end_date.date().addDays(-3))
            dialog._save()
        self.assertEqual(len(shown), 3)
        self.assertEqual(self.server.sent("Events.create"), [])

    def test_invitations_can_only_be_answered(self):
        self.open_calendar("week", raw_event("A", self.today, self.today + HOUR, access="EAccessInvitee"))
        dialog = self.open_event()
        self.assertFalse(dialog._summary_edit.isEnabled())
        next(b for b in dialog._action_buttons if b.text() == "Accept").click()
        wait(lambda: self.view._dialog is None)
        self.assertEqual(self.server.sent("Occurrences.setPartStatus"), [
            {"id": "series-A", "response": {"status": "PartAccepted", "message": ""}}])

    def test_server_changes_refresh_the_calendar(self):
        self.open_calendar()
        self.server.events.append(raw_event("A", self.today, self.today + HOUR))
        self.window._on_mailbox_changes(self.account_id, [{"itemType": "itCalendar", "type": "chtCreated"}])
        wait(lambda: self.view._events)


if __name__ == "__main__":
    unittest.main()
