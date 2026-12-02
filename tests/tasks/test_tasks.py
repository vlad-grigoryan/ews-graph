"""account.tasks and Task on Microsoft To Do (folders/tasks.py, items/_task.py), offline."""

from __future__ import annotations

from decimal import Decimal

import pytest

from ewsgraph import EWSDate, HTMLBody, Task, errors
from ewsgraph.folders import Tasks, TasksFolder
from ewsgraph.recurrence import TaskRecurrence
from ewsgraph.testing import MockTransport
from ewsgraph.testing.fixtures import MAILBOX, make_account

LISTS = f"/users/{MAILBOX}/todo/lists"
DEFAULT = {"id": "L-1", "displayName": "Tasks", "wellknownListName": "defaultList"}
OTHER = {"id": "L-2", "displayName": "Groceries", "wellknownListName": "none"}
TASKS = f"{LISTS}/L-1/tasks"
ROW = {
    "id": "T-1",
    "title": "Write",
    "status": "inProgress",
    "importance": "high",
    "categories": ["Red"],
    "body": {"content": "first", "contentType": "text"},
    "isReminderOn": False,
    "hasAttachments": False,
    "dueDateTime": {"dateTime": "2026-11-30T23:00:00.0000000", "timeZone": "UTC"},
    "createdDateTime": "2026-11-15T11:03:23.6059822Z",
    "lastModifiedDateTime": "2026-11-15T11:03:24Z",
    "singleValueExtendedProperties": [
        {"id": "Double {00062003-0000-0000-c000-000000000046} Id 0x8102", "value": "0.5"},
        {"id": "Integer {00062003-0000-0000-c000-000000000046} Id 0x8111", "value": "120"},
        {"id": "String {00062008-0000-0000-c000-000000000046} Id 0x8534", "value": "12km"},
    ],
}


@pytest.fixture
def transport():
    return MockTransport()


@pytest.fixture
def account(transport):
    return make_account(transport)


def test_account_tasks_is_the_default_to_do_list(account, transport):
    transport.add({"value": [OTHER, DEFAULT]})
    tasks = account.tasks
    assert isinstance(tasks, TasksFolder) and Tasks is TasksFolder
    assert tasks.id == "L/1" and tasks.name == "Tasks"  # EWS's id form: EWS's Tasks folder
    assert transport.requests[0].path == LISTS
    transport.add({"value": [OTHER, DEFAULT]}).add({"value": [OTHER, DEFAULT]})
    (child,) = tasks.children
    assert child.name == "Groceries" and (tasks / "Groceries").id == "L/2"


def test_reading_tasks(account, transport):
    transport.add({"value": [DEFAULT]}).add({"value": [ROW]})
    (task,) = account.tasks.all()
    request = transport.requests[1]
    assert request.path == TASKS and "$select" not in request.params  # To Do refuses $select
    assert "singleValueExtendedProperties($filter=" in request.params["$expand"]
    assert (task.id, task.subject, task.body, task.text_body) == ("T/1", "Write", "first", "first")
    assert (task.status, task.status_description, task.is_complete) == ("InProgress", "In Progress", False)
    assert task.due_date == EWSDate(2026, 11, 30) and task.importance == "High"
    assert (task.percent_complete, task.total_work, task.mileage) == (Decimal(50), 120, "12km")
    assert (task.actual_work, task.sensitivity, task.is_recurring) == (None, "Normal", False)


def test_queries_use_what_to_do_takes(account, transport):
    transport.add({"value": [DEFAULT]}).add({"value": []})
    list(
        account.tasks.filter(is_complete=False, due_date__gte=EWSDate(2026, 11, 1)).order_by(
            "-datetime_created"
        )[:5]
    )
    params = transport.requests[1].params
    assert params["$filter"] == "status ne 'completed' and dueDateTime/dateTime ge '2026-11-01T00:00:00'"
    assert params["$orderby"] == "createdDateTime desc" and params["$top"] == "5"
    transport.add({"value": [ROW, ROW]})
    assert account.tasks.filter(status="InProgress").count() == 2  # no @odata.count: counted
    assert transport.requests[-1].params["$filter"] == "status eq 'inProgress'"


@pytest.mark.parametrize(
    "query",
    [
        lambda t: t.order_by("subject"),  # Graph refuses $orderby=title
        lambda t: t.filter(reminder_is_set=True),
    ],
)
def test_what_to_do_refuses_fails_before_any_request(account, transport, query):
    transport.add({"value": [DEFAULT]})
    tasks = account.tasks
    tasks.id  # noqa: B018
    with pytest.raises(errors.EwsGraphError):
        list(query(tasks))
    assert len(transport.requests) == 1


def test_creating_a_task(account, transport):
    transport.add({"value": [DEFAULT]}).add({**ROW, "id": "T-9"})
    task = Task(
        account=account,
        folder=account.tasks,
        subject="Write",
        body="first",
        due_date=EWSDate(2026, 12, 1),
        importance="High",
        categories=["Red"],
        status="InProgress",
        recurrence=None,
    )
    task.save()
    request = transport.requests[1]
    assert (request.method, request.path) == ("POST", TASKS)
    assert request.json == {
        "title": "Write",
        "body": {"contentType": "text", "content": "first"},
        "importance": "high",
        "categories": ["Red"],
        "status": "inProgress",
        "dueDateTime": {"dateTime": "2026-12-01T00:00:00", "timeZone": "UTC"},
    }
    assert task.id == "T/9" and task.datetime_created is not None


def test_task_refusals_before_any_request(account, transport):
    with pytest.raises(errors.UnsupportedFeature, match="plain text"):
        Task(
            account=account, folder=TasksFolder(account, "L-1"), subject="x", body=HTMLBody("<b>x</b>")
        ).save()
    with pytest.raises(errors.UnsupportedFeature, match="percent_complete"):
        Task(
            account=account,
            folder=TasksFolder(account, "L-1"),
            subject="x",
            status="InProgress",
            percent_complete=Decimal(40),
        ).save()
    with pytest.raises(errors.UnsupportedFeature, match="total_work"):
        Task(account=account, folder=TasksFolder(account, "L-1"), subject="x", total_work=10).save()
    with pytest.raises(ValueError, match="subject"):
        Task(account=account, folder=TasksFolder(account, "L-1")).save()
    with pytest.raises(errors.UnsupportedField):
        Task().owner  # noqa: B018
    assert transport.requests == []


def test_update_complete_and_delete(account, transport):
    transport.add({"value": [DEFAULT]}).add({"value": [ROW]})
    (task,) = account.tasks.all()
    transport.add(
        {
            **ROW,
            "status": "completed",
            "completedDateTime": {"dateTime": "2026-11-15T00:00:00.0000000", "timeZone": "UTC"},
        }
    )
    task.complete()
    request = transport.requests[-1]
    assert (request.method, request.path, request.json) == ("PATCH", f"{TASKS}/T-1", {"status": "completed"})
    assert (task.percent_complete, task.is_complete) == (
        Decimal(100),
        True,
    ) and task.complete_date is not None
    transport.add({**ROW})
    task.categories, task.body = None, None
    task.save()
    assert transport.requests[-1].json == {"categories": [], "body": {"contentType": "text", "content": ""}}
    transport.add(status=204)
    task.delete()
    assert transport.requests[-1].method == "DELETE" and task.id is None


def test_recurrence_maps_to_to_do(account, transport):
    from ewsgraph.recurrence import NoEndPattern, WeeklyPattern

    row = {
        **ROW,
        "recurrence": {
            "pattern": {
                "type": "weekly",
                "interval": 1,
                "daysOfWeek": ["monday"],
                "firstDayOfWeek": "sunday",
            },
            "range": {"type": "noEnd", "startDate": "2026-12-07"},
        },
    }
    transport.add({"value": [DEFAULT]}).add({"value": [row]})
    (task,) = account.tasks.all()
    assert isinstance(task.recurrence, TaskRecurrence) and task.is_recurring is True
    assert isinstance(task.recurrence.pattern, WeeklyPattern) and isinstance(
        task.recurrence.boundary, NoEndPattern
    )


def test_403_names_the_to_do_permission(account, transport):
    transport.add({"error": {"code": "ErrorAccessDenied", "message": "Access is denied."}}, status=403)
    with pytest.raises(errors.MissingPermission) as info:
        account.tasks.id  # noqa: B018
    assert info.value.required == ("Tasks.Read.All",)


def test_task_lists_are_created_and_deleted(account, transport):
    transport.add({"id": "L-3", "displayName": "New"}).add(status=204)
    folder = Tasks(parent=TasksFolder(account), name="New").save()
    assert transport.requests[0].json == {"displayName": "New"} and folder.id == "L/3"
    folder.delete()
    assert transport.requests[1].method == "DELETE" and transport.requests[1].path == f"{LISTS}/L-3"


def test_sync_items_on_a_to_do_list(account, transport):
    from ewsgraph import _sync

    transport.add({"value": [DEFAULT]})
    transport.add({"value": [ROW], "@odata.deltaLink": "https://graph.microsoft.com/v1.0/d?$deltatoken=x"})
    transport.add(ROW)  # the Outlook fields, through $expand
    ((change, task),) = account.tasks.sync_items()
    assert change == "create" and task.percent_complete == Decimal(50)
    assert transport.requests[1].path == f"{TASKS}/delta" and transport.requests[1].params == {}
    assert account.tasks.item_sync_state.startswith(_sync.STATE_PREFIX)
