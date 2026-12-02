"""account.protocol.get_roomlists() / get_rooms() on Graph's /places. Offline (MockTransport); the
answers follow Graph's documentation (the test tenant has no room list, and the app has no
Place.Read.All yet)."""

import pytest

from ewsgraph import Room, RoomList
from ewsgraph.errors import MissingPermission
from ewsgraph.fields import Mailbox
from ewsgraph.testing import MockTransport
from ewsgraph.testing.fixtures import make_account


@pytest.fixture
def transport():
    return MockTransport()


@pytest.fixture
def account(transport):
    return make_account(transport)


def test_room_lists_and_their_rooms(account, transport):
    transport.add(
        {"value": [{"id": "rl1", "displayName": "Building 1", "emailAddress": "bldg1@contoso.com"}]}
    )
    transport.add(
        {
            "value": [
                {
                    "id": "r1",
                    "displayName": "Conf Room 4.1 (18p)",
                    "emailAddress": "room41@contoso.com",
                    "capacity": 18,
                }
            ],
            "@odata.nextLink": "https://graph.microsoft.com/v1.0/next",
        }
    )
    transport.add(
        {"value": [{"id": "r2", "displayName": "Conf Room 4.2", "emailAddress": "room42@contoso.com"}]}
    )
    (roomlist,) = account.protocol.get_roomlists()
    assert roomlist == RoomList(name="Building 1", email_address="bldg1@contoso.com")
    assert isinstance(roomlist, Mailbox) and roomlist.mailbox_type == "PublicDL"
    rooms = list(account.protocol.get_rooms(roomlist.email_address))
    assert rooms == [
        Room(name="Conf Room 4.1 (18p)", email_address="room41@contoso.com"),
        Room(name="Conf Room 4.2", email_address="room42@contoso.com"),
    ]
    first, second, _ = transport.requests
    assert (first.method, first.path) == ("GET", "/places/microsoft.graph.roomlist")
    assert second.path == "/places/bldg1@contoso.com/microsoft.graph.roomlist/rooms"
    transport.add({"value": []})
    assert list(account.protocol.get_rooms(roomlist)) == []  # a RoomList works as well as its address
    assert transport.requests[-1].path == second.path


def test_the_permission_is_named(account, transport):
    transport.add({"error": {"code": "ErrorAccessDenied", "message": "Access is denied."}}, status=403)
    with pytest.raises(MissingPermission) as info:
        list(account.protocol.get_roomlists())
    assert info.value.required == ("Place.Read.All",)
    with pytest.raises(ValueError):
        list(account.protocol.get_rooms("not an address"))
