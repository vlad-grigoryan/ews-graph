import pytest
from att_support import Mock


@pytest.fixture
def transport() -> Mock:
    mock = Mock()
    yield mock
    assert mock.pending == 0, f"{mock.pending} queued responses were never requested"
