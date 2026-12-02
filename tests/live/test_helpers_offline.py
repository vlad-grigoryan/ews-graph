from helpers import CleanupRegistry, poll, run_prefix


def test_prefix_unique():
    assert run_prefix().startswith("ewsgraph-live-")
    assert len({run_prefix() for _ in range(100)}) == 100


def test_poll_fake_clock():
    now = [0]
    def sleep(delay):
        now[0] += delay
    assert poll(lambda: now[0] >= 4, timeout=5, interval=2, clock=lambda: now[0], sleep=sleep)
    import pytest
    with pytest.raises(TimeoutError):
        poll(lambda: False, timeout=3, interval=2, clock=lambda: now[0], sleep=sleep)
    assert now[0] == 7


def test_cleanup_reverses_order_and_continues_after_failure():
    calls = []
    registry = CleanupRegistry()
    registry.add(lambda: calls.append(1))
    def fail():
        calls.append(2)
        raise ValueError("private details")
    registry.add(fail)
    registry.add(lambda: calls.append(3))
    assert registry.run() == ["ValueError"]
    assert calls == [3, 2, 1]
    assert registry.run() == []
