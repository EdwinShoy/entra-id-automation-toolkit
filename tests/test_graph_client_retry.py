"""Tests for GraphClient's retry/backoff behavior.

No network and no real waiting: requests.request is replaced with a fake
that returns scripted responses, and time.sleep is replaced with a recorder
so we can assert on *how long* the client would have waited.
"""

import pytest

import graph_client


class FakeResponse:
    """Just enough of requests.Response for GraphClient.request()."""

    def __init__(self, status_code, headers=None):
        self.status_code = status_code
        self.ok = status_code < 400
        self.headers = headers or {}
        self.text = ""


@pytest.fixture
def client(tmp_path):
    config = {
        "tenantId": "test-tenant",
        "clientId": "test-client",
        "clientSecret": "test-secret",
        "graphBaseUrl": "https://graph.example.test/v1.0",
        "logFilePath": str(tmp_path / "audit.log"),
        "maxRetries": 3,
        "backoffBaseSeconds": 1.0,
    }
    c = graph_client.GraphClient(config)
    c._token = "fake-token"  # skip MSAL token acquisition
    return c


@pytest.fixture
def sleeps(monkeypatch):
    """Record every time.sleep() call instead of actually sleeping."""
    recorded = []
    monkeypatch.setattr(graph_client.time, "sleep", recorded.append)
    return recorded


def script_responses(monkeypatch, responses):
    """Make requests.request return `responses` in order; return a call log."""
    calls = []
    queue = list(responses)

    def fake_request(method, url, **kwargs):
        calls.append((method, url))
        return queue.pop(0)

    monkeypatch.setattr(graph_client.requests, "request", fake_request)
    return calls


def test_success_on_first_try_does_not_retry(client, sleeps, monkeypatch):
    calls = script_responses(monkeypatch, [FakeResponse(200)])

    response = client.request("GET", "/users")

    assert response.status_code == 200
    assert len(calls) == 1
    assert sleeps == []


def test_retries_429_then_succeeds(client, sleeps, monkeypatch):
    calls = script_responses(monkeypatch, [FakeResponse(429), FakeResponse(200)])

    response = client.request("GET", "/users")

    assert response.status_code == 200
    assert len(calls) == 2
    assert len(sleeps) == 1


def test_honors_retry_after_header(client, sleeps, monkeypatch):
    script_responses(
        monkeypatch, [FakeResponse(429, {"Retry-After": "7"}), FakeResponse(200)]
    )

    client.request("GET", "/users")

    assert sleeps == [7.0]


def test_retry_after_is_capped(client, sleeps, monkeypatch):
    script_responses(
        monkeypatch, [FakeResponse(429, {"Retry-After": "3600"}), FakeResponse(200)]
    )

    client.request("GET", "/users")

    assert sleeps == [graph_client.MAX_BACKOFF_SECONDS]


def test_exponential_backoff_without_retry_after(client, sleeps, monkeypatch):
    # Pin jitter to 0 so the delays are exactly base * 2^attempt.
    monkeypatch.setattr(graph_client.random, "uniform", lambda a, b: 0.0)
    script_responses(
        monkeypatch,
        [FakeResponse(503), FakeResponse(503), FakeResponse(503), FakeResponse(200)],
    )

    response = client.request("GET", "/users")

    assert response.status_code == 200
    assert sleeps == [1.0, 2.0, 4.0]


def test_gives_up_after_max_retries(client, sleeps, monkeypatch):
    calls = script_responses(monkeypatch, [FakeResponse(429)] * 4)

    response = client.request("GET", "/users")

    assert response.status_code == 429
    assert len(calls) == 4  # 1 original try + maxRetries (3)
    assert len(sleeps) == 3


@pytest.mark.parametrize("status", [400, 403, 404])
def test_client_errors_are_not_retried(client, sleeps, monkeypatch, status):
    calls = script_responses(monkeypatch, [FakeResponse(status)])

    response = client.request("GET", "/users/someone")

    assert response.status_code == status
    assert len(calls) == 1
    assert sleeps == []


def test_dry_run_never_calls_network(tmp_path, monkeypatch):
    def fail(*args, **kwargs):
        raise AssertionError("dry run must not make network calls")

    monkeypatch.setattr(graph_client.requests, "request", fail)
    c = graph_client.GraphClient(
        {"graphBaseUrl": "https://x", "logFilePath": str(tmp_path / "a.log")},
        dry_run=True,
    )

    response = c.request("POST", "/users", json={"displayName": "Test"})

    assert response.ok
    assert response.json()["displayName"] == "Test"
