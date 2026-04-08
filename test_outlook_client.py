import pytest

from outlook_client import LocalOutlookClient


def test_local_outlook_client_raises_on_non_windows():
    client = LocalOutlookClient()

    with pytest.raises(RuntimeError):
        tuple(client.iter_all_mails())
