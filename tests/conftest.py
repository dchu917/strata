import pytest


@pytest.fixture(autouse=True)
def isolated_cache(tmp_path_factory, monkeypatch):
    """Keep the safety copies and queued saves out of the real home folder."""
    monkeypatch.setenv("STRATA_CACHE", str(tmp_path_factory.mktemp("strata-cache")))
