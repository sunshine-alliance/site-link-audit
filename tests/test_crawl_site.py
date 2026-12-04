"""Offline tests for the link audit: a fake website, no network.

Run:  python -m pytest -q
"""
import os
import sys

import pytest
from openpyxl import load_workbook

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
import crawl_site as cs  # noqa: E402


class FakeResponse:
    def __init__(self, url, status=200, body="", ctype="text/html; charset=utf-8"):
        self.url, self.status_code, self.text = url, status, body
        self.headers = {"Content-Type": ctype}
        self.reason = "OK" if status < 400 else "Not Found"

    def close(self):
        pass


class FakeSession:
    """site = {url: (status, html)} or {url: ("redirect", other_url)}. Anything else is a 404."""

    def __init__(self, site):
        self.site, self.headers, self.fetched = site, {}, []

    def _resolve(self, url):
        hops = 0
        while isinstance(self.site.get(url), tuple) and self.site[url][0] == "redirect" and hops < 5:
            url, hops = self.site[url][1], hops + 1
        if url in self.site:
            status, body = self.site[url]
            return FakeResponse(url, status, body)
        return FakeResponse(url, 404, "")

    def get(self, url, **kw):
        self.fetched.append(url)
        return self._resolve(url)

    def head(self, url, **kw):
        return self._resolve(url)


@pytest.fixture(autouse=True)
def fresh_state(monkeypatch):
    cs.status_cache.clear()
    cs.link_records.clear()
    cs.pages_crawled.clear()
    cs.queued_pages.clear()
    getattr(cs, "crawl_state", {}).clear()       # (absent before the 12-05 fix)
    monkeypatch.setattr(cs, "DELAY", 0)
    yield


def run_crawl(monkeypatch, site, seed="https://site.test/", max_pages=50):
    session = FakeSession(site)
    monkeypatch.setattr(cs.requests, "Session", lambda: session)
    cs.crawl(seed, max_pages)
    return session


def broken():
    return sorted((r["source"], r["target"]) for r in cs.link_records if not r["ok"] and not r["blocked"])


def test_relative_link_on_a_redirected_page_is_resolved_from_where_the_page_really_is(monkeypatch):
    """/about redirects to /company/about-us/. Its relative link "team.html" lives at /company/about-us/team.html.
    Resolved against the OLD address it became /team.html, which does not exist -> a false broken link."""
    site = {
        "https://site.test/": (200, '<a href="/about">About</a>'),
        "https://site.test/about": ("redirect", "https://site.test/company/about-us/"),
        "https://site.test/company/about-us/": (200, '<a href="team.html">Team</a>'),
        "https://site.test/company/about-us/team.html": (200, "<p>team</p>"),
    }
    run_crawl(monkeypatch, site)
    targets = {r["target"] for r in cs.link_records}
    assert "https://site.test/company/about-us/team.html" in targets
    assert "https://site.test/team.html" not in targets
    assert broken() == []


def test_a_page_that_redirects_to_another_site_is_not_parsed_as_ours(monkeypatch):
    site = {
        "https://site.test/": (200, '<a href="/shop">Shop</a>'),
        "https://site.test/shop": ("redirect", "https://othershop.test/home"),
        "https://othershop.test/home": (200, '<a href="/dead-on-their-site">x</a>'),
    }
    run_crawl(monkeypatch, site)
    assert [p["url"] for p in cs.pages_crawled] == ["https://site.test/", "https://site.test/shop"]
    assert all("othershop.test/dead" not in r["target"] for r in cs.link_records)     # their links are not our report
    assert broken() == []


def test_a_real_broken_link_is_still_reported_and_blocked_external_is_not(monkeypatch):
    site = {
        "https://site.test/": (200, '<a href="/gone">Gone</a><a href="https://social.test/us">S</a>'
                                    '<link rel="preconnect" href="https://fonts.test/">'),
        "https://social.test/us": (403, ""),
    }
    run_crawl(monkeypatch, site)
    assert broken() == [("https://site.test/", "https://site.test/gone")]
    assert [r["target"] for r in cs.link_records if r["blocked"]] == ["https://social.test/us"]
    assert all("fonts.test" not in r["target"] for r in cs.link_records)              # resource hint skipped


def test_report_survives_text_excel_cannot_store(monkeypatch, tmp_path):
    """A vertical tab in an alt text (text pasted from Word) raised IllegalCharacterError in write_report - after the
    whole crawl - and the run ended with no report at all. Text starting with "=" was written as a formula."""
    site = {
        "https://site.test/": (200, '<img src="/a.png" alt="Kitchen\x0b island"><a href="/gone">=HYPERLINK("x")</a>'),
        "https://site.test/a.png": (200, ""),
    }
    run_crawl(monkeypatch, site)
    out = tmp_path / "audit.xlsx"
    summary = cs.write_report(str(out), "https://site.test/", "site.test", 50)       # must not raise
    assert summary["broken_unique"] == 1
    wb = load_workbook(str(out))
    all_links = [[c.value for c in row] for row in wb["All Links"].iter_rows(min_row=2)]
    assert any(row[2] == "Kitchen island" for row in all_links)                      # the character is dropped
    cell = next(c for row in wb["Broken Links"].iter_rows(min_row=2) for c in row if str(c.value).startswith("="))
    assert cell.data_type == "s" and cell.value == '=HYPERLINK("x")'                 # text, not a formula


def test_report_says_when_the_page_cap_cut_the_crawl_short(monkeypatch, tmp_path):
    site = {"https://site.test/": (200, "".join('<a href="/p%d">p</a>' % i for i in range(6)))}
    site.update({"https://site.test/p%d" % i: (200, "<p>ok</p>") for i in range(6)})
    run_crawl(monkeypatch, site, max_pages=3)
    assert len(cs.pages_crawled) == 3 and cs.crawl_state["not_crawled"] == 4
    out = tmp_path / "capped.xlsx"
    cs.write_report(str(out), "https://site.test/", "site.test", 3)
    rows = {r[0].value: r[1].value for r in load_workbook(str(out))["Summary"].iter_rows(min_row=4) if r[0].value}
    assert "INCOMPLETE" in str(rows["Pages found but NOT crawled (cap reached)"])

    for store in (cs.status_cache, cs.link_records, cs.pages_crawled, cs.queued_pages, cs.crawl_state):
        store.clear()
    run_crawl(monkeypatch, site, max_pages=50)                                        # a full crawl says 0
    cs.write_report(str(out), "https://site.test/", "site.test", 50)
    rows = {r[0].value: r[1].value for r in load_workbook(str(out))["Summary"].iter_rows(min_row=4) if r[0].value}
    assert len(cs.pages_crawled) == 7 and rows["Pages found but NOT crawled (cap reached)"] == 0
