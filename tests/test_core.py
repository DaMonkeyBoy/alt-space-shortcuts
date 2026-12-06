"""Checks for the parts that don't need Windows. Run:  python -m pytest tests"""
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "app"))
import shortcuts as sc  # noqa: E402


def make(tmp_path):
    return sc.Store(tmp_path / "shortcuts.json")


def test_first_run_has_examples(tmp_path):
    st = make(tmp_path)
    assert st.find("yt").name == "YouTube"
    assert st.settings["first_run"] is True
    assert (tmp_path / "shortcuts.json").exists()


def test_add_change_delete(tmp_path):
    st = make(tmp_path)
    st.delete(st.find("news"))
    item = st.upsert(" News ", "BBC", "bbc.co.uk")
    assert item.code == "news" and item.links == ["https://bbc.co.uk"]
    st.upsert("bbc", "BBC News", "https://www.bbc.com/news", editing=item)
    again = make(tmp_path)                       # saved to disk
    assert again.find("news") is None and again.find("bbc").name == "BBC News"
    again.delete(again.find("bbc"))
    assert make(tmp_path).find("bbc") is None


def test_problems(tmp_path):
    st = make(tmp_path)
    assert "already used" in st.problem("yt", "", "x.com")
    assert st.problem("yt", "", "x.com", editing=st.find("yt")) == ""
    assert "built-in" in st.problem("edit", "", "x.com")
    assert "type a shortcut" in st.problem("  ", "", "x.com")
    assert "paste" in st.problem("new", "", " ")


def test_search_order(tmp_path):
    st = make(tmp_path)
    st.upsert("ytm", "YouTube Music", "music.youtube.com")
    res = sc.search("yt", st)
    assert res[0].item.code == "yt"              # exact code wins
    assert res[1].item.code == "ytm"
    assert sc.search("youtube", st)[0].item.name.startswith("YouTube")
    assert sc.search("gogle", st)[0].item.code == "g"   # typo still finds something


def test_search_offers_add_and_commands(tmp_path):
    st = make(tmp_path)
    assert sc.search("zzq", st)[-1].kind == "add"
    assert sc.search("edit", st)[0].kind == "command"
    assert all(r.kind != "add" for r in sc.search("yt", st))


def test_broken_file_is_kept(tmp_path):
    p = tmp_path / "shortcuts.json"
    p.write_text("{not json")
    st = sc.Store(p)
    assert st.items == [] and list(tmp_path.glob("*.broken-*.json"))


def test_link_kinds(tmp_path):
    assert sc.link_kind("https://a.com") == "web"
    assert sc.link_kind("youtube.com") == "web"
    assert sc.link_kind(str(tmp_path)) == "folder"
    f = tmp_path / "a.txt"; f.write_text("x")
    assert sc.link_kind(str(f)) == "file"
    assert sc.link_kind(r"C:\Users\me\notes.docx") == "file"
    assert sc.clean_link("mailto:a@b.com") == "mailto:a@b.com"


def test_several_links(tmp_path):
    st = make(tmp_path)
    item = st.upsert("alldv", "Dev tabs", "github.com\n\n  stackoverflow.com \nhttps://claude.ai\n")
    assert item.links == ["https://github.com", "https://stackoverflow.com", "https://claude.ai"]
    assert item.kind() == "many" and item.describe().startswith("3 tabs: github.com")
    assert make(tmp_path).find("alldv").links == item.links


def test_old_single_link_files_still_load(tmp_path):
    p = tmp_path / "shortcuts.json"
    p.write_text(json.dumps({"shortcuts": [{"code": "yt", "name": "YouTube",
                                            "link": "https://youtube.com"}]}))
    assert sc.Store(p).find("yt").links == ["https://youtube.com"]


def test_open_links_checks_missing_files_first(tmp_path, monkeypatch):
    opened = []
    monkeypatch.setattr(sc, "open_link", opened.append)
    import pytest
    with pytest.raises(FileNotFoundError):
        sc.open_links(["https://a.com", str(tmp_path / "gone.txt")])
    assert opened == []


SP = "https://contoso.sharepoint.com"


def test_office_detection():
    assert sc.office_app(f"{SP}/sites/Fin/Shared%20Documents/Budget.xlsx") == "ms-excel"
    assert sc.office_app(f"{SP}/:x:/s/Fin/EabcDEF?e=123") == "ms-excel"
    assert sc.office_app(f"{SP}/:w:/r/sites/Fin/_layouts/15/Doc.aspx?sourcedoc=%7Bx%7D&file=Plan.docx") == "ms-word"
    assert sc.office_app(f"{SP}/:p:/g/personal/me/Eabc") == "ms-powerpoint"
    assert sc.office_app("https://www.youtube.com") is None
    assert sc.office_app(r"C:\files\a.xlsx") is None          # local files already open in Excel
    assert sc.is_cloud_office(f"{SP}/:x:/s/Fin/Eabc")
    assert not sc.is_cloud_office("https://example.com/report.xlsx")


def test_desktop_links():
    direct = f"{SP}/sites/Fin/Shared%20Documents/Budget.xlsx"
    assert sc.desktop_link(direct + "?web=1") == "ms-excel:ofe|u|" + direct
    assert sc.desktop_link(f"{SP}/:x:/r/sites/Fin/Shared%20Documents/Budget.xlsx?d=w1&csf=1&web=1") \
        == "ms-excel:ofe|u|" + direct
    share = f"{SP}/:x:/s/Fin/EabcDEF?e=123"
    assert sc.desktop_link(share) == "ms-excel:ofe|u|" + share
    assert sc.desktop_link("https://www.youtube.com") == "https://www.youtube.com"


def test_desktop_setting_saved_and_used(tmp_path, monkeypatch):
    st = make(tmp_path)
    item = st.upsert("budget", "Budget", f"{SP}/sites/Fin/Shared%20Documents/Budget.xlsx?web=1\nyoutube.com",
                     desktop_app=True)
    again = make(tmp_path).find("budget")
    assert again.desktop_app and "desktop app" in again.describe()
    opened = []
    monkeypatch.setattr(sc, "open_link", opened.append)
    monkeypatch.setattr(sc.threading, "Thread", lambda target, daemon: type("T", (), {"start": lambda self: target()})())
    monkeypatch.setattr(sc.time, "sleep", lambda s: None)
    sc.open_links(item.links, item.desktop_app)
    assert opened == [f"ms-excel:ofe|u|{SP}/sites/Fin/Shared%20Documents/Budget.xlsx", "https://youtube.com"]


def test_scheme_links_kept():
    assert sc.clean_link("ms-excel:ofe|u|https://a.sharepoint.com/x.xlsx").startswith("ms-excel:")
    assert sc.link_kind("ms-excel:ofe|u|https://a.sharepoint.com/x.xlsx") == "web"


def test_generous_sharepoint_detection():
    for link in [
        "https://acme.sharepoint.com/:x:/r/sites/Ops/_layouts/15/Doc.aspx?sourcedoc=%7BAB%7D&action=edit",
        "https://acme-my.sharepoint.com/:x:/g/personal/kim_acme_com/EaBc?e=xy",
        "https://acme.sharepoint.com/sites/Ops/_layouts/15/Doc.aspx?sourcedoc={AB}&file=Q4.xlsx&action=default",
        "https://acme.sharepoint.com/sites/Ops/_layouts/15/Doc.aspx?sourcedoc={AB}",
        "https://acme.sharepoint.com/sites/Ops/Shared%20Documents/Q4.xlsx",
    ]:
        assert sc.is_cloud_office(link), link
        assert sc.desktop_link(link).startswith("ms-excel:ofe|u|https://")


def test_custom_domains_and_forced_links():
    custom = "https://eu001-sp.example.com/:x:/r/sites/Team/_layouts/15/Doc.aspx?sourcedoc=%7BAB%7D"
    assert sc.is_cloud_office(custom)
    assert sc.desktop_link(custom).startswith("ms-excel:ofe|u|")
    odd = "https://links.example.com/aB3xYz9QwE"
    assert sc.desktop_link(odd) == odd
    assert sc.desktop_link(odd, force=True) == "ms-excel:ofe|u|" + odd
    assert not sc.is_cloud_office("https://www.youtube.com/watch?v=x")
