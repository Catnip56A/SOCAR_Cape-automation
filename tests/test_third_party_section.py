"""1.0.30: an AZN template that carries its own Third Party Activities section is filled, not given a second one;
templates without it still get it inserted; the USD section is found by its title."""
import openpyxl

import harness as H
from ctr_tools import builder_azn as Z

NEW = H.INPUTS / "AZN_TEMPLATE_NEW.xlsx"


def _template():
    if not NEW.is_file():
        raise H.Skip("no AZN template with the section")
    return NEW


def _mp(n):
    return [{"description": f"Role {i}", "comment": "", "num_employees": 1, "quantity": 10, "uom": "Hours",
             "rate_azn": 2, "nationality": "NAT"} for i in range(n)]


def _tp(n, qty=1):
    return [{"description": f"Vehicle {i}", "quantity": qty, "duration": 2, "uom": "Days", "rate_azn": 5,
             "markup": 0.05} for i in range(n)]


def _build(name, support, other, third, template=None):
    out = H.SANDBOX / "out" / name
    out.mkdir(parents=True, exist_ok=True)
    path = Z.build_azn(_mp(support), _mp(other), template or _template(), out, "999", third_party_rows=third)
    return openpyxl.load_workbook(path).worksheets[0]


def _row(ws, text, col=1):
    return next(r for r in range(1, ws.max_row + 1) if str(ws.cell(r, col).value or "").strip() == text)


def _titles(ws):
    return sum(str(ws.cell(r, 1).value or "").strip() == "Third Party Activities" for r in range(1, ws.max_row + 1))


def _check(ws, lines, manpower_extra=0):
    """One section, its total and the Summary line wired to it, the right rows showing."""
    assert _titles(ws) == 1
    title, total = _row(ws, "Third Party Activities"), _row(ws, "Total Third Party Activities")
    first = title + 2
    assert ws.cell(total, 7).value == f"=SUM(G{first}:G{total - 1})"
    visible = [r for r in range(first, total) if not ws.row_dimensions[r].hidden]
    assert visible == list(range(first, first + max(lines, 1))), (visible[:3], len(visible))
    summary = _row(ws, "Total Other Activities", 2)
    assert ws.cell(summary, 7).value == f"=G{total}"
    grand = _row(ws, "Estimated CTR Total")
    assert ws.cell(grand, 7).value == f"=SUM(G{summary - 2}:G{summary + 1})", ws.cell(grand, 7).value
    # nothing outside the section is hidden by the flags the template had for its blank lines
    for text, col in (("Total Offshore Activities", 1), ("Summary", 1), ("Total Third Party Activities", 1),
                      ("Commercial:", 1), ("Estimated CTR Total", 1)):
        assert not ws.row_dimensions[_row(ws, text, col)].hidden, text
    assert int(str(ws.print_area).split("$")[-1]) >= _row(ws, "Date:")


def test_template_section_is_filled():
    ws = _build("tp_fill", 1, 2, _tp(3))
    _check(ws, 3)
    r = _row(ws, "Vehicle 0", 3)
    assert r == 72 and str(ws.cell(r, 7).value).startswith(f"=B{r}*F{r}*")


def test_no_transport_leaves_one_blank_line_and_a_zero_total():
    ws = _build("tp_none", 1, 2, [])
    _check(ws, 0)
    assert all(ws.cell(72, c).value in (None, "") for c in range(1, 8))


def test_many_manpower_rows_and_more_lines_than_the_section_holds():
    ws = _build("tp_big", 14, 55, _tp(45))
    _check(ws, 45)
    assert not ws.row_dimensions[_row(ws, "Role 54", 3)].hidden


def test_a_template_without_the_section_still_gets_one_only_when_needed():
    old = H.INPUTS / "AZN_TEMPLATE_LEGACY.xlsx"
    assert _titles(_build("old_none", 1, 2, [], old)) == 0
    assert _titles(_build("old_tp", 1, 2, _tp(2), old)) == 1


def test_a_usd_template_without_the_section_is_refused_when_there_is_usd_transport():
    from ctr_tools import builder_usd as U
    wb = openpyxl.load_workbook(H.INPUTS / "USD_TEMPLATE.xlsx")
    ws = wb.worksheets[0]
    ws.cell(_row(ws, "Third Party Activities"), 1).value = "Something else"
    broken = H.SANDBOX / "usd_no_section.xlsx"
    wb.save(broken)
    out = H.SANDBOX / "out" / "usd_broken"
    try:
        U.build_usd([], [], broken, out, "999", third_party_rows=_tp(1))
    except ValueError as exc:
        assert "Third Party Activities" in str(exc)
    else:
        raise AssertionError("accepted")
    assert not list(out.glob("*.xlsx"))
    U.build_usd([], [], broken, out, "999", third_party_rows=[])        # no USD transport: nothing to place
