"""짝 맞추기(계산만): 고객 PO · 공장 출하 · 고객 CI/DN 을 한 고객 안에서 맞춘다. 가짜(ACME) 자료."""
from decimal import Decimal

from archive.matching import Cidn, Po, PoLine, ShipLine, Shipment, match

D = Decimal


def po(no="PO-1", day="2026-03-01", lines=(("0120A001", "10", "900"), ("0120A002", "4", "100"))):
    return Po(no, day, "ACME Cooling", [PoLine(i, part, f"품명{i}", D(qty), D(price) if price else None)
                                         for i, (part, qty, price) in enumerate(lines, start=1)], f"{no}.pdf")


def ship(number="DN-1", order="ORD-1", day="2026-03-20", lines=(("ACMEA-00000001", "10", "ACMEA/X", "700"), ("ACMEB-00000002", "4", "", "80")),
         order_day="2026-03-05"):
    return Shipment(number, order, order_day, day, [ShipLine(code, D(qty), spec, D(price) if price else None)
                                                    for code, qty, spec, price in lines])


def cidn(no="PO-1", day="2026-03-21", lines=(("0120A001", "10"), ("0120A002", "4"))):
    return Cidn(no, day, [(part, D(qty)) for part, qty in lines], f"CIDN_{no}.xlsx")


def one(result):
    done, problems = result
    assert len(done) == 1, (done, problems)
    return done[0]


def test_po_alone_is_an_open_order():
    out = one(match([po()], [], []))
    assert [(l.line, l.part, l.ordered, l.shipped, l.factory) for l in out.lines] == [(1, "0120A001", D(10), D(0), ""), (2, "0120A002", D(4), D(0), "")]
    assert out.factory_order == "" and out.date == "2026-03-01"


def test_complete_order_pairs_codes_by_quantity_through_the_customer_cidn():
    out = one(match([po()], [ship()], [cidn()]))
    assert [(l.part, l.shipped, l.factory, l.spec, l.how, l.last_ship) for l in out.lines] == [
        ("0120A001", D(10), "ACMEA-00000001", "ACMEA/X", "수량", "2026-03-20"), ("0120A002", D(4), "ACMEB-00000002", "", "수량", "2026-03-20")]
    assert out.factory_order == "ORD-1"


def test_same_quantities_use_price_order_and_say_so():
    lines = (("0120A001", "12", "900"), ("0120A002", "12", "100"))
    s = ship(lines=(("ACMEB-00000002", "12", "", "80"), ("ACMEA-00000001", "12", "", "700")))
    out = one(match([po(lines=lines)], [s], [cidn(lines=(("0120A001", "12"), ("0120A002", "12")))]))
    assert [(l.part, l.factory, l.how) for l in out.lines] == [("0120A001", "ACMEA-00000001", "단가 순서"), ("0120A002", "ACMEB-00000002", "단가 순서")]


def test_same_quantities_without_prices_keep_quantities_but_no_codes():
    lines = (("0120A001", "12", ""), ("0120A002", "12", ""))
    s = ship(lines=(("ACMEB-00000002", "12", "", ""), ("ACMEA-00000001", "12", "", "")))
    out = one(match([po(lines=lines)], [s], [cidn(lines=(("0120A001", "12"), ("0120A002", "12")))]))
    assert [(l.shipped, l.factory) for l in out.lines] == [(D(12), ""), (D(12), "")]
    assert out.factory_order == "ORD-1" and any("가릴 수 없" in n for n in out.notes)


def test_without_customer_cidn_the_only_po_that_fits_is_taken():
    out = one(match([po()], [ship()], []))
    assert [(l.shipped, l.factory) for l in out.lines] == [(D(10), "ACMEA-00000001"), (D(4), "ACMEB-00000002")]


def test_two_pos_that_fit_are_both_left_out():
    done, problems = match([po("PO-1"), po("PO-2", day="2026-03-02")], [ship()], [])
    assert done == []
    text = " | ".join(f"{p.what}: {p.why}" for p in problems)
    assert "DN-1" in text and "PO-1" in text and "PO-2" in text and "여럿" in text


def test_customer_cidn_decides_between_two_pos():
    done, problems = match([po("PO-1"), po("PO-2", day="2026-03-02")], [ship()], [cidn("PO-2")])
    assert problems == []
    by = {p.po_no: p for p in done}
    assert by["PO-2"].factory_order == "ORD-1" and by["PO-2"].lines[0].shipped == D(10)
    assert by["PO-1"].lines[0].shipped == D(0) and by["PO-1"].factory_order == ""


def test_rest_of_the_same_factory_order_follows_the_first_shipment():
    first = ship("DN-1", lines=(("ACMEA-00000001", "6", "", ""),))
    rest = ship("DN-2", day="2026-04-02", lines=(("ACMEA-00000001", "4", "", ""), ("ACMEB-00000002", "4", "", "")))
    done, problems = match([po("PO-1"), po("PO-2", day="2026-03-02")], [first, rest],
                           [cidn("PO-1", lines=(("0120A001", "6"),))])
    assert problems == []                                   # 둘째 출하는 고객 CI 가 없지만 같은 공장 PO 번호라 PO-1 이다
    by = {p.po_no: p for p in done}
    assert [(l.shipped, l.factory, l.last_ship) for l in by["PO-1"].lines] == [(D(10), "ACMEA-00000001", "2026-04-02"), (D(4), "ACMEB-00000002", "2026-04-02")]
    assert by["PO-2"].lines[0].shipped == D(0)


def test_partial_shipment_leaves_the_rest():
    s = ship(lines=(("ACMEA-00000001", "6", "", ""),))
    out = one(match([po()], [s], [cidn(lines=(("0120A001", "6"),))]))
    assert [(l.ordered, l.shipped) for l in out.lines] == [(D(10), D(6)), (D(4), D(0))]
    assert out.lines[0].factory == "ACMEA-00000001" and out.lines[1].factory == ""


def test_more_than_ordered_leaves_the_po_out():
    done, problems = match([po()], [ship(lines=(("ACMEA-00000001", "11", "", ""),))], [cidn(lines=(("0120A001", "11"),))])
    assert done == [] and any("주문 수량" in p.why or "남은 수량" in p.why for p in problems)


def test_customer_cidn_without_factory_documents_still_counts_the_shipment():
    out = one(match([po()], [], [cidn()]))
    assert [(l.shipped, l.factory, l.last_ship) for l in out.lines] == [(D(10), "", "2026-03-21"), (D(4), "", "2026-03-21")]
    assert out.factory_order == ""


def test_same_po_twice_is_one_po_but_two_different_ones_are_left_out():
    assert len(match([po(), po()], [], [])[0]) == 1
    done, problems = match([po(), po(lines=(("0120A001", "9", ""),))], [], [])
    assert done == [] and "PO-1" in problems[0].what and "내용이 다릅니다" in problems[0].why


def test_po_with_the_same_item_on_two_lines_is_left_out():
    done, problems = match([po(lines=(("0120A001", "5", ""), ("0120A001", "5", "")))], [], [])
    assert done == [] and "두 줄" in problems[0].why


def test_shipment_that_fits_no_po_is_reported_alone():
    done, problems = match([po()], [ship(lines=(("ACMEZ-00000009", "99", "", ""),))], [])
    assert len(done) == 1 and done[0].lines[0].shipped == D(0)
    assert "DN-1" in problems[0].what and "맞는 PO 가 없습니다" in problems[0].why


def test_factory_documents_and_an_unmatched_customer_cidn_on_one_po_are_not_added_together():
    """고객 CI 와 공장 서류의 수량이 달라 같은 출하인지 알 수 없다 — 더하면 두 번 셀 수 있다."""
    done, problems = match([po()], [ship(lines=(("ACMEA-00000001", "5", "", ""),))], [cidn(lines=(("0120A001", "6"),))])
    assert done == [] and any("같은 출하인지" in p.why for p in problems)


def test_factory_order_date_before_the_po_date_is_not_that_po():
    done, problems = match([po(day="2026-03-10")], [ship(order_day="2026-03-05", day="2026-03-06")], [])
    assert done[0].lines[0].shipped == D(0) and "DN-1" in problems[0].what


def test_item_codes_match_whatever_prefix_or_case_the_documents_use():
    out = one(match([po(lines=(("PCT-0120A001", "10", ""),))], [ship(lines=(("ACMEA-00000001", "10", "", ""),))],
                    [cidn(lines=(("0120a001", "10"),))]))
    assert out.lines[0].part == "PCT-0120A001" and out.lines[0].factory == "ACMEA-00000001"


def test_two_factory_order_numbers_on_one_po_leave_it_out():
    """PO 하나에 공장 주문은 하나다. 둘이 맞춰지면 다른 PO 의 출하가 섞였을 수 있다."""
    a = ship("DN-1", "ORD-1", lines=(("ACMEA-00000001", "10", "", ""),))
    b = ship("DN-2", "ORD-2", day="2026-04-01", lines=(("ACMEB-00000002", "4", "", ""),))
    done, problems = match([po()], [a, b], [cidn(lines=(("0120A001", "10"),)), cidn(day="2026-04-02", lines=(("0120A002", "4"),))])
    assert done == [] and any("공장 PO 번호가 둘" in p.why for p in problems)


def test_two_shipments_with_the_same_quantities_and_one_customer_cidn_are_not_guessed():
    """PO-1 의 출하(고객 CI 없음)와 PO-2 의 출하가 수량이 같다. 고객 CI 는 PO-2 것 하나뿐 — 먼저 온 출하에 붙이면 틀린다."""
    lines = (("0120A001", "5", ""),)
    s1 = ship("DN-1", "ORD-1", day="2026-03-20", lines=(("ACMEA-00000001", "5", "", ""),))
    s2 = ship("DN-2", "ORD-2", day="2026-03-25", lines=(("ACMEB-00000002", "5", "", ""),))
    done, problems = match([po("PO-1", lines=lines), po("PO-2", day="2026-03-02", lines=(("0120A009", "5", ""),))], [s1, s2],
                           [cidn("PO-2", day="2026-03-26", lines=(("0120A009", "5"),))])
    assert done == [] and any("어느 것과 같은 출하인지" in p.why for p in problems)


def test_customer_cidn_far_from_the_factory_date_is_another_shipment():
    """공장 출하(3월)와 고객 CI(9월)는 수량이 같아도 같은 출하로 보지 않는다 — 더하면 두 번 셀 수 있어 그 PO 는 넣지 않는다."""
    s = ship(lines=(("ACMEA-00000001", "5", "", ""),))
    done, problems = match([po()], [s], [cidn(day="2026-09-21", lines=(("0120A001", "5"),))])
    assert done == [] and any("같은 출하인지" in p.why for p in problems)


def test_same_quantity_cidns_for_different_items_count_quantities_but_give_no_code():
    lines = (("0120A001", "1", ""), ("0120A002", "1", ""))
    s = ship(lines=(("ACMEA-00000001", "1", "", ""),))
    out = one(match([po(lines=lines)], [s], [cidn(day="2026-03-21", lines=(("0120A001", "1"),)), cidn(day="2026-03-22", lines=(("0120A002", "1"),))]))
    assert [(l.shipped, l.factory) for l in out.lines] == [(D(1), ""), (D(1), "")] and out.factory_order == "ORD-1"


def test_factory_documents_that_disagree_block_the_po_unless_the_customer_cidn_explains_the_shipment():
    broken = Shipment("DN-1", "ORD-1", "2026-03-05", "2026-03-20", [ShipLine("ACMEA-00000001", D(9))], "공장 CI 와 DN 의 수량이 다름",
                      [ShipLine("ACMEA-00000001", D(10))])
    done, problems = match([po()], [broken], [])
    assert done == [] and any("확정할 수 없습니다" in p.why for p in problems)
    out = one(match([po()], [broken], [cidn(lines=(("0120A001", "10"),))]))     # 고객 CI 가 수량을 말해 준다. 공장 코드는 넣지 않는다
    assert [(l.shipped, l.factory) for l in out.lines] == [(D(10), ""), (D(0), "")]


def test_shipment_that_cannot_be_placed_on_a_line_leaves_its_po_out_instead_of_counting_nothing():
    """수량이 같은 두 줄 가운데 일부만 왔다: 어느 줄인지 모른다. 그 PO 를 「출하 0」으로 넣으면 틀린다."""
    lines = (("0120A001", "4", ""), ("0120A002", "4", ""))
    done, problems = match([po(lines=lines)], [ship(lines=(("ACMEA-00000001", "2", "", ""),))], [])
    assert done == [] and any("어느 줄인지" in p.why for p in problems)


def test_a_blocked_po_still_counts_as_a_place_the_shipment_could_belong_to():
    """PO-1 은 넣지 못하게 됐지만 그 출하가 PO-1 의 것일 수 있다 — PO-2 에 붙이지 않는다."""
    twice = po("PO-1", lines=(("0120A001", "5", ""), ("0120A001", "5", "")))          # 같은 품목 두 줄이라 넣지 못하는 PO
    other = po("PO-2", day="2026-03-02", lines=(("0120A007", "5", ""),))
    done, problems = match([twice, other], [ship(lines=(("ACMEA-00000001", "5", "", ""),))], [])
    assert done == [] and any("PO-2" in p.what and "후보 PO 가 여럿" in p.why for p in problems)
