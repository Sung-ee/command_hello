from __future__ import annotations

import argparse
import datetime as dt
import json
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable
from xml.sax.saxutils import escape
from zipfile import ZIP_DEFLATED, ZipFile


@dataclass
class ServiceItem:
    category: str
    name: str
    unit_price: float
    quantity: float
    period_months: int = 1
    discount_rate: float = 0.0

    @property
    def subtotal(self) -> float:
        return self.unit_price * self.quantity * self.period_months

    @property
    def discount_amount(self) -> float:
        return self.subtotal * self.discount_rate

    @property
    def total(self) -> float:
        return self.subtotal - self.discount_amount


@dataclass
class Quote:
    customer: str
    currency: str
    tax_rate: float
    created_at: str
    items: list[ServiceItem]

    @property
    def supply_total(self) -> float:
        return sum(item.total for item in self.items)

    @property
    def tax(self) -> float:
        return self.supply_total * self.tax_rate

    @property
    def grand_total(self) -> float:
        return self.supply_total + self.tax


HEADERS = [
    "구분",
    "서비스",
    "단가",
    "수량",
    "기간(개월)",
    "소계",
    "할인율",
    "할인 금액",
    "합계",
]


def parse_quote(path: Path) -> Quote:
    payload = json.loads(path.read_text(encoding="utf-8"))
    items = [
        ServiceItem(
            category=i["category"],
            name=i["name"],
            unit_price=float(i["unit_price"]),
            quantity=float(i["quantity"]),
            period_months=int(i.get("period_months", 1)),
            discount_rate=float(i.get("discount_rate", 0.0)),
        )
        for i in payload["items"]
    ]
    return Quote(
        customer=payload["customer"],
        currency=payload.get("currency", "KRW"),
        tax_rate=float(payload.get("tax_rate", 0.1)),
        created_at=payload.get("created_at", dt.date.today().isoformat()),
        items=items,
    )


def _col_name(index: int) -> str:
    # 1-indexed column number to Excel name
    name = ""
    while index:
        index, rem = divmod(index - 1, 26)
        name = chr(65 + rem) + name
    return name


def _cell(ref: str, value: str | float | int, cell_type: str | None = None) -> str:
    if isinstance(value, str):
        escaped = escape(value)
        return f'<c r="{ref}" t="inlineStr"><is><t>{escaped}</t></is></c>'
    if cell_type:
        return f'<c r="{ref}" t="{cell_type}"><v>{value}</v></c>'
    return f'<c r="{ref}"><v>{value}</v></c>'


def _row_xml(row_idx: int, values: Iterable[str | float | int]) -> str:
    cells = []
    for col_idx, value in enumerate(values, start=1):
        ref = f"{_col_name(col_idx)}{row_idx}"
        cells.append(_cell(ref, value))
    return f'<row r="{row_idx}">' + "".join(cells) + "</row>"


def quote_to_xlsx(quote: Quote, output_path: Path) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)

    rows = []
    rows.append(_row_xml(1, ["클라우드 서비스 견적서"]))
    rows.append(_row_xml(2, ["고객사", quote.customer]))
    rows.append(_row_xml(3, ["작성일", quote.created_at]))
    rows.append(_row_xml(4, ["통화", quote.currency]))
    rows.append(_row_xml(6, HEADERS))

    row_idx = 7
    for item in quote.items:
        rows.append(
            _row_xml(
                row_idx,
                [
                    item.category,
                    item.name,
                    item.unit_price,
                    item.quantity,
                    item.period_months,
                    item.subtotal,
                    item.discount_rate,
                    item.discount_amount,
                    item.total,
                ],
            )
        )
        row_idx += 1

    rows.append(_row_xml(row_idx + 1, ["공급가액", "", "", "", "", "", "", "", quote.supply_total]))
    rows.append(_row_xml(row_idx + 2, ["부가세", "", "", "", "", "", "", "", quote.tax]))
    rows.append(_row_xml(row_idx + 3, ["총 견적", "", "", "", "", "", "", "", quote.grand_total]))

    dimension = f"A1:I{row_idx + 3}"

    sheet_xml = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="{dimension}"/>
  <sheetData>
    {''.join(rows)}
  </sheetData>
</worksheet>
'''

    workbook_xml = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="견적서" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>
'''

    rels_xml = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>
'''

    workbook_rels_xml = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>
'''

    content_types_xml = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>
'''

    with ZipFile(output_path, "w", compression=ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml)
        zf.writestr("_rels/.rels", rels_xml)
        zf.writestr("xl/workbook.xml", workbook_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels_xml)
        zf.writestr("xl/worksheets/sheet1.xml", sheet_xml)


def main() -> None:
    parser = argparse.ArgumentParser(description="클라우드 서비스 견적서를 엑셀(.xlsx)로 생성합니다.")
    parser.add_argument("--input", required=True, help="견적 입력 JSON 파일 경로")
    parser.add_argument("--output", default="quote.xlsx", help="출력 xlsx 파일 경로")
    args = parser.parse_args()

    quote = parse_quote(Path(args.input))
    quote_to_xlsx(quote, Path(args.output))
    print(f"견적서 생성 완료: {args.output}")


if __name__ == "__main__":
    main()
