# Cloud Quote Generator

클라우드 서비스 견적 데이터를 기반으로 **엑셀(.xlsx) 견적서**를 생성하는 간단한 파이썬 프로그램입니다.

## 파일 구성
- `quote_generator.py`: 견적서 생성 CLI
- `sample_quote.json`: 샘플 입력 데이터

## 사용 방법
```bash
python quote_generator.py --input sample_quote.json --output quote.xlsx
```

실행 후 `quote.xlsx` 파일이 생성되며, 엑셀에서 바로 열 수 있습니다.

## 입력 JSON 스키마
```json
{
  "customer": "고객사명",
  "currency": "KRW",
  "tax_rate": 0.1,
  "created_at": "YYYY-MM-DD",
  "items": [
    {
      "category": "컴퓨팅",
      "name": "서비스명",
      "unit_price": 80000,
      "quantity": 3,
      "period_months": 12,
      "discount_rate": 0.1
    }
  ]
}
```

- `discount_rate`: 0~1 사이 할인율 (예: 10% => `0.1`)
- `period_months`: 과금 기간(개월)
