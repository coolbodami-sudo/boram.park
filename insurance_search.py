from dataclasses import dataclass
from typing import Iterable, List
import argparse


@dataclass(frozen=True)
class InsuranceProduct:
    name: str
    category: str
    monthly_premium: int
    min_age: int
    max_age: int
    tags: tuple[str, ...]


SAMPLE_PRODUCTS: tuple[InsuranceProduct, ...] = (
    InsuranceProduct("안심 건강보험", "건강", 35000, 20, 65, ("입원", "수술", "실손")),
    InsuranceProduct("든든 암보험", "암", 42000, 25, 70, ("암진단", "재진단", "면책")),
    InsuranceProduct("스마트 운전자보험", "운전자", 18000, 19, 75, ("벌금", "변호사", "사고")),
    InsuranceProduct("우리집 화재보험", "화재", 12000, 20, 80, ("화재", "누수", "배상책임")),
)


def search_products(
    products: Iterable[InsuranceProduct],
    keyword: str | None = None,
    age: int | None = None,
    max_premium: int | None = None,
) -> List[InsuranceProduct]:
    """간단한 조건 필터링 기반 보험 상품 검색 함수."""
    result = []
    keyword_lower = keyword.lower() if keyword else None

    for product in products:
        if keyword_lower:
            searchable = " ".join((product.name, product.category, *product.tags)).lower()
            if keyword_lower not in searchable:
                continue

        if age is not None and not (product.min_age <= age <= product.max_age):
            continue

        if max_premium is not None and product.monthly_premium > max_premium:
            continue

        result.append(product)

    return result


def format_products(products: Iterable[InsuranceProduct]) -> str:
    lines = []
    for item in products:
        lines.append(
            f"- {item.name} | 카테고리: {item.category} | 월보험료: {item.monthly_premium:,}원 "
            f"| 가입연령: {item.min_age}~{item.max_age}세 | 태그: {', '.join(item.tags)}"
        )
    return "\n".join(lines) if lines else "조건에 맞는 상품이 없습니다."


def main() -> None:
    parser = argparse.ArgumentParser(description="테스트용 보험 상품 검색")
    parser.add_argument("--keyword", help="상품명/카테고리/태그 검색 키워드")
    parser.add_argument("--age", type=int, help="가입자 나이")
    parser.add_argument("--max-premium", type=int, help="월 보험료 상한")
    args = parser.parse_args()

    matched = search_products(
        SAMPLE_PRODUCTS,
        keyword=args.keyword,
        age=args.age,
        max_premium=args.max_premium,
    )
    print(format_products(matched))


if __name__ == "__main__":
    main()
