import pandas as pd
import pytest

from index import build_chart
from pipeline import transform_dataframe, validate_dataframe


@pytest.mark.parametrize("chart_type", ["Barras", "Pizza", "Linha"])
def test_chart_allows_same_column_for_category_and_numeric_value(chart_type):
    df = pd.DataFrame({"amount": [1, 1, 2]})

    figure = build_chart(df, chart_type, "amount", "amount")

    assert figure is not None


def test_bar_chart_allows_numeric_value_as_color_dimension():
    df = pd.DataFrame({"category": ["A", "A", "B"], "amount": [1, 2, 2]})

    figure = build_chart(df, "Barras", "category", "amount", "amount")

    assert figure is not None


def test_validation_reports_missing_columns_nulls_duplicates_and_invalid_types():
    df = pd.DataFrame(
        {
            "amount": ["12.5", "not-a-number", None],
            "date": ["31/01/2025", "not-a-date", "01/02/2025"],
        }
    )

    report = validate_dataframe(
        df,
        required_columns=["customer_id"],
        date_columns=["date"],
        numeric_columns=["amount"],
    )

    assert "missing_required_column" in report["issue_code"].tolist()
    assert "null_value" in report["issue_code"].tolist()
    assert "invalid_numeric" in report["issue_code"].tolist()
    assert "invalid_date" in report["issue_code"].tolist()
    assert report.loc[report["issue_code"] == "invalid_numeric", "row_number"].tolist() == [2]


def test_validation_reports_all_rows_in_a_duplicate_pair():
    df = pd.DataFrame({"id": [1, 1, 2]})

    report = validate_dataframe(df)

    duplicates = report.loc[report["issue_code"] == "duplicate_row"]
    assert duplicates["row_number"].tolist() == [1, 2]


def test_validation_detects_duplicates_removed_from_the_cleaned_dataframe():
    original = pd.DataFrame({"id": [1, 1, 2]})
    cleaned = original.drop_duplicates().reset_index(drop=True)

    report = validate_dataframe(cleaned, duplicate_source=original)

    duplicates = report.loc[report["issue_code"] == "duplicate_row"]
    assert duplicates["row_number"].tolist() == [1, 2]


def test_transform_converts_selected_types_without_mutating_source():
    df = pd.DataFrame({"amount": ["1,25", "2,50"], "date": ["31/01/2025", "01/02/2025"]})

    transformed = transform_dataframe(
        df, date_columns=["date"], numeric_columns=["amount"]
    )

    assert pd.api.types.is_numeric_dtype(transformed["amount"])
    assert pd.api.types.is_datetime64_any_dtype(transformed["date"])
    assert df["amount"].tolist() == ["1,25", "2,50"]
