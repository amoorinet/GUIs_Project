import pytest
from project import load_data, filter_data, get_headers_and_filters
import pandas as pd

# Assuming 'GUI PROJECT.xlsx' is present and correctly formatted in the working directory for the tests

def test_load_data():
    raw_data, date_columns = load_data('GUI PROJECT.xlsx')
    assert not raw_data.empty, "Raw data should not be empty"
    for col in date_columns:
        assert pd.api.types.is_datetime64_any_dtype(raw_data[col]), f"{col} should be in datetime format"

def test_get_headers_and_filters():
    headers, filter_col, date_col = get_headers_and_filters("Ground Floor Wall Panel")
    assert headers == ['villa', 'Zone', 'Cluster', 'Ground WP Floor %', 'Ground WP Floor Date']
    assert filter_col == 'Ground WP Floor %'
    assert date_col == 'Ground WP Floor Date'

def test_filter_data():
    raw_data, _ = load_data('GUI PROJECT.xlsx')
    filtered_data, headers = filter_data(raw_data, "Ground Floor Wall Panel", "Cluster 1", "Zone1", "2023-01-01", "2023-12-31")
    assert not filtered_data.empty, "Filtered data should not be empty for valid date range"
    assert 'Ground WP Floor %' in filtered_data.columns, "Filtered data should contain correct columns"

if __name__ == '__main__':
    pytest.main()
