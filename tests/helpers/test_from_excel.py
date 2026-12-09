"""Unit tests for the from_excel function"""
import pandas as pd
import pytest

from pandasai.helpers.from_excel import from_excel


class TestFromExcel:
    """Unit tests for the from_excel function"""

    @pytest.fixture
    def mock_df(self):
        return pd.DataFrame({"A": [1, 2, 3]})

    # patch pandas.read_excel
    def mock_read_excel(*args, **kwargs):
        return pd.DataFrame({"A": [1, 2, 3]})

    @pytest.fixture
    def excel_path(self, tmp_path):
        path = tmp_path / "from_excel_data.xlsx"
        path.write_bytes(b"")
        return str(path)

    def test_active_sheet(self, mock_df, monkeypatch, excel_path):
        monkeypatch.setattr(pd, "read_excel", self.mock_read_excel)
        df = from_excel(excel_path)
        assert df.values.tolist() == mock_df.values.tolist()

    def test_sheet_name(self, mock_df, monkeypatch, excel_path):
        monkeypatch.setattr(pd, "read_excel", self.mock_read_excel)
        df = from_excel(excel_path, sheet="Sheet1")
        assert df.values.tolist() == mock_df.values.tolist()
