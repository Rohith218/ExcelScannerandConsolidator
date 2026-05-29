import pandas as pd
import os


class ExcelReader:

    def __init__(self, file_path):

        self.file_path = file_path

        if not os.path.exists(file_path):

            raise FileNotFoundError(f"{file_path} not found")

        self.df = pd.read_excel(
            file_path,
            dtype=str,
            engine="openpyxl"
        ).fillna("")

    # ---------------- GET COLUMNS ----------------

    def get_columns(self):

        return list(self.df.columns)

    # ---------------- VALIDATE COLUMN ----------------

    def validate_column(self, column_name):

        return column_name in self.df.columns

    # ---------------- SINGLE CONDITION ----------------

    def single_condition_match(self, column_name, value):

        matched = self.df[
            self.df[column_name]
            .astype(str)
            .str.strip()
            .str.lower()
            == value.lower().strip()
        ]

        return matched.copy()

    # ---------------- MULTI CONDITION ----------------

    def multi_condition_match(self, checks):

        condition = pd.Series(
            [True] * len(self.df)
        )

        for column, value in checks.items():

            condition &= (

                self.df[column]
                .astype(str)
                .str.strip()
                .str.lower()
                == value.lower().strip()
            )

        matched_rows = self.df[condition]

        return matched_rows.copy()