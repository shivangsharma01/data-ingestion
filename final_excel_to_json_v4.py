import pandas as pd
import json
from datetime import datetime, date
from decimal import Decimal
import logging
from typing import Dict, List, Any, Optional, Union
from pathlib import Path
import numpy as np
from pymongo import MongoClient
import time
import random
import json
import asyncio
from openai import AsyncAzureOpenAI
import os
from dotenv import load_dotenv

load_dotenv()

logger = logging.getLogger(__name__)


class ExcelToJSONPipeline:
    SUPPORTED_EXTENSIONS = {'.xlsx', '.xls', '.csv'}

    def __init__(self, log_level: str = "INFO"):
        logging.basicConfig(
            level=getattr(logging, log_level),
            format='%(asctime)s - %(name)s - %(levelname)s - %(message)s'
        )
        self.logger = logging.getLogger(__name__)

    def insert_to_mongodb(self, 
                         data: Dict[str, Any], 
                         connection_string: str = "mongodb://localhost:27017/", 
                         db_name: str = "excel_storage", 
                         collection_name: str = "sheets") -> None:
        try:
            client = MongoClient(connection_string)
            db = client[db_name]
            collection = db[collection_name]

            documents = asyncio.run(self.prepare_for_mongodb(data))

            if not documents:
                self.logger.warning("No documents to insert.")
                return

            result = collection.insert_many(documents)
            self.logger.info(f"Inserted {len(result.inserted_ids)} documents into "
                             f"{db_name}.{collection_name}")
            
        except Exception as e:
            self.logger.error(f"Failed to insert into MongoDB: {str(e)}")
            raise
        finally:
            client.close()

    def _serialize_value(self, value: Any) -> Any:
        if pd.isna(value) or value is None:
            return None
        elif isinstance(value, (np.integer, np.int64)):
            return int(value)
        elif isinstance(value, (np.floating, np.float64)):
            return float(value) if not np.isnan(value) else None
        elif isinstance(value, np.bool_):
            return bool(value)
        elif isinstance(value, (datetime, pd.Timestamp)):
            return value.isoformat()
        elif isinstance(value, date):
            return value.isoformat()
        elif isinstance(value, Decimal):
            return float(value)
        elif isinstance(value, bytes):
            return value.decode('utf-8', errors='ignore')
        else:
            return str(value)

    def _clean_dataframe(self, df: pd.DataFrame) -> pd.DataFrame:
        df = df.dropna(how='all')  # All-NaN rows
        df = df.dropna(axis=1, how='all')  # All-NaN columns

        # Drop rows with too many missing values
        threshold = len(df.columns) * 0.2
        df = df.dropna(thresh=threshold)

        # Try to detect header row if columns are unnamed
        if len(df) > 5:
            first_row_nulls = df.iloc[0].isnull().sum()
            if first_row_nulls < len(df.columns) * 0.5:
                unnamed_count = sum('Unnamed' in str(col) for col in df.columns)
                if unnamed_count > len(df.columns) * 0.5:
                    new_header = df.iloc[0].fillna('').astype(str).tolist()
                    df.columns = [
                        f"Column_{i}" if col.strip() == '' else col.strip()
                        for i, col in enumerate(new_header)
                    ]
                    df = df.iloc[1:]  # Remove header row

        return df.reset_index(drop=True)

    def _process_dataframe(self, df: pd.DataFrame, sheet_name: str, output_format: str = 'json') -> Dict[str, Any]:
        df_original_shape = df.shape
        df = self._clean_dataframe(df)
        self.logger.info(f"Sheet '{sheet_name}': {df_original_shape} -> {df.shape} after cleaning")

        # Normalize column names
        try:
            df.columns = df.columns.astype(str).str.strip()
            df.columns = [
                f"Column_{i}" if col in ['', 'nan', 'NaN'] else col
                for i, col in enumerate(df.columns)
            ]
        except Exception as e:
            self.logger.warning(f"Column name cleanup failed: {e}")
            df.columns = [f"Column_{i}" for i in range(len(df.columns))]

        df = df.loc[:, ~df.columns.duplicated()]

        # Convert data
        if output_format.lower() == 'xml':
            try:
                records = df.to_xml(index=False, root_name='data', row_name='record')
            except Exception as e:
                self.logger.warning(f"XML conversion failed: {e}. Falling back to JSON.")
                records = self._dataframe_to_serialized_list(df)
        else:
            records = self._dataframe_to_serialized_list(df)

        metadata = {
            'sheet_name': sheet_name,
            'total_rows': len(df),
            'total_columns': len(df.columns),
            'column_names': list(df.columns),
            'data_types': {col: str(dtype) for col, dtype in df.dtypes.items()},
            'processed_at': datetime.now().isoformat(),
            'null_counts': df.isnull().sum().to_dict(),
            'output_format': output_format
        }

        return {'metadata': metadata, 'data': records}

    def _dataframe_to_serialized_list(self, df: pd.DataFrame) -> List[Dict[str, Any]]:
        records = []
        for _, row in df.iterrows():
            record = {col: self._serialize_value(val) for col, val in row.items()}
            records.append(record)
        return records

    def _read_file_by_extension(self, file_path: Path, sheet_names: Optional[List[str]], skip_rows: int, max_rows: Optional[int]) -> Dict[str, pd.DataFrame]:
        ext = file_path.suffix.lower()

        if ext in ['.xlsx', '.xls']:
            # Excel file
            excel_engine = 'openpyxl' if ext == '.xlsx' else 'xlrd'
            sheets = pd.read_excel(
                file_path,
                sheet_name=sheet_names,
                skiprows=skip_rows,
                nrows=max_rows,
                engine=excel_engine
            )
            return sheets if isinstance(sheets, dict) else {sheet_names[0] if sheet_names else 'Sheet1': sheets}

        elif ext == '.csv':
            # CSV treated as single sheet
            df = pd.read_csv(file_path, skiprows=skip_rows, nrows=max_rows)
            sheet_name = sheet_names[0] if sheet_names else file_path.stem
            return {sheet_name: df}

        else:
            raise ValueError(f"Unsupported file extension: {ext}. Supported: {self.SUPPORTED_EXTENSIONS}")

    def process_excel_file(
        self,
        file_path: Union[str, Path],
        sheet_names: Optional[List[str]] = None,
        skip_rows: int = 0,
        max_rows: Optional[int] = None,
        output_format: str = 'json'
    ) -> Dict[str, Any]:
        file_path = Path(file_path)

        if not file_path.exists():
            raise FileNotFoundError(f"File not found: {file_path}")

        if file_path.suffix.lower() not in self.SUPPORTED_EXTENSIONS:
            raise ValueError(f"Unsupported file type. Use one of: {self.SUPPORTED_EXTENSIONS}")

        self.logger.info(f"Processing file: {file_path}")

        try:
            raw_data = self._read_file_by_extension(file_path, sheet_names, skip_rows, max_rows)

            processed_sheets = {}
            for sheet_name, df in raw_data.items():
                self.logger.info(f"Processing sheet: {sheet_name}")
                processed_sheets[sheet_name] = self._process_dataframe(df, sheet_name, output_format)

            file_metadata = {
                'file_name': file_path.name,
                'file_path': str(file_path),
                'file_size_bytes': file_path.stat().st_size,
                'sheet_count': len(processed_sheets),
                'sheet_names': list(processed_sheets.keys()),
                'processed_at': datetime.now().isoformat(),
                'pipeline_version': '1.0.0',
                'file_type': file_path.suffix.lower()
            }

            result = {
                'file_metadata': file_metadata,
                'sheets': processed_sheets
            }

            self.logger.info(f"Successfully processed {len(processed_sheets)} sheets from {file_path.name}")
            return result

        except Exception as e:
            self.logger.error(f"Error processing file {file_path}: {str(e)}")
            raise

    def save_to_json(self, data: Dict[str, Any], output_path: Union[str, Path], indent: int = 2) -> None:
        output_path = Path(output_path)
        output_path.parent.mkdir(parents=True, exist_ok=True)

        try:
            with open(output_path, 'w', encoding='utf-8') as f:
                json.dump(data, f, indent=indent, ensure_ascii=False)
            self.logger.info(f"Saved JSON to: {output_path}")
        except Exception as e:
            self.logger.error(f"Failed to save JSON: {e}")
            raise

    async def prepare_for_mongodb(self, data: Dict[str, Any]) -> List[Dict[str, Any]]:
        documents = []

        for sheet_name, sheet_data in data['sheets'].items():

            normalized_records = await self.llm_call(
            sheet_name=sheet_name,
            records=sheet_data['data'],
            column_names=sheet_data['metadata']['column_names']
            )

            print("Printing the LLM Output now", normalized_records, "\n\n Type of the data", type(normalized_records))

            document = {
                '_id': f"{data['file_metadata']['file_name']}_{sheet_name}",
                'file_metadata': data['file_metadata'],
                'sheet_metadata': sheet_data['metadata'],
                'records': json.loads(normalized_records),
                'created_at': datetime.now().isoformat(),
                'document_type': 'excel_sheet'
            }
            documents.append(document)
        return documents

    def get_data_summary(self, data: Dict[str, Any]) -> Dict[str, Any]:
        total_records = sum(len(sheet['data']) for sheet in data['sheets'].values())

        summary = {
            'file_name': data['file_metadata']['file_name'],
            'total_sheets': data['file_metadata']['sheet_count'],
            'total_records': total_records,
            'sheets_summary': {
                name: {
                    'rows': sheet['metadata']['total_rows'],
                    'columns': sheet['metadata']['total_columns'],
                    'column_names': sheet['metadata']['column_names']
                } for name, sheet in data['sheets'].items()
            }
        }
        return summary

    async def llm_call(self,
                sheet_name: str, 
                records: List[Dict], 
                column_names: List[str]) -> List[Dict]:

        print("calling the LLM now")

        client = AsyncAzureOpenAI(
        azure_endpoint= os.getenv("AZURE_ENDPOINT"),
        api_key= os.getenv("OPENAI_API_KEY"),
        api_version= os.getenv("API_VERSION")
        )
        deployment_name = "gpt-4.1-mini"

        records_count = len(records)

        prompt =  f"""
        You are a data normalization expert. Your task is to clean and standardize ONLY the necessary parts of the following Excel sheet data.

        If most of the sheet data is correct, You must make minimal or No changes to the sheet and return it.
        Sheet Name: {sheet_name}
        Sheet Data: {records}
        Total Rows: {records_count}
        Columns: {', '.join(column_names)}

        Instructions:
        1. Standardize text: e.g., "USA", "U.S.A", "United States" → "United States"
        2. Fix capitalization: "john doe" → "John Doe"
        3. Format dates to ISO: "Jan 5 2023" → "2023-01-05"
        4. Keep none/empty values as 'null', use 'true' and 'false' where required and maintain a json syntax: for eg. "STRING_VARIABLE"
        5. You must return a JSON only! Maintain the same structure as the input. Do not Add '''json''' in the output.

        Do NOT add new fields or remove any.
        """
        
        # print("Printing the prompt", prompt)
        # Add a try except block here for rate limit

        try:
            completion = await client.chat.completions.create(
                model=deployment_name,
                messages=[
                    {"role": "user", "content": prompt}
                ]
            )
            return completion.choices[0].message.content
        except Exception as e:
            print(f"An error occurred: {e}")
            return None

def main():
    pipeline = ExcelToJSONPipeline(log_level="INFO")
    input_file = "EC Configuration Workbook Employee Data_IT3_v1 copy.xlsx"  # your file name
    file_path = Path(input_file)

    if not file_path.exists():
        print(f"File '{input_file}' not found.")
        return

    output_dir = Path("output")
    output_dir.mkdir(exist_ok=True)

    try:
        processed_data = pipeline.process_excel_file(
            file_path=input_file,
            sheet_names=None,
            skip_rows=0,
            max_rows=None,
            output_format='json'
        )

        pipeline.save_to_json(processed_data, output_dir / "processed_data_v2.json")

        pipeline.insert_to_mongodb(
            data=processed_data,
            connection_string="mongodb://localhost:27017/", 
            db_name="excel_storage_v9",
            collection_name="sheets"
        )

        # remove
        summary = pipeline.get_data_summary(processed_data)
        print("\nData Processing Summary:")
        print(json.dumps(summary, indent=2))

    except Exception as e:
        print(f"Error: {str(e)}")


if __name__ == "__main__":
    main()