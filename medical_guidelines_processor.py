import os
import psycopg2
import requests
import logging
from openpyxl import Workbook
from datetime import datetime
from typing import List, Dict, Any

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s %(levelname)s %(message)s',
    handlers=[logging.StreamHandler()]
)

COUNTRY_REGION_MAP = {
    'Malaysia': 'Asia',
    'Philippines': 'Asia',
    'Singapore': 'Asia',
    # Add more mappings as needed
}

EXCEL_COLUMNS = [
    "Title", "Headline", "Release Date", "Effective Date", "Deadline Date", "Document Type",
    "Country", "Region", "Agency", "Product Classifications", "Functions", "Functional Areas",
    "Topics", "Status", "Spotlight", "Background", "Summary", "Document URL", "Original URL",
    "Impact Assessment", "Impact Category", "Functions Impacted", "Documents Impacted", "Current State",
    "Probable Future State", "Recommendations", "Relationship Type", "Related Guidelines", "Relationship Notes"
]

class MedicalGuidelinesProcessor:
    def __init__(self, db_config: dict, openrouter_api_key: str, openrouter_api_url: str, batch_size: int = 20):
        self.db_config = db_config
        self.openrouter_api_key = openrouter_api_key
        self.openrouter_api_url = openrouter_api_url
        self.batch_size = 20  # Set batch size to 20
        self.conn = None

    def connect_db(self):
        try:
            self.conn = psycopg2.connect(**self.db_config)
            logging.info("Connected to PostgreSQL database.")
        except Exception as e:
            logging.error(f"Database connection failed: {e}")
            raise

    def extract_data_from_db(self) -> List[Dict[str, Any]]:
        self.connect_db()
        records = []
        try:
            with self.conn.cursor() as cur:
                cur.execute("""
                    SELECT id, title, summary, issue_date, products, link_guidance, link_file, country, agency, all_text, json_data, created_at, updated_at
                    FROM source.medical_guidelines
                    LIMIT 20
                """)
                columns = [desc[0] for desc in cur.description]
                for row in cur.fetchall():
                    record = dict(zip(columns, row))
                    records.append(record)
            logging.info(f"Extracted {len(records)} records from database.")
        except Exception as e:
            logging.error(f"Error extracting data: {e}")
        finally:
            if self.conn:
                self.conn.close()
        return records

    def process_with_ai(self, record: Dict[str, Any]) -> Dict[str, Any]:
        import time
        prompt = (
            "Analyze the following medical regulatory guideline and provide a STRICTLY VALID JSON object only, no extra text. "
            "Keys must match: Headline, Document Type, Product Classifications, Functional Areas, Topics, Impact Assessment, Recommendations, Background, Effective Date, Deadline Date, Status, Spotlight, Relationship Type, Related Guidelines, Relationship Notes, Summary. "
            "For the 'Summary' key, generate a concise summary for the guideline using the full text. If a value is missing, use an empty string.\n"
            "Guideline Content:\n"
            f"Title: {record.get('title', '')}\n"
            f"Full Text: {record.get('all_text', '')}\n"
        )
        headers = {
            "Authorization": f"Bearer {self.openrouter_api_key}",
            "Content-Type": "application/json"
        }
        data = {
            "model": "openai/gpt-oss-20b:free",
            "messages": [
                {"role": "system", "content": "You are a regulatory affairs expert."},
                {"role": "user", "content": prompt}
            ],
            "temperature": 0.2,
            "max_tokens": 1024
        }
        max_retries = 5
        for attempt in range(max_retries):
            try:
                response = requests.post(self.openrouter_api_url, json=data, headers=headers, timeout=60)
                if response.status_code == 429:
                    wait_time = 2 ** attempt
                    logging.warning(f"Rate limited by API, retrying in {wait_time} seconds...")
                    time.sleep(wait_time)
                    continue
                response.raise_for_status()
                ai_result = response.json()
                ai_content = ai_result['choices'][0]['message']['content']
                # Log raw AI response for debugging
                with open("ai_raw_responses.log", "a", encoding="utf-8") as logf:
                    logf.write(f"ID {record.get('id')}:\n{ai_content}\n\n")
                ai_json = self.safe_json_parse(ai_content)
                logging.info(f"AI processed guideline ID {record.get('id')}")
                return ai_json
            except Exception as e:
                logging.error(f"AI processing failed for guideline ID {record.get('id')}: {e}")
                time.sleep(1)
        return {}

    @staticmethod
    def safe_json_parse(text: str) -> dict:
        import json
        try:
            start = text.find('{')
            end = text.rfind('}')
            if start != -1 and end != -1:
                return json.loads(text[start:end+1])
            return {}
        except Exception as e:
            logging.error(f"JSON parsing error: {e}")
            return {}

    def create_excel_output(self, processed_data: List[Dict[str, Any]], output_path: str):
        wb = Workbook()
        ws = wb.active
        ws.append(EXCEL_COLUMNS)
        for item in processed_data:
            row = []
            for col in EXCEL_COLUMNS:
                row.append(item.get(col, ""))
            ws.append(row)
        wb.save(output_path)
        logging.info(f"Excel file saved to {output_path}")

    def translate_to_english(self, text: str) -> str:
        # Use OpenRouter or any AI model for translation
        if not text or text.strip() == "":
            return ""
        prompt = f"Translate the following text to English. Only output the translation, no extra text.\n{text}"
        headers = {
            "Authorization": f"Bearer {self.openrouter_api_key}",
            "Content-Type": "application/json"
        }
        data = {
            "model": "meta-llama/llama-3.3-8b-instruct:free",
            "messages": [
                {"role": "system", "content": "You are a professional translator."},
                {"role": "user", "content": prompt}
            ],
            "temperature": 0.2,
            "max_tokens": 512
        }
        try:
            response = requests.post(self.openrouter_api_url, json=data, headers=headers, timeout=60)
            response.raise_for_status()
            ai_result = response.json()
            translation = ai_result['choices'][0]['message']['content'].strip()
            return translation
        except Exception as e:
            logging.error(f"Translation failed: {e}")
            return text

    @staticmethod
    def format_date(date_obj):
        if not date_obj:
            return ""
        if isinstance(date_obj, str):
            # Try multiple formats
            for fmt in ["%Y-%m-%d", "%d-%m-%Y", "%Y/%m/%d", "%d/%m/%Y"]:
                try:
                    date_obj = datetime.strptime(date_obj, fmt)
                    break
                except Exception:
                    continue
            else:
                return ""
        return date_obj.strftime("%d-%m-%Y")

    def map_record_to_excel(self, record: Dict[str, Any], ai_data: Dict[str, Any]) -> Dict[str, Any]:
        # Translate all relevant fields to English
        excel_row = {
            "Title": self.translate_to_english(record.get("title", "")),
            "Country": self.translate_to_english(record.get("country", "")),
            "Region": self.translate_to_english(COUNTRY_REGION_MAP.get(record.get("country", ""), "")),
            "Agency": self.translate_to_english(record.get("agency", "")),
            "Release Date": self.format_date(record.get("issue_date")),
            "Document URL": record.get("link_guidance", ""),
            "Original URL": record.get("link_file", ""),
            "Product Classifications": self.translate_to_english(record.get("products", "")),
        }
        # Use AI-generated summary if available, else fallback to DB summary, and translate
        excel_row["Summary"] = self.translate_to_english(ai_data.get("Summary", record.get("summary", "")))
        for key in [
            "Headline", "Effective Date", "Deadline Date", "Document Type", "Functions",
            "Functional Areas", "Topics", "Status", "Spotlight", "Background", "Impact Assessment",
            "Impact Category", "Functions Impacted", "Documents Impacted", "Current State",
            "Probable Future State", "Recommendations", "Relationship Type", "Related Guidelines", "Relationship Notes"
        ]:
            excel_row[key] = self.translate_to_english(ai_data.get(key, ""))
        # Format dates for Effective Date and Deadline Date
        if excel_row["Effective Date"]:
            excel_row["Effective Date"] = self.format_date(excel_row["Effective Date"])
        if excel_row["Deadline Date"]:
            excel_row["Deadline Date"] = self.format_date(excel_row["Deadline Date"])
        return excel_row

    def run(self, output_excel_path: str):
        import time
        all_records = self.extract_data_from_db()
        processed_rows = []
        total_batches = (len(all_records) + self.batch_size - 1) // self.batch_size
        est_time_per_batch = 20 + (self.batch_size * 10)  # 10s per record (AI call) + 20s delay
        est_total_time = total_batches * est_time_per_batch
        logging.info(f"Estimated total time for {len(all_records)} records: {est_total_time//60} minutes {est_total_time%60} seconds.")
        for i in range(0, len(all_records), self.batch_size):
            batch = all_records[i:i+self.batch_size]
            for record in batch:
                ai_data = self.process_with_ai(record)
                excel_row = self.map_record_to_excel(record, ai_data)
                processed_rows.append(excel_row)
            logging.info(f"Processed batch {i//self.batch_size + 1}")
        self.create_excel_output(processed_rows, output_excel_path)

if __name__ == "__main__":
    DB_CONFIG = {
        'host': 'localhost',
        'database': 'quriousri',
        'user': os.getenv('PGUSER', 'fda_user'),
        'password': os.getenv('PGPASSWORD', ''),
        'port': 5432,
    }
    # Use provided key and model
    OPENROUTER_API_KEY = os.getenv('OPENROUTER_API_KEY') or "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"
    OPENROUTER_API_URL = "https://openrouter.ai/api/v1/chat/completions"

    processor = MedicalGuidelinesProcessor(
        db_config=DB_CONFIG,
        openrouter_api_key=OPENROUTER_API_KEY,
        openrouter_api_url=OPENROUTER_API_URL,
        batch_size=10
    )
    processor.run("medical_guidelines_output.xlsx")
