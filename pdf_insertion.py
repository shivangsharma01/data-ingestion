
import pymupdf
import os
import asyncio
from openai import AzureOpenAI
from dotenv import load_dotenv
import json
from final_excel_to_json_v4 import ExcelToJSONPipeline


def pdf_to_markdown(pdf_path, output_path=None):
    doc = pymupdf.open(pdf_path)
    
    markdown_content = []
    
    for page_num in range(doc.page_count):
        page = doc[page_num]
        
        text = page.get_text()
        
        if text.strip(): 
            markdown_content.append(f"## Page {page_num + 1}\n\n")
            markdown_content.append(text)
            markdown_content.append("\n\n---\n\n")
    
    final_markdown = "".join(markdown_content)
    
    if output_path is None:
        output_path = pdf_path.replace('.pdf', '.md')
    
    with open(output_path, 'w', encoding='utf-8') as f:
        f.write(final_markdown)
    
    doc.close()
    
    print(f"PDF converted to Markdown: {output_path}")
    return final_markdown

if __name__ == "__main__":
    pdf_file = "ec_config.pdf"
    markdown_text = pdf_to_markdown(pdf_file)


sample_prompt = {
  "workbook": {
    "sheets": {
      "SheetName1": {
        "headers": ["Column1", "Column2", ...],
        "data": [
          ["value1_row1", "value2_row1", ...],
          ["value1_row2", "value2_row2", ...],
          ...
        ]
      },
      "SheetName2": {
        "headers": ["ColA", "ColB", ...],
        "data": [
          ["dataA1", "dataB1", ...],
          ...
        ]
      }
    }
  }
}


pdf_converter_prompt = f"""
You are an expert data formatter who can interpret natural language descriptions of Excel workbooks and convert them into structured JSON 
that accurately represents the workbook's multiple sheets, including their headers and data.

The user will provide a text description of an Excel file containing multiple sheets. Your task is to:
Based on your knowledge, fill the JSON with information. Do not provide empty JSON
Parse the description to identify:
The number of sheets and their names.
The column headers for each sheet.
The data rows under each sheet.
Any relationships or references between sheets (if mentioned).
Convert the described Excel structure into a JSON object using the following format: {sample_prompt}
Strictly give the output in JSON format, Do not add 'json' in the output
"""


def get_azure_completion(prompt):
    client = AzureOpenAI(
        azure_endpoint= "http://20.235.241.121:8001",
        api_key= os.getenv("OPENAI_API_KEY"),
        api_version= "2025-01-01-preview"
    )
    deployment_name = "gpt-4.1-mini"
    
    try:
        completion = client.chat.completions.create(
            model=deployment_name,
            messages=[
                {"role": "user", "content": prompt}
            ]
        )
        return completion.choices[0].message.content
    except Exception as e:
        print(f"An error occurred: {e}")
        return None


res = get_azure_completion(pdf_converter_prompt)

with open('pdf_output.json', "w") as f:
    f.write(json.dumps(res))


pipeline1 = ExcelToJSONPipeline(log_level="INFO")

pipeline1.insert_to_mongodb(data = res,
                            connection_string="mongodb://localhost:27017/", 
                            db_name="excel_storage_v9",
                            collection_name="all_sheets"
                            )