from dotenv import load_dotenv
import os

# 1. Access Secret Keys Safely From Your Hidden Local Environment
load_dotenv()  # Searches for a .env file and loads your keys automatically

import io
import json
import traceback
from fastapi import FastAPI, UploadFile, File, HTTPException, Body
from fastapi.responses import StreamingResponse
from fastapi.middleware.cors import CORSMiddleware
import pandas as pd
from google import genai
from google.genai import types

# PowerPoint Generation Tools
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.chart import XL_LEGEND_POSITION

app = FastAPI(title="Omni-Nexus Multi-Sheet Diagnostic AI Ledger Engine")

# Enable CORS communications to allow React to connect safely
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# Initialize the Gemini Client securely
api_key = os.getenv("GEMINI_API_KEY")
ai_client = genai.Client(api_key=api_key) if api_key else None

def process_unstructured_sheet_with_ai(raw_text_lines: list, sheet_name: str) -> list:
    """Uses Gemini to parse an entire unstructured column with built-in format cleaning wrappers."""
    if not ai_client or not raw_text_lines:
        print(f"[AI WARNING] Client missing or empty rows submitted for sheet: '{sheet_name}'")
        return []
        
    combined_text = "\n".join([str(line) for line in raw_text_lines if str(line).strip() != ""])
    
    prompt = f"""
    You are an expert data engineering engine. Analyze this unstructured text log from the sheet '{sheet_name}':
    
    {combined_text}
    
    Extract and organize this text into a flat database table.
    For EVERY recognizable individual transaction item, extract:
    1. Date: Standardize to DD/MM/YYYY. If missing, use 'N/A'.
    2. Description: Clean vendor or item details.
    3. Amount: Numerical value as a float number.
    4. Category: Classify into 'Utilities', 'Travel', 'Food & Sweets', 'Apparel', 'Transfers', or 'Other'.
    
    Return the output STRICTLY as a raw JSON array of objects with keys: "Date", "Description", "Amount", "Category".
    Do not wrap the response in markdown, ```json backticks, or any conversational text block.
    """
    
    try:
        response = ai_client.models.generate_content(
            model='gemini-2.5-flash',
            contents=prompt,
            config=types.GenerateContentConfig(
                response_mime_type="application/json",
                temperature=0.1
            )
        )
        
        # Clean away any accidental markdown wrapping lines if the AI adds them
        clean_text = response.text.strip()
        if clean_text.startswith("```"):
            clean_text = clean_text.split("\n", 1)[1].rsplit("\n", 1)[0]
        if clean_text.startswith("json"):
            clean_text = clean_text.split("\n", 1)[1]
            
        return json.loads(clean_text.strip())
    except Exception as e:
        print(f"!!! CRITICAL EXTREME SYSTEM ERROR PARSING SHEET [{sheet_name}]: {e}")
        return []


@app.post("/api/upload-and-analyze/")
async def upload_and_analyze(file: UploadFile = File(...)):
    print(f"\n[DIAGNOSTIC] File uploaded successfully: {file.filename}")
    try:
        contents = await file.read()
        print(f"[DIAGNOSTIC] File size: {len(contents)} bytes")
        
        # 1. Safe Workbook Parsing Engine
        try:
            if file.filename.endswith('.csv'):
                all_sheets = {"Default_Sheet": pd.read_csv(io.BytesIO(contents))}
            else:
                all_sheets = pd.read_excel(io.BytesIO(contents), sheet_name=None, engine='openpyxl')
            print(f"[DIAGNOSTIC] Found worksheets: {list(all_sheets.keys())}")
        except Exception as read_err:
            print(f"[CRASH DETECTED] Failed during initial pandas read: {str(read_err)}")
            raise HTTPException(status_code=500, detail=f"Excel Reader Crash: {str(read_err)}")

        master_rows = []
        
        # 2. Iterate through every single worksheet dynamically
        for sheet_name, df in all_sheets.items():
            print(f"[DIAGNOSTIC] Reviewing sheet: '{sheet_name}' ({len(df)} raw entries, {len(df.columns)} schema vectors)")
            try:
                # Remove completely empty padding rows
                df = df.dropna(how='all')
                if df.empty or len(df.columns) == 0:
                    print(f"[DIAGNOSTIC] Worksheet '{sheet_name}' is empty. Skipping.")
                    continue
                    
                # Safe Matrix Layout Check: Is it an unstructured text diary or structural matrix?
                if len(df.columns) == 1 or (df.iloc[:, 1:].isna().all().all()):
                    print(f"[DIAGNOSTIC] Sheet '{sheet_name}' identified as UNSTRUCTURED text log.")
                    raw_lines = df.iloc[:, 0].dropna().astype(str).tolist()
                    
                    if not raw_lines:
                        continue
                        
                    structured_json = process_unstructured_sheet_with_ai(raw_lines, sheet_name)
                    
                    if structured_json and isinstance(structured_json, list):
                        print(f"[DIAGNOSTIC] AI compilation completed. Extracted {len(structured_json)} items for '{sheet_name}'")
                        for row in structured_json:
                            row["Source_Sheet"] = sheet_name
                            master_rows.append(row)
                    else:
                        print(f"[DIAGNOSTIC] AI layout array parsing failed or returned empty for '{sheet_name}'")
                
                # Alternate Channel: Sheet is ALREADY structured properly
                else:
                    print(f"[DIAGNOSTIC] Sheet '{sheet_name}' identified as STRUCTURED table matrix.")
                    df.columns = [str(c).strip().title() for c in df.columns]
                    
                    rename_map = {}
                    for col in df.columns:
                        if 'date' in col.lower(): rename_map[col] = 'Date'
                        elif 'desc' in col.lower() or 'item' in col.lower(): rename_map[col] = 'Description'
                        elif 'amt' in col.lower() or 'amount' in col.lower() or 'price' in col.lower(): rename_map[col] = 'Amount'
                        elif 'cat' in col.lower(): rename_map[col] = 'Category'
                    
                    df.rename(columns=rename_map, inplace=True)
                    
                    # Clean missing cells based on column profile
                    for col in df.columns:
                        if df[col].dtype in ['int64', 'float64']:
                            df[col] = df[col].fillna(0.0)
                        else:
                            df[col] = df[col].fillna("N/A")
                            
                    records = df.to_dict(orient="records")
                    for record in records:
                        try:
                            raw_amt = record.get("Amount", 0.0)
                            # Handle clean conversions for text numbers like "1,500.00"
                            if isinstance(raw_amt, str):
                                raw_amt = raw_amt.replace('$', '').replace(',', '').strip()
                            amt_val = float(raw_amt) if raw_amt else 0.0
                        except:
                            amt_val = 0.0
                            
                        master_rows.append({
                            "Date": str(record.get("Date", "N/A")),
                            "Description": str(record.get("Description", "N/A")),
                            "Amount": amt_val,
                            "Category": str(record.get("Category", "General")),
                            "Source_Sheet": sheet_name
                        })
            except Exception as sheet_inside_err:
                print(f"[SHEET SKIPPED] Operational issue processing sheet '{sheet_name}': {str(sheet_inside_err)}")
                continue

        print(f"[DIAGNOSTIC] Pipeline complete. Consolidated row total count: {len(master_rows)}")
        
        if not master_rows:
            raise HTTPException(status_code=400, detail="No valid data elements could be compiled. Ensure text items contain metrics.")
            
        final_df = pd.DataFrame(master_rows)
        
        chart_recommendations = [
            {
                "type": "bar",
                "title": "Total Combined Expenses by Category",
                "xAxisKey": "Category",
                "yAxisKey": "Amount",
                "color": "#10B981"
            },
            {
                "type": "line",
                "title": "Combined Spending Velocity Trend",
                "xAxisKey": "Date",
                "yAxisKey": "Amount",
                "color": "#3B82F6"
            }
        ]
        
        return {
            "status": "success",
            "filename": file.filename,
            "summaryMetrics": {
                "totalRows": len(final_df),
                "totalColumns": len(final_df.columns),
                "numericFields": ["Amount"],
                "categoricalFields": ["Description", "Category", "Source_Sheet"]
            },
            "chartConfigurations": chart_recommendations,
            "data": final_df.to_dict(orient="records")
        }
        
    except HTTPException as http_ex:
        raise http_ex
    except Exception as global_ex:
        print("\n=== !!! CRITICAL TRACEBACK BACKEND CRASH !!! ===")
        traceback.print_exc()
        print("================================================\n")
        raise HTTPException(status_code=500, detail=f"System Engineering Pipeline Interruption: {str(global_ex)}")


@app.post("/api/export-presentation/")
async def export_presentation(payload: dict = Body(...)):
    """Generates editable charts and summary slides from the consolidated multi-sheet data."""
    try:
        metrics = payload.get("summaryMetrics", {})
        chart_configs = payload.get("chartConfigurations", [])
        raw_data = payload.get("data", [])
        filename = payload.get("filename", "Multi-Sheet Summary")
        
        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
        
        DARK_SLATE = RGBColor(30, 41, 59)
        ACCENT_BLUE = RGBColor(59, 130, 246)
        MUTED_TEXT = RGBColor(71, 85, 105)
        blank_layout = prs.slide_layouts[6]
        
        # SLIDE 1: Title
        slide1 = prs.slides.add_slide(blank_layout)
        panel = slide1.shapes.add_shape(1, Inches(0), Inches(0), Inches(4.2), Inches(7.5))
        panel.fill.solid()
        panel.fill.fore_color.rgb = DARK_SLATE
        panel.line.fill.background()
        
        tb1 = slide1.shapes.add_textbox(Inches(4.8), Inches(2.8), Inches(8), Inches(2))
        p1 = tb1.text_frame.paragraphs[0]
        p1.text = "Consolidated Workbook Deck"
        p1.font.size = Pt(36)
        p1.font.bold = True
        p1.font.color.rgb = DARK_SLATE
        p2 = tb1.text_frame.add_paragraph()
        p2.text = f"Multi-Sheet Unified Intelligence Report • Source: {filename}"
        p2.font.size = Pt(13)
        p2.font.color.rgb = MUTED_TEXT
        
        # SLIDE 2: KPIs
        slide2 = prs.slides.add_slide(blank_layout)
        h_box = slide2.shapes.add_textbox(Inches(0.75), Inches(0.5), Inches(11.5), Inches(1))
        h_box.text_frame.paragraphs[0].text = "Consolidated Workbook Metrics"
        h_box.text_frame.paragraphs[0].font.size = Pt(24)
        h_box.text_frame.paragraphs[0].font.bold = True
        
        kpis = [
            {"label": "Total Consolidated Rows", "value": str(metrics.get("totalRows", 0)), "x": Inches(0.75)},
            {"label": "Aggregated Schema Columns", "value": str(metrics.get("totalColumns", 0)), "x": Inches(4.75)},
            {"label": "Active Metrics Streamed", "value": "1 (Amount)", "x": Inches(8.75)}
        ]
        
        for kpi in kpis:
            card = slide2.shapes.add_shape(1, kpi["x"], Inches(2.0), Inches(3.7), Inches(2.2))
            card.fill.solid()
            card.fill.fore_color.rgb = RGBColor(248, 250, 252)
            card.line.color.rgb = RGBColor(226, 232, 240)
            
            tb = slide2.shapes.add_textbox(kpi["x"], Inches(2.2), Inches(3.7), Inches(1.8))
            pv = tb.text_frame.paragraphs[0]
            pv.text = kpi["value"]
            pv.font.size = Pt(40)
            pv.font.bold = True
            pv.font.color.rgb = ACCENT_BLUE
            pv.alignment = PP_ALIGN.CENTER
            
            pl = tb.text_frame.add_paragraph()
            pl.text = kpi["label"].upper()
            pl.font.size = Pt(10)
            pl.font.bold = True
            pl.font.color.rgb = MUTED_TEXT
            pl.alignment = PP_ALIGN.CENTER

        # SLIDE 3+: Native Chart Integration
        for config in chart_configs:
            slide = prs.slides.add_slide(blank_layout)
            ch_box = slide.shapes.add_textbox(Inches(0.75), Inches(0.5), Inches(11.5), Inches(1))
            ch_box.text_frame.paragraphs[0].text = config.get("title")
            ch_box.text_frame.paragraphs[0].font.size = Pt(22)
            ch_box.text_frame.paragraphs[0].font.bold = True
            
            x_key = config.get("xAxisKey")
            y_key = config.get("yAxisKey")
            subset = raw_data[:15]
            
            chart_data = CategoryChartData()
            chart_data.categories = [str(row.get(x_key, '')) for row in subset]
            
            series_vals = []
            for row in subset:
                try: 
                    val = float(row.get(y_key, 0))
                except Exception: 
                    val = 0.0
                series_vals.append(val)
            chart_data.add_series(str(y_key), tuple(series_vals))
            
            ctype = XL_CHART_TYPE.COLUMN_CLUSTERED if config.get("type") == "bar" else XL_CHART_TYPE.LINE
            slide.shapes.add_chart(ctype, Inches(1.5), Inches(1.8), Inches(10.3), Inches(4.8), chart_data)
            
        output_stream = io.BytesIO()
        prs.save(output_stream)
        output_stream.seek(0)
        
        return StreamingResponse(
            output_stream,
            media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            headers={"Content-Disposition": f"attachment; filename=Multi_Sheet_Report.pptx"}
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=8000)