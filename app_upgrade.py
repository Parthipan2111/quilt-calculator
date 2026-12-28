import os
import math
import shutil
import pandas as pd
import gradio as gr
from google import genai
from google.genai import types

client = genai.Client()

EXCEL_PATH = "rates.xlsx"

# --- 1. LOAD EXCEL RATES & STOCK INTO MEMORY ---
def load_excel_to_memory(file_path: str) -> dict:
    df = pd.read_excel(file_path)
    required_cols = {"Item", "Category", "Rate_INR"}
    if not required_cols.issubset(set(df.columns)):
        raise ValueError(f"Excel must contain columns: {required_cols}")

    rate_card = {}
    for _, row in df.iterrows():
        key = str(row["Item"]).strip().lower()
        rate_card[key] = {
            "display_name": str(row["Item"]).strip(),
            "category": str(row["Category"]).strip().lower(),
            "gsm": int(row.get("GSM", 0) if pd.notna(row.get("GSM", 0)) else 0),
            "width_inches": float(row.get("Width_Inches", 60) if pd.notna(row.get("Width_Inches", 60)) else 60),
            "rate_inr": float(row["Rate_INR"]),
            "unit": str(row.get("Unit", "per_meter")).strip().lower(),
            "stock_meters": float(row.get("Stock_Meters", 0.0) if pd.notna(row.get("Stock_Meters", 0.0)) else 0.0),
        }
    return rate_card

RATE_CARD = load_excel_to_memory(EXCEL_PATH)

def upload_new_excel(file_obj):
    """Validates and reloads the uploaded Excel file into memory."""
    global RATE_CARD
    if file_obj is None:
        return "⚠️ Please select an .xlsx file first.", pd.read_excel(EXCEL_PATH)
    try:
        new_rate_card = load_excel_to_memory(file_obj.name)
        shutil.copy(file_obj.name, EXCEL_PATH)
        RATE_CARD = new_rate_card
        df_preview = pd.read_excel(EXCEL_PATH)
        return f"✅ Successfully loaded {len(RATE_CARD)} items into memory!", df_preview
    except Exception as e:
        return f"❌ Error reading Excel: {str(e)}", pd.read_excel(EXCEL_PATH)

# --- 2. HELPER LOOKUPS ---
def _find_item(query: str, category: str):
    if not query:
        return None
    q = query.strip().lower()
    for k, v in RATE_CARD.items():
        if v["category"] == category and (q in k or k in q):
            return v
    return None

def _find_cotton_by_gsm(gsm: int):
    for v in RATE_CARD.values():
        if v["category"] == "cotton_filling" and v["gsm"] == gsm:
            return v
    return None

def _extract_text(content) -> str:
    if isinstance(content, str):
        return content
    if isinstance(content, list):
        return " ".join(block.get("text", "") for block in content if isinstance(block, dict))
    return str(content)

# --- 3. BACKEND TOOLS ---
def list_available_materials_and_stock() -> str:
    """Lists all outer fabrics, inner cotton fillings (by GSM), INR rates, and current stock in hand (meters) from Excel."""
    fabrics, fillings, labor = [], [], []
    for item in RATE_CARD.values():
        if item["category"] == "fabric":
            fabrics.append(
                f"- {item['display_name']} | Width: {item['width_inches']}\" | Rate: ₹{item['rate_inr']}/m | Stock in Hand: {item['stock_meters']}m"
            )
        elif item["category"] == "cotton_filling":
            fillings.append(
                f"- {item['display_name']} ({item['gsm']} GSM) | Width: {item['width_inches']}\" | Rate: ₹{item['rate_inr']}/m | Stock in Hand: {item['stock_meters']}m"
            )
        else:
            labor.append(f"- {item['display_name']} | Charge: ₹{item['rate_inr']} ({item['unit']})")

    return (
        "1. OUTER SHELL FABRICS (Top & Back):\n" + "\n".join(fabrics) + "\n\n"
        "2. INNER COTTON FILLING (By GSM):\n" + "\n".join(fillings) + "\n\n"
        "3. STITCHING & LABOR:\n" + "\n".join(labor)
    )

def calculate_quilt_requirement(
    quilt_width_inches: float,
    quilt_length_inches: float,
    fabric_name: str = "",
    cotton_gsm: int = 250,
    custom_fabric_width_inches: float = 0.0,
    custom_fabric_rate_inr: float = 0.0,
    include_stitching: bool = True,
    allowance_percent: float = 10.0,
) -> str:
    """Calculates outer fabric meters, inner cotton filling meters, and total INR cost for a custom quilt."""
    length_in_meters = quilt_length_inches / 39.37

    matched_fabric = _find_item(fabric_name, "fabric")
    if matched_fabric:
        fab_label = matched_fabric["display_name"]
        fab_width = custom_fabric_width_inches if custom_fabric_width_inches > 0 else matched_fabric["width_inches"]
        fab_rate = custom_fabric_rate_inr if custom_fabric_rate_inr > 0 else matched_fabric["rate_inr"]
    else:
        fab_label = fabric_name if fabric_name else "Customer-Supplied Outer Fabric"
        fab_width = custom_fabric_width_inches if custom_fabric_width_inches > 0 else 60.0
        fab_rate = custom_fabric_rate_inr

    fab_panels = math.ceil(quilt_width_inches / fab_width)
    total_fabric_meters = round((length_in_meters * fab_panels * 2) * (1 + allowance_percent / 100), 2)
    fabric_cost = round(total_fabric_meters * fab_rate, 2)

    matched_cotton = _find_cotton_by_gsm(cotton_gsm)
    if not matched_cotton:
        available_gsms = [v["gsm"] for v in RATE_CARD.values() if v["category"] == "cotton_filling"]
        return f"Cotton filling with {cotton_gsm} GSM not found in Excel. Available GSM options: {available_gsms}"

    cot_panels = math.ceil(quilt_width_inches / matched_cotton["width_inches"])
    total_cotton_meters = round((length_in_meters * cot_panels) * (1 + allowance_percent / 100), 2)
    cotton_cost = round(total_cotton_meters * matched_cotton["rate_inr"], 2)

    stitching_cost = 0.0
    if include_stitching and "quilting & stitching" in RATE_CARD:
        stitching_cost = RATE_CARD["quilting & stitching"]["rate_inr"]

    grand_total = round(fabric_cost + cotton_cost + stitching_cost, 2)
    fab_cost_str = f"₹{fabric_cost} (@ ₹{fab_rate}/m)" if fab_rate > 0 else "₹0 (Customer-supplied)"

    return (
        f"Custom Quilt Estimate:\n"
        f"- Quilt Size: {quilt_width_inches}\" x {quilt_length_inches}\"\n"
        f"- Outer Fabric (Top + Back): {fab_label} | Width: {fab_width}\" ({fab_panels} panels/side)\n"
        f"  -> Outer Fabric Required: {total_fabric_meters}m | Cost: {fab_cost_str}\n"
        f"- Inner Cotton Filling: {matched_cotton['display_name']} ({cotton_gsm} GSM)\n"
        f"  -> Cotton Filling Required: {total_cotton_meters}m | Cost: ₹{cotton_cost}\n"
        f"- Quilting & Stitching Labor: ₹{stitching_cost}\n"
        f"- Grand Total (INR): ₹{grand_total}"
    )

def calculate_quilts_from_stock(
    quilt_width_inches: float,
    quilt_length_inches: float,
    fabric_name: str,
    cotton_gsm: int = 250,
    override_fabric_stock_meters: float = -1.0,
    override_fabric_width_inches: float = 0.0,
    include_stitching: bool = True,
    allowance_percent: float = 10.0,
) -> str:
    """Calculates how many quilts can be made from stock in hand (read from Excel or overridden by user)."""
    length_in_meters = quilt_length_inches / 39.37

    matched_fabric = _find_item(fabric_name, "fabric")
    if matched_fabric:
        fab_label = matched_fabric["display_name"]
        fab_width = override_fabric_width_inches if override_fabric_width_inches > 0 else matched_fabric["width_inches"]
        fab_stock = override_fabric_stock_meters if override_fabric_stock_meters >= 0 else matched_fabric["stock_meters"]
        fab_rate = matched_fabric["rate_inr"]
    elif override_fabric_stock_meters >= 0:
        fab_label = fabric_name or "Custom Fabric"
        fab_width = override_fabric_width_inches if override_fabric_width_inches > 0 else 60.0
        fab_stock = override_fabric_stock_meters
        fab_rate = 0.0
    else:
        available_fabrics = [v["display_name"] for v in RATE_CARD.values() if v["category"] == "fabric"]
        return f"Fabric '{fabric_name}' not found in Excel stock. Available fabrics: {available_fabrics}"

    fab_panels = math.ceil(quilt_width_inches / fab_width)
    fabric_per_quilt = round((length_in_meters * fab_panels * 2) * (1 + allowance_percent / 100), 2)
    quilts_by_fabric = math.floor(fab_stock / fabric_per_quilt)

    matched_cotton = _find_cotton_by_gsm(cotton_gsm)
    if not matched_cotton:
        available_gsms = [v["gsm"] for v in RATE_CARD.values() if v["category"] == "cotton_filling"]
        return f"Cotton filling with {cotton_gsm} GSM not found in Excel. Available GSMs: {available_gsms}"

    cot_panels = math.ceil(quilt_width_inches / matched_cotton["width_inches"])
    cotton_per_quilt = round((length_in_meters * cot_panels) * (1 + allowance_percent / 100), 2)
    cot_stock = matched_cotton["stock_meters"]
    quilts_by_cotton = math.floor(cot_stock / cotton_per_quilt)

    possible_quilts = min(quilts_by_fabric, quilts_by_cotton)
    limiting_factor = (
        "Outer Fabric stock" if quilts_by_fabric < quilts_by_cotton
        else "Inner Cotton Filling stock" if quilts_by_cotton < quilts_by_fabric
        else "Both stocks equally"
    )

    used_fabric = round(possible_quilts * fabric_per_quilt, 2)
    leftover_fabric = round(fab_stock - used_fabric, 2)
    used_cotton = round(possible_quilts * cotton_per_quilt, 2)
    leftover_cotton = round(cot_stock - used_cotton, 2)

    total_fabric_val = round(used_fabric * fab_rate, 2)
    total_cotton_val = round(used_cotton * matched_cotton["rate_inr"], 2)
    stitching_val = (
        round(RATE_CARD["quilting & stitching"]["rate_inr"] * possible_quilts, 2)
        if (include_stitching and "quilting & stitching" in RATE_CARD)
        else 0.0
    )
    total_production_cost = round(total_fabric_val + total_cotton_val + stitching_val, 2)

    return (
        f"Stock-Based Production Capacity ({quilt_width_inches}\" x {quilt_length_inches}\" Quilt):\n"
        f"- Outer Fabric ({fab_label}): {fab_stock}m in hand | {fabric_per_quilt}m/quilt -> Enough for {quilts_by_fabric} quilts\n"
        f"- Inner Cotton ({cotton_gsm} GSM): {cot_stock}m in hand | {cotton_per_quilt}m/quilt -> Enough for {quilts_by_cotton} quilts\n"
        f"- MAXIMUM COMPLETE QUILTS POSSIBLE: {possible_quilts} quilts (Limited by: {limiting_factor})\n"
        f"- Leftover Stock After Making {possible_quilts} Quilts: {leftover_fabric}m outer fabric, {leftover_cotton}m cotton filling\n"
        f"- Total Material + Stitching Cost for {possible_quilts} Quilts: ₹{total_production_cost} "
        f"(Fabric: ₹{total_fabric_val} + Cotton: ₹{total_cotton_val} + Stitching: ₹{stitching_val})"
    )

# --- 4. SYSTEM PROMPT & CHAT HANDLER ---
SYSTEM_PROMPT = """
You are a helpful Indian custom quilt production and estimation assistant. All prices are in INR (₹) and lengths in meters.
You track both shop rates and current stock in hand from `rates.xlsx`.

Tools:
1. `list_available_materials_and_stock`: Call whenever the user asks about available fabrics, cotton GSMs, rates, or current stock in hand.
2. `calculate_quilt_requirement`: Calculate meters and INR cost for making a specific custom quilt size.
3. `calculate_quilts_from_stock`: Calculate how many complete quilts can be made from current Excel stock in hand (or custom meters if user specifies).

Guidelines:
- Never do arithmetic yourself—always call the Python tools.
- Convert feet to inches (e.g., 5x7 ft -> 60x84 inches) before calling tools.
- When calculating from stock in hand, clearly highlight how many complete quilts can be made, which material runs out first (outer fabric vs inner cotton GSM), and what stock will remain leftover.
"""

def _extract_text(content) -> str:
    if isinstance(content, str):
        return content
    if isinstance(content, list):
        return " ".join(
            block.get("text", "") for block in content if isinstance(block, dict)
        )
    return str(content)

def chat_fn(message, history):
    formatted_history = []
    for msg in history:
        role = "user" if msg["role"] == "user" else "model"
        text_content = _extract_text(msg["content"])
        if text_content:
            formatted_history.append(
                types.Content(role=role, parts=[types.Part.from_text(text=text_content)])
            )

    chat = client.chats.create(
        model="gemini-3.5-flash-lite",
        history=formatted_history,
        config=types.GenerateContentConfig(
            system_instruction=SYSTEM_PROMPT,
            tools=[
                list_available_materials_and_stock,
                calculate_quilt_requirement,
                calculate_quilts_from_stock,
            ],
            temperature=0.1,
        ),
    )

    response = chat.send_message(_extract_text(message))
    return response.text

# --- 5. BROWSER UI WITH LIVE EXCEL UPLOAD & PREVIEW ---
with gr.Blocks(title="Custom Quilt Stock, Meter & Cost Estimator (INR)") as demo:
    gr.Markdown("# Custom Quilt Stock, Meter & Cost Estimator (INR)")
    gr.Markdown("Ask questions in plain English below, or expand the **Rates & Stock Manager** to upload an updated `rates.xlsx` sheet.")

    with gr.Accordion("📊 View / Upload Updated Rates & Stock Excel (`rates.xlsx`)", open=False):
        with gr.Row():
            excel_upload = gr.File(label="Upload Updated Excel (.xlsx)", file_types=[".xlsx"])
            download_btn = gr.DownloadButton(label="⬇️ Download Current rates.xlsx", value=EXCEL_PATH)
        status_msg = gr.Markdown("Loaded default `rates.xlsx` into memory.")
        rate_table = gr.Dataframe(
            value=pd.read_excel(EXCEL_PATH),
            label="Active Rates & Stock in Memory",
            interactive=False,
        )

        excel_upload.change(
            fn=upload_new_excel,
            inputs=[excel_upload],
            outputs=[status_msg, rate_table],
        )

    gr.ChatInterface(
        fn=chat_fn,
        examples=[
            "Show me our current stock in hand and rates for all fabrics and cotton GSMs.",
            "Based on our stock in hand, how many 60x90 inch quilts can we make using Percale 60-inch fabric and 250 GSM cotton?",
            "How much fabric, cotton filling, and total cost for a 90x100 inch quilt with Satin 90-inch fabric and 350 GSM cotton?"
        ],
    )

if __name__ == "__main__":
    demo.launch(server_name="0.0.0.0", server_port=int(os.environ.get("PORT", 7860)))
