import os
import re
import json
import pandas as pd
import numpy as np
from fuzzywuzzy import process
from openai import OpenAI
from dotenv import load_dotenv
from dateutil.parser import parse as month_parse
import streamlit as st
import plotly.express as px
import speech_recognition as sr
import streamlit as st


def synonym_analyzer(text):
    """
    Maps known synonyms or equivalent financial/accounting terms
    to standardized dataset column names or canonical labels.
    """
    synonyms = {
        "net_outstanding": [
            "net o/s", "net balance", 
        ],
        "grand_total": ["total amount", "final amount", "total invoice", "invoice total"],
        "balance": ["os", "outstanding balance", "balance amt", "total due"],
        "partner_tagging": ["partner name", "customer name", "account", "client name"],
        "total_gst": ["tax total", "gst total", "total tax"],
        "basic": ["sales", "revenue", "basic amount", "base amount"],
        "amount_receivable_in_bank": ["receivable in bank", "amount in bank", "collection in bank"],
        "igst": ["integrated gst", "igst tax"],
        "cgst": ["central gst", "cgst tax"],
        "sgst": ["state gst", "sgst tax"],
        "month": ["collection month", "billing month", "invoice month"],
        "amt received in bank" :["amt received in bank", "amt received", "amount received"]
    }

    clean_text = text.strip().lower()
    for canonical, variants in synonyms.items():
        if clean_text == canonical:
            return canonical
        if any(re.search(rf"\b{re.escape(v)}\b", clean_text) for v in variants):
            return canonical
    return clean_text


def sentence_formatter(response_text):
    """
    Converts model output like:
    "💡 The sum of 'grand total' is 11352.23 (in thousand) for filters {'partner_tagging': 'Shailendra'}"
    into:
    "💡 The sum of grand total for Shailendra is 11,352.23 (in thousand)."
    """

    # Remove duplicate lines if repeated
    unique_lines = list(dict.fromkeys(line.strip() for line in response_text.split("\n") if line.strip()))

    formatted_responses = []
    for line in unique_lines:
        match = re.search(
            r"(sum|average|max|min|count) of '([^']+)' is ([\d\.,]+)(?:.*\{.*'([\w\s]+)'.*\})?",
            line,
            flags=re.IGNORECASE
        )
        if match:
            operation, metric, value, filter_value = match.groups()
            try:
                value = float(value.replace(",", ""))
                formatted_value = f"{value:,.2f}"
            except ValueError:
                formatted_value = value
                

            sentence = f"💡 The {operation.lower()} of {metric} "
            if filter_value:
                sentence += f"for {filter_value.strip()} "
            sentence += f"is {formatted_value}"

            if "(in thousand)" in line.lower():
                sentence += " (in thousand)"
            sentence += "."

            formatted_responses.append(sentence)
        else:
            formatted_responses.append(line)

    return "\n".join(formatted_responses)


def preprocess_user_prompt(prompt):
    words = prompt.split()
    return " ".join(synonym_analyzer(w) for w in words)


def generate_summary(result, aggregation="sum"):
    """
    Converts a structured query result like:
        {"metric": "basic", "value": 17627017.96, "filters": {"partner_tagging": "Bijal D"}}
    into a grammatically correct and human-readable summary.
    
    Supports any aggregation type (sum, avg, count, max, etc.)
    and formats multiple filters naturally.
    """

    metric = result.get("metric", "value")
    value = result.get("value", 0)
    filters = result.get("filters", {})

    formatted_value = f"{value:,.2f}" if isinstance(value, (int, float)) else str(value)

    agg_phrases = {
        "sum": f"The total of '{metric}'",
        "avg": f"The average of '{metric}'",
        "mean": f"The average of '{metric}'",
        "count": f"The count of '{metric}' entries",
        "max": f"The maximum value of '{metric}'",
        "min": f"The minimum value of '{metric}'",
    }
    agg_text = agg_phrases.get(aggregation.lower(), f"The {aggregation} of '{metric}'")

    if not filters:
        filter_text = ""
    else:
        filter_parts = []
        for k, v in filters.items():
            key_name = k.replace("_", " ").title()
            filter_parts.append(f"{key_name} = '{v}'")
        filter_text = " for " + " and ".join(filter_parts)

    return f"{agg_text} is {formatted_value}{filter_text}."



load_dotenv()
client = OpenAI(api_key=os.getenv("OPENAI_API_KEY"))
 
EXCEL_PATH = r"file.xlsx"
if not os.path.exists(EXCEL_PATH):
    raise FileNotFoundError(f"File not found: {EXCEL_PATH}")
 
df = pd.read_excel(EXCEL_PATH)
df.columns = [c.strip().lower() for c in df.columns]
 
# Clean numeric columns
for col in df.columns:
    df[col] = df[col].astype(str).str.replace(",", "").str.replace("₹", "").str.strip()
    try:
        df[col] = pd.to_numeric(df[col])
    except:
        pass

def safe_convert(value):
    if pd.isna(value):
        return None
    if isinstance(value, (np.int64, np.float64, int, float)):
        return float(value)
    if isinstance(value, (pd.Timestamp, np.monthtime64)):
        return str(value)
    return str(value)
 
def fuzzy_column_lookup(name, columns):
    normalized_name = synonym_analyzer(name)
    match, score = process.extractOne(normalized_name.lower(), columns)
    return match if score > 60 else normalized_name.lower()
 
def parse_llm_response(text):
    match = re.search(r"(\{.*\}|\[.*\])", text, re.DOTALL)
    if not match:
        return None
    json_text = match.group(1).replace("'", '"').replace("None", "null").replace("True", "true").replace("False", "false")
    try:
        return json.loads(json_text)
    except:
        return None
 
 
def format_result(result):
    if isinstance(result, (int, float, np.number)):
        return f"{result:,.2f}"
    else:
        return str(result)
   
def group_operation(df, col, group_by, operation="sum"):
    grouped = df.groupby(group_by)[col]
    if operation == "sum":
        return grouped.sum().to_dict()
    elif operation == "max":
        return grouped.max().to_dict()
    elif operation == "min":
        return grouped.min().to_dict()
    else:
        return {}
import pandas as pd
 
def calculate_amount_receivable(df, partner_taggings=None, months=None):
    """
    Calculate Amount Receivable in Bank for given partners and months.
   
    Parameters:
    - df: pandas DataFrame containing the data
    - partner_taggings: list of partner names (or single string) to filter, default = all
    - months: list of month-year strings like ['Sep-25', 'Oct-25'], default = all
   
    Returns:
    - Dictionary of partner -> month -> sum
    """
   
    df.columns = [col.strip().lower().replace(" ", "_") for col in df.columns]
   
    df['collection_months'] = pd.to_monthtime(df['collection_months'], errors='coerce')
   
    if partner_taggings:
        if isinstance(partner_taggings, str):
            partner_taggings = [partner_taggings]
        df = df[df['partner_tagging'].isin(partner_taggings)]
   
    if months:
        if isinstance(months, str):
            months = [months]
        df = df[df['collection_month'].isin(months)]
   
    result = df.groupby(['partner_tagging', 'collection_month'])['amt_receivable_in_bank'].sum().to_dict()
   
    return result
 
# -----------------------------
# LLM Query Handler
# -----------------------------
def ask_llm(user_prompt, df):
    results = []        
    temp_results = [] 

    system_prompt = f"""
You are a numeric Excel assistant. Supported operations: sum, average, min, max, count, count_distinct, group_sum, group_max, top_n, arithmetic, graph.
Return **only JSON**. Filters can be applied. Support multi-filters and arithmetic calculations.
 
Example numeric prompts (few-shot):

# 10️⃣ sum of grand total for party name Axis Bank 
{{ "operation": "sum", "column": "grand total", "filters": {{ "Party Name": "<party_name>" }} }}


 
# 10️⃣ sum of grand total for remarks where Professional Fees is Mentioned
{{ "operation": "sum", "column": "grand total", "filters": {{ "Remarks": "<remarks>" }} }}


# # 1️⃣ How much collection is committed by Bijal in the sept

# {{ "operation": "sum", "column": "balance", "filters": {{ "partner_tagging": "Bijal Doshi", "Collection Dates" : "2025-09" }}}}


# What is the sum of amount recieved in the bank for the month of dec-25 for nimish
  {{ "operation": "sum", "column": "amt receivable in bank", "filters": {{ "partner_tagging": "Nimish", "date": "2025-12-01" }}}}


# What is the sales for the month of  dec-25 for nimish
  {{ "operation": "sum", "column": "Basic", "filters": {{ "partner_tagging": "Nimish", "date": "2025-12-01" }}}}



# What is the balance for more than 100 days for kartik

{{
  "operation": "sum",
  "column": "balance",
  "filters": {{
    "partner_tagging": "Kartik Rad",
    "Aging Bucket": [ "100-120", "121-150", ">150"]
  }}}}


# What is the balance for less than 45 days for kartik

{{
  "operation": "sum",
  "column": "balance",
  "filters": {{
    "partner_tagging": "Kartik Rad",
    "Aging Bucket": [ ">40", ">45"]
  }}}}

# What is the balance for less than 150 days for kartik

{{
  "operation": "sum",
  "column": "balance",
  "filters": {{
    "partner_tagging": "Kartik Rad",
    "Aging Bucket": [ '>40', '>45', '>60', '>90', '>150', '100-120', '121-150', '0-10', '11-20', '21-30', '31-40']
  }}}}



# 1️⃣ Balance (O/S) for Bijal Doshi
{{ "operation": "sum", "column": "Balance", "filters": {{ "partner_tagging": "Bijal Doshi" }} }}
 

#What is the  Net Outstanding for Bijal
{{ "operation": "sum", "column": "Net Outstanding", "filters": {{ "partner_tagging": "Bijal" }} }}
 
# 3️⃣ Basic (Sales/Revenue) value for Bijal
{{ "operation": "sum", "column": " Basic ", "filters": {{ "partner_tagging": "Bijal" }} }}
 
# 4️⃣ Balance for more than 90 days for Nimish
{{
  "operation": "sum",
  "column": "balance",
  "filters": {{
    "partner_tagging": "Nimish",
    "Aging Bucket": [">90", "100-120", "121-150", ">150"]
  }}
}}
 
# 5️⃣ Sales/Revenue for the month of Sept-25 for Bijal
{{ "operation": "sum", "column": "Basic", "filters": {{ "partner_tagging": "Bijal", "month": "2025-09" }} }}
 
# 6️⃣ Overall collection received in Sept-25
{{ "operation": "sum", "column": "collection_received", "filters": {{ "month": "2025-09" }} }}
 

 
# 1️⃣ sum of grand total
{{ "operation": "sum", "column": "grand total", "filters": {{}} }}
 
# 2️⃣ sum of grand total for Shailendra
{{ "operation": "sum", "column": "grand total", "filters": {{ "partner_tagging": "Shailendra" }} }}
 
# 3️⃣ calculate net receipt as percentage of grand total
[
    {{ "operation": "sum", "column": "net_receipt", "filters": {{}} }},
    {{ "operation": "sum", "column": "grand_total", "filters": {{}} }},
    {{ "operation": "arithmetic", "formula": "(result1 / result2) * 100" }}
]
 
# 4️⃣ total igst and cgst for Maharashtra
[
    {{ "operation": "sum", "column": "igst", "filters": {{ "location": "Maharashtra" }} }},
    {{ "operation": "sum", "column": "cgst", "filters": {{ "location": "Maharashtra" }} }}
]
 
# 5️⃣ average of net receipt by partner name
{{ "operation": "group_avg", "column": "net_receipt", "group_by": "partner_tagging" }}
 
# 6️⃣ difference between grand total and total gst
[
    {{ "operation": "sum", "column": "grand_total", "filters": {{}} }},
    {{ "operation": "sum", "column": "total_gst", "filters": {{}} }},
    {{ "operation": "arithmetic", "formula": "result1 - result2" }}
]
 
 
# 8️⃣ count the invoices in Maharashtra
{{ "operation": "count", "column": "invoice_no", "filters": {{ "location": "Maharashtra" }} }}
 

 
# 10️⃣ sum of grand total for address Mumbai
{{ "operation": "sum", "column": "grand total", "filters": {{ "address": "Mumbai" }} }}
 
# 11️⃣ net receipt as percentage of grand total for address Maharashtra
[
    {{ "operation": "sum", "column": "net receipt", "filters": {{ "address": "Maharashtra" }} }},
    {{ "operation": "sum", "column": "grand total", "filters": {{ "address": "Maharashtra" }} }},
    {{ "operation": "arithmetic", "formula": "(result1 / result2) * 100" }}
]
 

 

 
# 14️⃣ average of igst and cgst
[
    {{ "operation": "average", "column": "igst", "filters": {{}} }},
    {{ "operation": "average", "column": "cgst", "filters": {{}} }}
]
 
# 15️⃣ sum of net receipt for March 2025
{{ "operation": "sum", "column": "net receipt", "filters": {{ "month": "2025-03" }} }}
 

 
# 17️⃣ total number of unique partners
{{ "operation": "count_distinct", "column": "partner_tagging" }}
 
# 18️⃣ compare sum of basic for Jan-25 and Feb-25
[
    {{ "operation": "sum", "column": "total basic", "filters": {{ "month": "2025-01" }} }},
    {{ "operation": "sum", "column": "total basic", "filters": {{ "month": "2025-02" }} }},
    {{ "operation": "arithmetic", "formula": "result1 - result2" }}
]

 

 
# 23️⃣ total basic plus total gst for March 2025
[
    {{ "operation": "sum", "column": "total basic", "filters": {{ "month": "2025-03" }} }},
    {{ "operation": "sum", "column": "total gst", "filters": {{ "month": "2025-03" }} }},
    {{ "operation": "arithmetic", "formula": "result1 + result2" }}
]
 
 
# 25️⃣ count how many transactions are from address Pune
{{ "operation": "count", "column": "partner_tagging", "filters": {{ "address": "Pune" }} }}
 

 
# 27️⃣ total net receipt for December 2024
{{ "operation": "sum", "column": "net receipt", "filters": {{ "month": "Dec-2024" }} }}
 
# 28️⃣ average total basic for address Mumbai
{{ "operation": "average", "column": "total basic", "filters": {{ "address": "Mumbai" }} }}
 

 
# 33️⃣ count of unique customers for address Maharashtra
{{ "operation": "count_distinct", "column": "customer name", "filters": {{ "address": "Maharashtra" }} }}
 
# 34️⃣ total net receipt where competency is Cyber and address is Mumbai
{{ "operation": "sum", "column": "net receipt", "filters": {{ "competency": "Cyber", "address": "Mumbai" }} }}
 
# 35️⃣ ratio of total gst to grand total
[
    {{ "operation": "sum", "column": "total gst", "filters": {{}} }},
    {{ "operation": "sum", "column": "grand total", "filters": {{}} }},
    {{ "operation": "arithmetic", "formula": "(result1 / result2)" }}
]
 
# 36️⃣ sum of igst for each month
{{ "operation": "group_sum", "column": "igst", "group_by": "month" }}
 
# 37️⃣ total revenue (grand total minus gst) for March 2025
[
    {{ "operation": "sum", "column": "grand total", "filters": {{ "month": "March 2025" }} }},
    {{ "operation": "sum", "column": "total gst", "filters": {{ "month": "March 2025" }} }},
    {{ "operation": "arithmetic", "formula": "result1 - result2" }}
]
 
Example graph prompts (few-shot):
1️⃣ bar chart of grand total per partner → {{
    "operation": "graph",
    "chart_type": "bar",
    "x_column": "partner name",
    "y_column": "grand total",
    "aggregation": "sum",
    "insight": "Shows total grand total collected by each partner."
}}
 
2️⃣ pie chart of total basic per partner → {{
    "operation": "graph",
    "chart_type": "pie",
    "x_column": "partner name",
    "y_column": "total basic",
    "aggregation": "sum",
    "insight": "Distribution of total basic among partners."
}}
 
3️⃣ line chart of balance per month → {{
    "operation": "graph",
    "chart_type": "line",
    "x_column": "month",
    "y_column": "balance",
    "aggregation": "sum",
    "insight": "Shows trend of balance over time."
}}
 
4️⃣ bar chart of amount received in bank per partner → {{
    "operation": "graph",
    "chart_type": "bar",
    "x_column": "partner name",
    "y_column": "amount received in bank in sept-25",
    "aggregation": "sum",
    "insight": "Shows total amount received in bank by each partner."
}}
 
5️⃣ pie chart of collection committed per partner → {{
    "operation": "graph",
    "chart_type": "pie",
    "x_column": "partner name",
    "y_column": "collection committed in sept 2025",
    "aggregation": "sum",
    "insight": "Distribution of collection committed among partners."
}}
 
6️⃣ line chart of current O/S per partner → {{
    "operation": "graph",
    "chart_type": "line",
    "x_column": "partner name",
    "y_column": "current o/s as per latest sales register",
    "aggregation": "sum",
    "insight": "Trend of current outstanding per partner."
}}
 
7️⃣ bar chart of unadjusted collection per partner → {{
    "operation": "graph",
    "chart_type": "bar",
    "x_column": "partner name",
    "y_column": "unadjusted collection - sept-25",
    "aggregation": "sum",
    "insight": "Shows unadjusted collection per partner."
}}
 
8️⃣ pie chart of amount received in bank per month → {{
    "operation": "graph",
    "chart_type": "pie",
    "x_column": "month",
    "y_column": "amount received in bank in sept-25",
    "aggregation": "sum",
    "insight": "Distribution of total amounts received in bank across months."
}}
 
9️⃣ line chart of grand total trend per month → {{
    "operation": "graph",
    "chart_type": "line",
    "x_column": "month",
    "y_column": "grand total",
    "aggregation": "sum",
    "insight": "Trend of grand total across months."
}}
 
Respond **only in JSON**.
 
 
# ⚙️ Dataset Column Notes (use these exact names in filters)
- 'partner_tagging'  (partner name)
- 'Aging Bucket'     (aging bucket; use values below)
- 'balance'          (numeric column to sum)
- 'month'            (month filters)
- other numeric columns: 'grand total', amt received in bank', 'net receipt', 'total gst', etc.
 

 
# Rules:# -------------------------------




# -------------------------------
# ⚙️ Rules for Aging Bucket filtering
# -------------------------------
# ✅ Use only these exact tokens for 'Aging Bucket':
# ['>40', '>45', '>60', '>90', '100-120', '121-150', '>150']
#
# 🧭 Interpret day ranges and thresholds as follows:
#
# 🟩 For "more than X days" queries → include all *higher* aging ranges only.
# Examples:
#   "more than 40 days"  → [">45", ">60", ">90", "100-120", "121-150", ">150"]
#   "more than 45 days"  → [">60", ">90", "100-120", "121-150", ">150"]
#   "more than 60 days"  → [">90", "100-120", "121-150", ">150"]
#   "more than 90 days"  → ["100-120", "121-150", ">150"]
#   "more than 120 days" → ["121-150", ">150"]
#
# 🟦 For "less than X days" queries → include all *lower* aging ranges only.
# Examples:
#   "less than 45 days"  → [">40", ">45"]
#   "less than 60 days"  → [">40", ">45",">60",">90"]
#   "less than 90 days"  → [">40", ">45", ">60"]
#   "less than 120 days" → [">40", ">45", ">60", ">90", "100-120"]
#   "less than 150 days" → [">40", ">45", ">60", ">90", "100-120", "121-150",">150"]



#   Use the exact column name "Aging Bucket" when filtering by buckets.

# - When asked for amount recived in the bank dont choose the columns amount recieved in bank in sept 25
 "The query is returning 0.0 because it is attempting to SUM a date column ('collection dates'), which is not numeric. Summing dates does not produce a meaningful result. To correctly calculate how much collection is committed, you must SUM a numeric column like 'balance', 'grand total', or 'net receipt', while using 'collection dates' only as a filter (or using the 'month' column) to select the relevant rows"
 ""When the query asks for 'collection committed' by a partner in a specific month, use the 'Collection Dates' column to determine the month, not the 'month' column. Filter rows where 'Collection Dates' fall within the target month (e.g., 2025-09-01 to 2025-09-30) This ensures accurate totals even if the 'month' column is empty or inconsistent"
"""
    query = f"User question: {preprocess_user_prompt(user_prompt)}\n\nRespond only in JSON."

    response = client.chat.completions.create(
        model="gpt-4.1-mini",
        messages=[
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": query},
        ],
        temperature=0.0,
    )
 

   
    content = response.choices[0].message.content
    instructions = parse_llm_response(content)
    if instructions is None:
        return [f"⚠️ Failed to parse JSON from LLM: {content}"]
 
    if not isinstance(instructions, list):
        instructions = [instructions]
 


        # instructions = parse_instructions(user_prompt)



    # for instr in instructions:
    #     # ensures scaling keywords are available

    for idx, instr in enumerate(instructions):
        instr["user_prompt"] = user_prompt  
        if instr.get("operation") == "arithmetic":
            try:
                formula = instr.get("formula", "").strip()
                safe_namespace = {f"result{i+1}": temp_results[i] for i in range(len(temp_results))}
                result = eval(formula, {"pd": pd, "np": np}, safe_namespace)
                results.append(f"✅ ARITHMETIC result = {format_result(result)}\n💡 Formula: {formula}")
               # results.append(f"✅ ARITHMETIC result = {format_result(result)}\n💡 Formula: {formula}")
 
            except Exception as e:
                results.append(f"⚠️ Error evaluating arithmetic: {e}")
            continue
        # --------------------------------------------------------
# Scaling logic (thousand / lakh / crore)
# --------------------------------------------------------
        user_prompt = str(instr.get("user_prompt", "")).lower()

        scale_factor = 1
        scale_text = ""

        if "thousand" in user_prompt:
            scale_factor = 1_000
            scale_text = " (in thousand)"
        elif "lakh" in user_prompt:
            scale_factor = 1_00_000
            scale_text = " (in lakh)"
        elif "crore" in user_prompt:
            scale_factor = 1_00_00_000
            scale_text = " (in crore)"

        explanation = "..."
# --------------------------------------------------------
 
        # Handle graphs
        if instr.get("operation") == "graph":
            x_col = fuzzy_column_lookup(instr.get("x_column", ""), df.columns)
            y_col = fuzzy_column_lookup(instr.get("y_column", ""), df.columns)
            chart_type = instr.get("chart_type", "bar")
            agg_func = instr.get("aggregation", "sum")
 
            if x_col not in df.columns or y_col not in df.columns:
                results.append(f"⚠️ Column '{x_col}' or '{y_col}' not found for graph.")
                continue
 
            temp_df = df.groupby(x_col, as_index=False)[y_col].sum() if agg_func=="sum" else df[[x_col, y_col]]
           
            if chart_type == "bar":
                fig = px.bar(temp_df, x=x_col, y=y_col, text=y_col, title=instr.get("insight", ""))
            elif chart_type == "pie":
                fig = px.pie(temp_df, names=x_col, values=y_col, title=instr.get("insight", ""))
            elif chart_type == "line":
                fig = px.line(temp_df, x=x_col, y=y_col, title=instr.get("insight", ""))
            else:
                results.append(f"⚠️ Unsupported chart type '{chart_type}'")
                continue
            results.append({"graph": fig, "insight": instr.get("insight", "")})
            continue
 
        # Numeric operations
        col = fuzzy_column_lookup(instr.get("column", ""), df.columns)
        if col not in df.columns:
            results.append(f"⚠️ Column '{col}' not found.")
            continue
 
        filtered_df = df.copy()
        for k, v in instr.get("filters", {}).items():
            k = fuzzy_column_lookup(k, df.columns)
            if k not in df.columns:
                continue
            if isinstance(v, list):
                pattern = "|".join([re.escape(str(item)) for item in v])
                filtered_df = filtered_df[filtered_df[k].astype(str).str.contains(pattern, case=False, na=False)]
            else:
                try:
                    v_month = month_parse(str(v), fuzzy=True)
                    filtered_df = filtered_df[pd.to_monthtime(filtered_df[k]).dt.month == v_month.month()]
                except:
                    filtered_df = filtered_df[filtered_df[k].astype(str).str.contains(str(v), case=False, na=False)]
 
        operation = instr.get("operation", "sum").lower()
        group_by = instr.get("group_by")
        if group_by:
            group_by_col = fuzzy_column_lookup(group_by, df.columns)
            result = group_operation(filtered_df, col, group_by_col, operation)
        elif operation == "sum":
            result = pd.to_numeric(filtered_df[col], errors='coerce').sum() / scale_factor
        elif operation in ["average", "mean"]:
            result = pd.to_numeric(filtered_df[col], errors='coerce').mean() / scale_factor
        elif operation == "max":
            result = pd.to_numeric(filtered_df[col], errors='coerce').max()
        elif operation == "min":
            result = pd.to_numeric(filtered_df[col], errors='coerce').min()
        elif operation == "count":
            result = filtered_df[col].count()
        elif operation == "count_distinct":
            result = filtered_df[col].nunique()

        else:
            results.append(f"⚠️ Unsupported operation '{operation}'")
            continue

        explanation = f"The {operation} of '{col}' is {format_result(result)}{scale_text}"

        if instr.get("filters"):
            explanation += f" for filters {instr['filters']}"

        results.append(f"💡 {explanation}")



 
        temp_results.append(result)
        explanation = f"The {operation} of '{col}' is {format_result(result)}{scale_text}"
        if instr.get("filters"):
            explanation += f" for filters {instr['filters']}"
        results.append(f"💡 {explanation}")
 
    return results

import math
 

_numeric_cols = [
    'balance', 'grand total', 'amount received in bank in sept-25',
    'total basic', 'total gst', 'net receipt',
    'tds', 'ope', 'amt receivable in bank', 'net outstanding'
]
 
for c in _numeric_cols:
    if c in df.columns:
        df[c] = (
            df[c].astype(str)
            .str.replace(",", "", regex=False)
            .str.replace("₹", "", regex=False)
            .str.strip()
            .replace("-", "0")
            .replace("#REF!", "0")
        )
        df[c] = pd.to_numeric(df[c], errors='coerce').fillna(0.0)
 
if 'month' in df.columns:
    df['month'] = df['month'].astype(str).str.strip().str.lower()
else:
    df['month'] = ""
 
if 'month' in df.columns:
    try:
        df['__parsed_month'] = pd.to_monthtime(df['month'], errors='coerce')
    except:
        df['__parsed_month'] = pd.NaT
else:
    df['__parsed_month'] = pd.NaT
 
partners = df['partner tagging'].dropna().unique()
report_rows = []
 
for partner in partners:
    partner_df = df[df['partner tagging'] == partner].copy()
 
    opening_balance = partner_df[~partner_df['month'].str.contains('sep', na=False)]['balance'].sum()
 
    current_os = 0.0
    if not partner_df.empty:
        if partner_df['__parsed_month'].notna().any():
            latest_row = partner_df.loc[partner_df['__parsed_month'].idxmax()]
            current_os = float(latest_row.get('balance', 0.0) or 0.0)
        else:
            current_os = float(partner_df['balance'].max() or 0.0)
 
    collection_committed = partner_df[
    partner_df['month'].str.contains('sep', case=False, na=False)
]['grand total'].sum() / 1e5
    amt_received_sept = partner_df['amount received in bank in sept-25'].sum() if 'amount received in bank in sept-25' in partner_df.columns else 0.0
 
    unadjusted_collection = collection_committed - amt_received_sept
 

    total_received = amt_received_sept + max(unadjusted_collection, 0.0)
 
 
    final_gap = opening_balance + collection_committed - total_received
 
    # Helper to format display in lakhs with placeholders
    def to_display(value, use_lakh=True, dash_if_zero=True, ref_if_zero=False, precision=2):
        # value is numeric
        if value == 0:
            if ref_if_zero:
                return "#REF!"
            return "-" if dash_if_zero else 0.0
        val = (value / 1e5) if use_lakh else value
        # Round and strip trailing zeros
        return round(val, precision)
 
    opening_display = to_display(opening_balance, use_lakh=True, dash_if_zero=True, ref_if_zero=False)
    current_os_display = "#REF!" if current_os == 0 else round(current_os/1e5, 2)
    collection_committed_display = to_display(collection_committed, use_lakh=True, dash_if_zero=True)
    amt_received_display = to_display(amt_received_sept, use_lakh=True, dash_if_zero=True)
    unadjusted_display = to_display(unadjusted_collection, use_lakh=True, dash_if_zero=True, ref_if_zero=True)
    total_received_display = to_display(total_received, use_lakh=True, dash_if_zero=True, ref_if_zero=True)
    final_gap_display = to_display(final_gap, use_lakh=True, dash_if_zero=True, ref_if_zero=True)
 
    report_rows.append([
        partner,
        opening_display,
        current_os_display,
        collection_committed_display,
        amt_received_display,
        unadjusted_display,
        total_received_display,
        final_gap_display
    ])
 
partner_table = pd.DataFrame(report_rows, columns=[
    "Partner's Name",
    "Opening Balance as on 01st Sept 2025 (Amount Receivable)",
    "Current O/S as per latest sales register",
    "Collection Committed in Sept 2025",
    "Amount Received in Bank in Sept-25",
    "Unadjusted Collection - Sept-25",
    "Total Amount Received in Bank in Sept-25",
    "Final Gap/Surplus"
])
 
numeric_totals = {
    "Opening Balance as on 01st Sept 2025 (Amount Receivable)": 0.0,
    "Current O/S as per latest sales register": 0.0,
    "Collection Committed in Sept 2025": 0.0,
    "Amount Received in Bank in Sept-25": 0.0,
    "Unadjusted Collection - Sept-25": 0.0,
    "Total Amount Received in Bank in Sept-25": 0.0,
    "Final Gap/Surplus": 0.0
}
 
# Loop through partner_table and safely extract numeric part
for col in numeric_totals.keys():
    numeric_vals = pd.to_numeric(
        partner_table[col].replace("#REF!", np.nan).replace("-", np.nan),
        errors="coerce"
    )
    numeric_totals[col] = numeric_vals.sum(skipna=True)
 
# Convert to lakhs and round to 2 decimals
for k in numeric_totals.keys():
    numeric_totals[k] = round(numeric_totals[k], 2)
 
# Build total rows
total_row = pd.Series(["Total"] + list(numeric_totals.values()), index=partner_table.columns)
unadjusted_row = pd.Series(
    ["Unadjusted Collection"] + ["#REF!"]*len(numeric_totals),
    index=partner_table.columns
)
grand_row = pd.Series(
    ["Grand Total"] + list(numeric_totals.values()),
    index=partner_table.columns
)
 
# Append rows
partner_table = pd.concat([partner_table, total_row.to_frame().T, unadjusted_row.to_frame().T, grand_row.to_frame().T], ignore_index=True)
 
# Clean up helper column if created
if '__parsed_month' in df.columns:
    df.drop(columns='__parsed_month', inplace=True)
# -----------------------------
# Streamlit UI
# -----------------------------
# -----------------------------
# Streamlit UI
# -----------------------------
 
import streamlit as st
import speech_recognition as sr
from io import BytesIO
from gtts import gTTS
import plotly.express as px


st.set_page_config(
    page_title="Operations Dashboard",
    layout="wide",
    initial_sidebar_state="expanded"
)

st.markdown(
    """
    <style>
    body {
        background-color: #cce6ff;  /* Light blue */
    }
    .stContainer {
        background-color: #ffffff !important;
        box-shadow: 0 4px 12px rgba(0, 0, 0, 0.25);
        border-radius: 10px;
        padding: 20px;
    }
    .stDataFrame, .element-container {
        box-shadow: 0 4px 12px rgba(0, 0, 0, 0.25) !important;
        border-radius: 10px;
        padding: 10px;
        background-color: #ffffff !important;
    }
    h1, h2, h3 {
        text-shadow: 1px 1px 2px rgba(0,0,0,0.2);
    }
    div.stButton > button {
        box-shadow: 0 4px 8px rgba(0,0,0,0.2);
        border-radius: 8px;
    }
    </style>
    """,
    unsafe_allow_html=True
)

st.title("📊 Partner Collection & Gap Report")
 
# KPI Cards
st.subheader("📌 KPIs")
total_grand = df['grand total'].sum()
total_received = df['amount received in bank in sept-25'].sum()
total_balance = df['balance'].sum()
col1, col2, col3 = st.columns(3)
col1.metric("💰 Total Grand Total", f"{total_grand:,.2f}")
col2.metric("🏦 Total Received", f"{total_received:,.2f}")
col3.metric("📉 Total Balance", f"{total_balance:,.2f}")


st.subheader("Partner-wise Collection Table")
st.dataframe(partner_table)

# -----------------------------------------------
# QUERY INTERFACE (Text + Voice, Unified & Clean)
# -----------------------------------------------
st.subheader("Ask Numeric or Graph Queries (LLM Excel Assistant)")

# Initialize session states for query and result
if "last_query" not in st.session_state:
    st.session_state.last_query = ""
if "last_result" not in st.session_state:
    st.session_state.last_result = ""
if "last_graphs" not in st.session_state:
    st.session_state.last_graphs = []

# ---- TEXT INPUT ----
user_prompt = st.text_input(
    "💬 Type your query (e.g., sum of grand total per partner):",
    key="manual_query_input",
    value=st.session_state.last_query
)

if st.button("Run Query"):
    if not user_prompt.strip():
        st.warning("⚠️ Please enter a query before running.")
    else:
        try:
            results = ask_llm(user_prompt, df)
            st.session_state.last_query = user_prompt
            st.session_state.last_graphs = []

            if results:
                # Handle graph and text responses
                text_results = []
                for r in results:
                    if isinstance(r, dict) and "graph" in r:
                        st.session_state.last_graphs.append(r)
                    else:
                        text_results.append(str(r))

                response_text = "\n".join(text_results)
                formatted_output = sentence_formatter(response_text)
                st.session_state.last_result = formatted_output
                st.rerun()  # ✅ add here

            else:
                st.session_state.last_result = "⚠️ No valid operations performed or no matching data found."
        except Exception as e:
            st.session_state.last_result = f"⚠️ Error: {e}"

# --------------------------
# INIT SESSION STATE
# --------------------------
if "start_voice" not in st.session_state:
    st.session_state.start_voice = False

if "audio_file" not in st.session_state:
    st.session_state.audio_file = None

if "recorder_id" not in st.session_state:
    st.session_state.recorder_id = 0

# --------------------------
# START BUTTON
# --------------------------
if st.button("🎧 Start Voice Query"):
    st.session_state.start_voice = True
    st.session_state.audio_file = None
    st.session_state.recorder_id += 1      # force new recorder widget
    st.rerun()

# --------------------------
# AUDIO RECORDER
# --------------------------
if st.session_state.start_voice:

    audio_file = st.audio_input(
        "🎤 Speak now and click Stop when done",
        key=f"audio_recorder_{st.session_state.recorder_id}"
    )

    if audio_file is not None:
        st.session_state.audio_file = audio_file
        st.session_state.start_voice = False   # stop recorder view
        st.rerun()

# --------------------------
# AUTO PROCESS VOICE
# --------------------------
if st.session_state.audio_file is not None:

    with st.spinner("Transcribing (English only)..."):
        transcript = client.audio.transcriptions.create(
            model="whisper-1",
            file=st.session_state.audio_file,
            language="en"
        ).text

    st.success(f"🗣️ You said: {transcript}")

    # ---- YOUR LLM LOGIC ----
    results = ask_llm(transcript, df)

    st.session_state.last_query = transcript
    st.session_state.last_graphs = []

    text_results = []
    for r in results:
        if isinstance(r, dict) and "graph" in r:
            st.session_state.last_graphs.append(r)
        else:
            text_results.append(str(r))

    st.session_state.last_result = sentence_formatter("\n".join(text_results))

    # ✔️ CLEAR audio + ensure next recording is fresh
    st.session_state.audio_file = None
    st.session_state.recorder_id += 1
    st.rerun()


if st.session_state.get("last_query"):
    st.markdown(f"**💬 Query:** {st.session_state.last_query}")
    st.info(st.session_state.last_result)

    for g in st.session_state.last_graphs:
        st.subheader("📈 Graphical Representation")
        st.plotly_chart(g["graph"])
        st.caption(g.get("insight", ""))


st.subheader("🥧 Total Basic Distribution per Partner")
if "partner tagging" in df.columns and "total basic" in df.columns:
    pie_df = df.groupby("partner tagging", as_index=False)["total basic"].sum()
    fig_pie = px.pie(
        pie_df,
        names="partner tagging",
        values="total basic",
        title="Distribution of Total Basic among Partners",
        color_discrete_sequence=px.colors.qualitative.Set3,
    )
    st.plotly_chart(fig_pie)

# Bar Chart
st.subheader("📊 Grand Total per Partner")
if "partner tagging" in df.columns and "grand total" in df.columns:
    bar_df = df.groupby("partner tagging", as_index=False)["grand total"].sum()
    fig_bar = px.bar(
        bar_df,
        x="partner tagging",
        y="grand total",
        text="grand total",
        title="Grand Total Collected by Each Partner",
        color="grand total",
        color_continuous_scale="Turbo",
    )
    st.plotly_chart(fig_bar)

# Heatmap
st.subheader("🌡️ Monthly Collection Heatmap")
if (
    "partner tagging" in df.columns
    and "month" in df.columns
    and "amount received in bank in sept-25" in df.columns
):
    heat_df = df.pivot_table(
        index="partner tagging",
        columns="month",
        values="amount received in bank in sept-25",
        aggfunc="sum",
        fill_value=0,
    )
    fig_heat = px.imshow(
        heat_df,
        labels=dict(x="Month", y="Partner", color="Amount Collected"),
        text_auto=True,
        aspect="auto",
        color_continuous_scale="Viridis",
    )
    st.plotly_chart(fig_heat)

    # Top 5 Partners
    top5_df = (
        df.groupby("partner tagging", as_index=False)["amount received in bank in sept-25"]
        .sum()
        .nlargest(5, "amount received in bank in sept-25")
    )
    fig_top5 = px.bar(
        top5_df,
        x="partner tagging",
        y="amount received in bank in sept-25",
        text="amount received in bank in sept-25",
        color="amount received in bank in sept-25",
        title="Top 5 Partners by Amount Collected",
        template="plotly_dark",
    )
    st.plotly_chart(fig_top5)
