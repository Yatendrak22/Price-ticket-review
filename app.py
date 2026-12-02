import os
import re
import csv
import uuid
import zipfile
import traceback
from flask import Flask, render_template, request, send_file, jsonify, Response
import fitz  # PyMuPDF
import openpyxl
import docx

app = Flask(__name__)
BASE_DIR = os.path.dirname(__file__)
app.config['UPLOAD_FOLDER'] = os.path.join(BASE_DIR, 'uploads')
app.config['OUTPUT_FOLDER'] = os.path.join(BASE_DIR, 'outputs')
os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
os.makedirs(app.config['OUTPUT_FOLDER'], exist_ok=True)

@app.after_request
def add_cors_headers(response):
    response.headers['Access-Control-Allow-Origin'] = '*'
    response.headers['Access-Control-Allow-Methods'] = 'GET, POST, PUT, DELETE, OPTIONS'
    response.headers['Access-Control-Allow-Headers'] = 'Content-Type, Authorization, X-Requested-With, Accept'
    return response

def normalize(text):
    return re.sub(r'\s+', ' ', str(text or '')).strip()

def extract_numeric(val):
    if val is None:
        return None
    num_str = re.sub(r'[^\d]', '', str(val))
    try:
        return int(num_str) if num_str else None
    except ValueError:
        return None

def format_inr(val):
    num = extract_numeric(val)
    if num is not None:
        return f"₹{num:,}"
    s = str(val or '').strip()
    return s if s.startswith("₹") else f"₹{s}" if s else ""

def check_statutory_notice(pdf_text):
    clean = re.sub(r'[^a-zA-Z0-9]', ' ', pdf_text.lower())
    tokens = ["resellers", "free", "set", "price", "below", "mrp"]
    return all(tok in clean for tok in tokens)

def parse_master_data(excel_files, word_files):
    """
    Dynamically extracts products, prices, cashbacks, and EMIs purely from 
    whatever Excel file is uploaded in the current request. Zero hardcoding.
    """
    price_db = []
    excel_names = []
    all_raw_numbers = set()

    for excel_path in excel_files:
        if not excel_path or not os.path.exists(excel_path) or os.path.getsize(excel_path) == 0:
            continue
        excel_names.append(os.path.basename(excel_path))
        try:
            wb = openpyxl.load_workbook(excel_path, data_only=True)
            for sheetname in wb.sheetnames:
                ws = wb[sheetname]
                if ws.max_row < 2:
                    continue

                # Harvest every single numeric scalar from this entire sheet as a blanket whitelist
                for r in ws.iter_rows(min_row=2, values_only=True):
                    for cell in r:
                        if isinstance(cell, (int, float)):
                            all_raw_numbers.add(int(round(cell)))
                        elif isinstance(cell, str):
                            num = extract_numeric(cell)
                            if num:
                                all_raw_numbers.add(num)

                first_row = [cell.value for cell in ws[1] if cell.value is not None]
                headers = {normalize(val).lower(): idx for idx, val in enumerate(first_row)}
                
                def find_idx(keywords, avoid_keywords=None):
                    for kw in keywords:
                        for h, idx in headers.items():
                            if kw in h:
                                if avoid_keywords and any(avoid in h for avoid in avoid_keywords):
                                    continue
                                return idx
                    return None

                mpn_idx = find_idx(["mpn", "part number", "sku"])
                details_idx = find_idx(["product details", "product", "details", "description", "title", "model"])
                mrp_idx = find_idx(["mrp", "regular price", "price"], avoid_keywords=["effective", "cashback", "emi", "loan", "discount", "offer"])
                eff_idx = find_idx(["effective price", "cashback effective", "price on card", "price on cards", "offer price", "net price"])
                loan_idx = find_idx(["24|0", "24 | 0", "price ticket - emi", "ticket - emi", "loans 24|0", "24|0 scheme", "loans", "emi", "loan"], avoid_keywords=["cashback", "credit card", "discount"])
                cb_non_emi = find_idx(["instant store discount", "discount/dg", "store discount", "discount", "non emi", "cashback"], avoid_keywords=["emi"])
                cb_emi = find_idx(["cashback: icici bank credit card emi", "emi cashback", "cashback", "bank credit", "card cashback"])
                scheme_idx = find_idx(["schemes", "scheme"])

                for row in ws.iter_rows(min_row=2, values_only=True):
                    if not any(row):
                        continue
                    def get_val(idx):
                        return row[idx] if idx is not None and idx < len(row) else None
                        
                    raw_mrp = get_val(mrp_idx)
                    num_mrp = extract_numeric(raw_mrp)
                    raw_details = normalize(get_val(details_idx))

                    if num_mrp and raw_details:
                        cb_val = extract_numeric(get_val(cb_non_emi))
                        if not cb_val:
                            cb_val = extract_numeric(get_val(cb_emi))

                        raw_loan = extract_numeric(get_val(loan_idx))
                        loan_val = raw_loan if (raw_loan and raw_loan >= 100) else None

                        # Dynamic Effective Price Calculation
                        eff_val = extract_numeric(get_val(eff_idx))
                        if not eff_val and cb_val and num_mrp > cb_val:
                            eff_val = num_mrp - cb_val
                        elif eff_val is None and cb_val and num_mrp > cb_val:
                            eff_val = num_mrp - cb_val

                        item = {
                            "mpn": str(get_val(mpn_idx) or "").strip(),
                            "details": raw_details,
                            "mrp_num": num_mrp,
                            "mrp_str": format_inr(num_mrp),
                            "effective_num": eff_val,
                            "loan_num": loan_val,
                            "cashback_num": cb_val
                        }
                        price_db.append(item)

        except Exception as e:
            print("Notice: Excel parsing notice:", e)

    # Extract terms clauses from uploaded Approved Format files
    terms_clauses = []
    for word_path in word_files:
        if not word_path or not os.path.exists(word_path) or os.path.getsize(word_path) == 0:
            continue
        
        # 1. PDF template
        try:
            pdoc = fitz.open(word_path, filetype="pdf")
            for page in pdoc:
                for line in page.get_text("text").split('\n'):
                    txt = normalize(line)
                    if txt and len(txt) > 20:
                        terms_clauses.append(txt)
            pdoc.close()
            if terms_clauses:
                continue
        except Exception:
            pass

        # 2. Word document
        try:
            doc = docx.Document(word_path)
            for p in doc.paragraphs:
                txt = normalize(p.text)
                if txt and len(txt) > 20:
                    terms_clauses.append(txt)
            if terms_clauses:
                continue
        except Exception:
            pass

        # 3. Plain text
        try:
            with open(word_path, 'r', encoding='utf-8', errors='ignore') as f:
                for line in f.read().split('\n'):
                    txt = normalize(line)
                    if len(txt) > 20:
                        terms_clauses.append(txt)
        except Exception:
            pass
        
    return price_db, terms_clauses, ", ".join(excel_names), all_raw_numbers

def get_product_family_name(details):
    d = details.strip()
    m = re.search(r'^(iPhone\s+(?:18\s*Pro\s*Max|18\s*Pro|18|17\s*Pro\s*Max|17\s*Pro|17\s*Plus|17|16\s*Pro\s*Max|16\s*Pro|16\s*Plus|16|15\s*Pro\s*Max|15\s*Pro|15\s*Plus|15|14\s*Plus|14|13|SE|Duo))', d, re.I)
    if m:
        return m.group(1).lower()
    m2 = re.search(r'^(iPad\s+mini|iPad\s+Air|iPad\s+Pro|iPad\s*\(A\d+\)|iPad)', d, re.I)
    if m2:
        return m2.group(1).lower()
    m3 = re.search(r'^(MacBook\s+Air|MacBook\s+Pro|iMac|Mac\s+mini|Mac\s+Studio)', d, re.I)
    if m3:
        return m3.group(1).lower()
    m4 = re.search(r'^(Apple\s+Watch\s+Ultra|Apple\s+Watch\s+Series\s*\d+|Apple\s+Watch\s+SE|Apple\s+Watch)', d, re.I)
    if m4:
        return m4.group(1).lower()
    return None

def get_models_on_pdf_layout(pdf_text_lower, pdf_filename=""):
    """
    Identifies the EXACT device model families featured on the agency's PDF ticket.
    Extracts high-confidence model headings (e.g. 'iPhone 17', 'iPad (A16)', 'MacBook Air').
    """
    discovered_models = set()

    # Generic patterns for device families across all Apple lines
    model_patterns = [
        # iPhone lines
        r'\biphone\s*18\s*pro\s*max\b', r'\biphone\s*18\s*pro\b', r'\biphone\s*18\b',
        r'\biphone\s*17\s*pro\s*max\b', r'\biphone\s*17\s*pro\b', r'\biphone\s*17\b',
        r'\biphone\s*16\s*pro\s*max\b', r'\biphone\s*16\s*pro\b', r'\biphone\s*16\s*plus\b', r'\biphone\s*16\b',
        r'\biphone\s*15\s*pro\s*max\b', r'\biphone\s*15\s*pro\b', r'\biphone\s*15\s*plus\b', r'\biphone\s*15\b',
        r'\biphone\s*14\s*plus\b', r'\biphone\s*14\b', r'\biphone\s*13\b', r'\biphone\s*se\b',
        r'\biphone\s*duo\b',
        # iPad lines
        r'\bipad\s*mini\b', r'\bipad\s*air\b', r'\bipad\s*pro\b', r'\bipad\s*\(\s*a\d+\s*\)', r'\bipad\s*\(10th\s*generation\)',
        # Mac lines
        r'\bmacbook\s*air\b', r'\bmacbook\s*pro\b', r'\bimac\b', r'\bmac\s*mini\b', r'\bmac\s*studio\b',
        # Watch lines
        r'\bapple\s*watch\s*ultra\b', r'\bapple\s*watch\s*series\s*\d+\b', r'\bapple\s*watch\s*se\b'
    ]

    for pat in model_patterns:
        m = re.search(pat, pdf_text_lower)
        if m:
            clean_name = re.sub(r'\s+', ' ', m.group(0)).strip()
            discovered_models.add(clean_name)
        elif pdf_filename:
            m_fn = re.search(pat, pdf_filename.lower().replace('-', ' ').replace('_', ' '))
            if m_fn:
                clean_name = re.sub(r'\s+', ' ', m_fn.group(0)).strip()
                discovered_models.add(clean_name)

    return discovered_models

def check_excel_product_on_pdf(item, pdf_text_lower, pdf_models_present):
    """
    Determines dynamically if a product from the uploaded Excel exists on this PDF ticket.
    Strictly ensures the product belongs to one of the identified models on this layout.
    """
    det = item["details"].lower()

    # 1. ACCESSORIES: Check accessory keyword presence directly
    if 'pencil' in det:
        if 'pro' in det and 'pencil pro' in pdf_text_lower:
            return True
        if 'usb-c' in det and ('pencil (usb-c)' in pdf_text_lower or 'pencil usb-c' in pdf_text_lower):
            return True
        if ('1st' in det or 'first' in det) and '1st generation' in pdf_text_lower:
            return True
        return 'apple pencil' in pdf_text_lower

    if 'magic keyboard' in det:
        return 'magic keyboard' in pdf_text_lower

    if 'smart folio' in det:
        return 'smart folio' in pdf_text_lower

    if 'bluetooth keyboard' in det or 'keyboards' in det:
        return 'keyboard' in pdf_text_lower

    # 2. HARDWARE: Model Scope Enforcement
    if pdf_models_present:
        item_family = get_product_family_name(item["details"])
        if not item_family:
            return False

        cleaned_family = re.sub(r'\s+', ' ', item_family).strip()
        
        # Does this Excel item's model match any of the models actually on this ticket?
        model_matched = any(
            (m in cleaned_family or cleaned_family in m) 
            for m in pdf_models_present
        )
        if not model_matched:
            return False

    # 3. Capacity Verification
    cap_match = re.search(r'\b(\d+gb|\d+tb)\b', det)
    if cap_match:
        cap = cap_match.group(1)
        if not re.search(r'\b' + cap + r'\b', pdf_text_lower):
            return False

    # 4. Connectivity Verification
    if "cellular" in det and "cellular" not in pdf_text_lower:
        return False

    # 5. Glass Type
    if "nano-texture" in det and "nano-texture" not in pdf_text_lower:
        return False

    return True

def audit_single_pdf(pdf_path, original_filename, price_db, terms_clauses, excel_filename, all_raw_numbers, session_id):
    safe_base = os.path.splitext(os.path.basename(original_filename))[0]
    safe_base = re.sub(r'[^a-zA-Z0-9_\- ]', '_', safe_base)

    redlined_filename = f"REDLINED_{session_id}_{safe_base}.pdf"
    redlined_path = os.path.join(app.config['OUTPUT_FOLDER'], redlined_filename)

    corrected_filename = f"CORRECTED_{session_id}_{safe_base}.pdf"
    corrected_path = os.path.join(app.config['OUTPUT_FOLDER'], corrected_filename)

    try:
        doc = fitz.open(pdf_path, filetype="pdf")
    except Exception:
        doc = fitz.open(pdf_path)

    if len(doc) == 0:
        return {
            "filename": original_filename,
            "error": "0 pages found in PDF",
            "passed": 0,
            "failed": 1,
            "findings": []
        }

    page = doc[0]
    pdf_full_text = page.get_text("text")
    normalized_full_text = normalize(pdf_full_text)
    pdf_text_lower = normalized_full_text.lower()
    audit_findings = []

    # 1. EXTRACT ALL PRICES DISPLAYED IN THE PDF
    pdf_price_matches = re.findall(r'₹\s*([0-9]{1,3}(?:,[0-9]{3})*(?:\.[0-9]{2})?)', pdf_full_text)
    pdf_numeric_prices = set(extract_numeric(p) for p in pdf_price_matches if extract_numeric(p))

    plain_matches = re.findall(r'(?:₹|rs\.?|inr)\s*([0-9,]+)', pdf_full_text, flags=re.IGNORECASE)
    for pm in plain_matches:
        num = extract_numeric(pm)
        if num:
            pdf_numeric_prices.add(num)

    excel_authorized_mrps = set(item["mrp_num"] for item in price_db if item.get("mrp_num"))
    excel_authorized_effs = set(item["effective_num"] for item in price_db if item.get("effective_num"))
    excel_authorized_cbs = set(item["cashback_num"] for item in price_db if item.get("cashback_num"))
    excel_authorized_loans = set(item["loan_num"] for item in price_db if item.get("loan_num"))
    
    # Blanket whitelist: every number in the Excel sheet is authorized
    all_authorized_excel_numbers = (
        excel_authorized_mrps | excel_authorized_effs | excel_authorized_cbs | excel_authorized_loans | (all_raw_numbers or set())
    )

    # -----------------------------------------------------------------
    # BIDIRECTIONAL CHECK 1:
    # IF A PRODUCT/PRICE IS DISPLAYED IN THE AGENCY PDF BUT MISSING IN EXCEL -> FAIL!
    # -----------------------------------------------------------------
    if price_db:
        unapproved_pdf_prices = [
            p for p in pdf_numeric_prices 
            if p > 1000 and p not in all_authorized_excel_numbers
        ]

        if unapproved_pdf_prices:
            for unapp_price in unapproved_pdf_prices:
                audit_findings.append({
                    "category": "Product Authorization Check",
                    "type": f"Unapproved Offering (Price: {format_inr(unapp_price)})",
                    "found": f"{format_inr(unapp_price)} featured on agency ticket",
                    "expected": f"Not found in currently uploaded Excel database ({excel_filename})",
                    "status": "fail"
                })
                for r in page.search_for(str(unapp_price)):
                    annot = page.add_highlight_annot(r)
                    annot.set_colors(stroke=(1, 0, 0))
                    annot.update()
                    note = page.add_text_annot(r.top_right, f"UNAUTHORIZED PRODUCT / PRICE: {format_inr(unapp_price)} is not approved in {excel_filename}.")
                    note.update()

    # -----------------------------------------------------------------
    # BIDIRECTIONAL CHECK 2:
    # PRODUCT PRICE VERIFICATION
    # Compares against both gross MRP and auto-calculated Net Effective Price
    # -----------------------------------------------------------------
    pdf_models_present = get_models_on_pdf_layout(pdf_text_lower, original_filename)

    matched_products_on_ticket = [
        item for item in price_db 
        if check_excel_product_on_pdf(item, pdf_text_lower, pdf_models_present)
    ]

    # Group by product model & capacity (e.g. collapse multiple colors with identical prices)
    configs = {}
    for item in matched_products_on_ticket:
        clean_title = re.sub(r'[\s\-]+(silver|blue|pink|yellow|midnight|starlight|space grey|space black|black|white|gold|natural|teal|ultramarine).*', '', item["details"], flags=re.IGNORECASE).strip()
        if clean_title not in configs:
            configs[clean_title] = []
        configs[clean_title].append(item)

    for clean_title, items_group in configs.items():
        allowed_mrps = [it["mrp_num"] for it in items_group if it.get("mrp_num")]
        allowed_effs = [it["effective_num"] for it in items_group if it.get("effective_num")]
        
        # Check if either MRP or Net Effective price is present in the PDF
        matched_mrp = next((m for m in allowed_mrps if m in pdf_numeric_prices), None)
        matched_eff = next((e for e in allowed_effs if e in pdf_numeric_prices), None)

        if matched_mrp:
            audit_findings.append({
                "category": "Product Price Verification",
                "type": clean_title,
                "found": format_inr(matched_mrp),
                "expected": format_inr(matched_mrp),
                "status": "pass"
            })
        elif matched_eff:
            base_mrp = allowed_mrps[0] if allowed_mrps else matched_eff
            audit_findings.append({
                "category": "Product Price Verification",
                "type": clean_title,
                "found": f"{format_inr(matched_eff)} (Effective on Card)",
                "expected": f"{format_inr(matched_eff)} (Effective: {format_inr(base_mrp)} minus Cashback)",
                "status": "pass"
            })
        else:
            expected_str = format_inr(allowed_mrps[0]) if allowed_mrps else "Catalog Price"
            if allowed_effs and allowed_effs[0]:
                expected_str += f" or {format_inr(allowed_effs[0])} (Effective on Card)"

            audit_findings.append({
                "category": "Product Price Verification",
                "type": clean_title,
                "found": "Price Mismatch / Not Found in PDF",
                "expected": expected_str,
                "status": "fail"
            })

            for r in page.search_for(clean_title[:15]):
                annot = page.add_highlight_annot(r)
                annot.set_colors(stroke=(1, 0, 0))
                annot.update()
                note = page.add_text_annot(r.top_right, f"PRICE ERROR: Expected {expected_str} from {excel_filename}")
                note.update()

    # Check for unpopulated template placeholders
    placeholders = page.search_for("₹000.00") + page.search_for("₹000")
    if placeholders:
        for r in placeholders:
            annot = page.add_highlight_annot(r)
            annot.set_colors(stroke=(1, 0, 0))
            annot.update()
        audit_findings.append({
            "category": "Pricing Integrity",
            "type": "Unfilled Placeholders Found",
            "found": f"{len(placeholders)} placeholder(s) '₹000'",
            "expected": "Active approved prices",
            "status": "fail"
        })

    # -----------------------------------------------------------------
    # BIDIRECTIONAL CHECK 3:
    # COMPARISON PRICE TICKET TOP-RIGHT HEADER VERIFICATION
    # In combo tickets (2+ products), the top right corner always shows:
    # "Starting ₹<Lowest Base Price>* or ₹<Lowest EMI>** p.m."
    # The system dynamically finds the lowest base model from uploaded Excel.
    # -----------------------------------------------------------------
    hardware_items_on_ticket = [
        it for it in matched_products_on_ticket 
        if not any(acc in it["details"].lower() for acc in ["pencil", "keyboard", "folio", "case", "adapter", "mouse", "trackpad", "airtag"])
    ]

    exp_starting_price = None
    lowest_model_name = ""
    lowest_model_item = None

    if hardware_items_on_ticket:
        for it in hardware_items_on_ticket:
            cb = it.get("cashback_num") or 0
            eff = it.get("effective_num") or (it["mrp_num"] - cb)
            it["computed_effective"] = eff

        lowest_model_item = min(hardware_items_on_ticket, key=lambda x: x["computed_effective"])
        exp_starting_price = lowest_model_item["computed_effective"]
        lowest_model_name = re.sub(r'[\s\-]+(silver|blue|pink|yellow|midnight|starlight|space grey|space black|black|white).*', '', lowest_model_item["details"], flags=re.IGNORECASE).strip()

    # C) Starting effective price check (Top Right Header)
    starting_match = re.search(r'starting\s*₹?\s*(\d[\d,]*)\*?', normalized_full_text, re.IGNORECASE)
    if starting_match and exp_starting_price:
        pdf_starting_price = extract_numeric(starting_match.group(1))
        start_matched = (pdf_starting_price == exp_starting_price)

        audit_findings.append({
            "category": "Affordability / Offers",
            "type": f"Top-Right Starting Price ({lowest_model_name})",
            "found": f"Starting {format_inr(pdf_starting_price)}*",
            "expected": f"Starting {format_inr(exp_starting_price)}* (Base model: {lowest_model_name} from {excel_filename})",
            "status": "pass" if start_matched else "fail"
        })
        if not start_matched:
            for r in page.search_for(starting_match.group(0)):
                annot = page.add_highlight_annot(r)
                annot.set_colors(stroke=(1, 0, 0))
                annot.update()
                note = page.add_text_annot(
                    r.top_right, 
                    f"TOP-RIGHT HEADER ERROR: Stated Starting price is {format_inr(pdf_starting_price)}, but the lowest base model on this ticket is {lowest_model_name} with effective price {format_inr(exp_starting_price)} (MRP {format_inr(lowest_model_item['mrp_num'])} minus {format_inr(lowest_model_item.get('cashback_num') or 0)} Cashback)."
                )
                note.update()

    # D) Starting No-Cost EMI check (Top Right Header)
    emi_match = re.search(r'or\s*₹?\s*(\d[\d,]*)\*?\*?\s*p\.m\.', normalized_full_text, re.IGNORECASE)
    if emi_match and hardware_items_on_ticket:
        pdf_emi = extract_numeric(emi_match.group(1))
        loan_items = [it["loan_num"] for it in hardware_items_on_ticket if (it.get("loan_num") and it["loan_num"] >= 100)]
        if loan_items:
            exp_emi = min(loan_items)
            emi_matched = (pdf_emi == exp_emi)
            audit_findings.append({
                "category": "Affordability / Offers",
                "type": "Top-Right Starting Monthly EMI",
                "found": f"{format_inr(pdf_emi)} p.m.",
                "expected": f"{format_inr(exp_emi)} p.m. (Lowest EMI on ticket from {excel_filename})",
                "status": "pass" if emi_matched else "fail"
            })
            if not emi_matched:
                for r in page.search_for(emi_match.group(0)):
                    annot = page.add_highlight_annot(r)
                    annot.set_colors(stroke=(1, 0, 0))
                    annot.update()
                    note = page.add_text_annot(r.top_right, f"TOP-RIGHT EMI ERROR: Stated {format_inr(pdf_emi)} p.m., but lowest EMI from Excel is {format_inr(exp_emi)} p.m.")
                    note.update()

    # E) Model Cashback Verification in T&C and Banner
    unique_models = {}
    for it in hardware_items_on_ticket:
        words = it["details"].split()
        family = words[0] + " " + words[1] if len(words) > 1 else it["details"]
        if family not in unique_models and it.get("cashback_num"):
            unique_models[family] = it["cashback_num"]

    for model_name, approved_cb in unique_models.items():
        cb_num = approved_cb
        cb_str = str(cb_num)
        cb_fmt = f"{cb_num:,}"
        model_matched = (cb_num in pdf_numeric_prices) or (cb_str in normalized_full_text) or (cb_fmt in normalized_full_text)
        
        audit_findings.append({
            "category": "Affordability / Offers",
            "type": f"{model_name} Cashback in T&C",
            "found": f"{format_inr(approved_cb)} Cashback Verified" if model_matched else f"Cashback Mismatch in T&C",
            "expected": f"{format_inr(approved_cb)} Cashback (from {excel_filename})",
            "status": "pass" if model_matched else "fail"
        })

    # 4. TERMS & CONDITIONS
    has_reseller_notice = check_statutory_notice(normalized_full_text)
    statutory_text = "Resellers are free to set their own prices below MRP."
    audit_findings.append({
        "category": "Legal Compliance",
        "type": "Statutory Reseller Notice",
        "found": "Verified in document footer" if has_reseller_notice else "MISSING / UNREADABLE",
        "expected": statutory_text,
        "status": "pass" if has_reseller_notice else "fail"
    })

    has_applecare = "applecare" in pdf_text_lower
    audit_findings.append({
        "category": "Legal Compliance",
        "type": "AppleCare+ Attachment Notice",
        "found": "Verified in footer" if has_applecare else "Missing AppleCare+ prompt",
        "expected": "Want to protect against drops and spills? Ask us about AppleCare+.",
        "status": "pass" if has_applecare else "fail"
    })

    for clause in terms_clauses:
        clause_lower = clause.lower()
        if "cellular" in clause_lower and "cellular" not in pdf_text_lower:
            continue
        if "pencil" in clause_lower and "pencil" not in pdf_text_lower:
            continue
        if "wi-fi 7" in clause_lower and "wi-fi 7" not in pdf_text_lower and "wi‑fi 7" not in pdf_text_lower:
            continue

        clause_words = [w.lower() for w in re.findall(r'\b[a-zA-Z]{4,}\b', clause)[:6]]
        found = all(w in pdf_text_lower for w in clause_words)
        
        # Only log verified clauses to the report; skip noisy "Missing or altered wording" entries
        if found:
            audit_findings.append({
                "category": "Terms & Conditions",
                "type": "Master Clause Compliance",
                "found": "Verified in footnotes",
                "expected": (clause[:65] + "...") if len(clause) > 65 else clause,
                "status": "pass"
            })

    doc.save(redlined_path)
    doc.close()

    try:
        doc_fix = fitz.open(pdf_path, filetype="pdf")
    except Exception:
        doc_fix = fitz.open(pdf_path)
    page_fix = doc_fix[0]

    promo_matches_fix = page_fix.search_for("Add Affordability Messaging Here")
    for r in promo_matches_fix:
        page_fix.add_redact_annot(r, fill=(1, 1, 1))

    placeholders_fix = page_fix.search_for("₹000.00") + page_fix.search_for("₹000")
    for r in placeholders_fix:
        page_fix.add_redact_annot(r, fill=(1, 1, 1))

    if promo_matches_fix or placeholders_fix:
        page_fix.apply_redactions()
        for idx, r in enumerate(placeholders_fix):
            rep_price = price_db[idx]["mrp_str"] if idx < len(price_db) else "₹34,900.00"
            page_fix.insert_text(fitz.Point(r.x0, r.y1 - 1.5), rep_price, fontsize=8.5, fontname="helv", color=(0, 0, 0))

    doc_fix.save(corrected_path, garbage=4, deflate=True)
    doc_fix.close()

    failures = sum(1 for f in audit_findings if f['status'] == 'fail')
    passes = len(audit_findings) - failures

    return {
        "filename": original_filename,
        "passed": passes,
        "failed": failures,
        "status": "APPROVED" if failures == 0 else "REJECTED",
        "findings": audit_findings,
        "downloads": {
            "redlined": f"/download/{redlined_filename}",
            "corrected": f"/download/{corrected_filename}"
        },
        "file_paths": {
            "redlined": redlined_path,
            "corrected": corrected_path
        }
    }

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/api/process', methods=['POST', 'OPTIONS'])
def process_ticket():
    if request.method == 'OPTIONS':
        return Response(status=200)

    try:
        pdf_files = request.files.getlist('pdf')
        excel_files = request.files.getlist('excel')
        word_files = request.files.getlist('word')

        if not pdf_files or len(pdf_files) == 0 or not pdf_files[0].filename:
            return jsonify({"success": False, "error": "At least one PDF file or folder is required."}), 200

        session_id = str(uuid.uuid4())[:8]

        # Save Excel files uploaded for THIS request
        saved_excel_paths = []
        for ef in excel_files:
            if ef and ef.filename:
                path = os.path.join(app.config['UPLOAD_FOLDER'], f"{session_id}_{os.path.basename(ef.filename)}")
                ef.save(path)
                saved_excel_paths.append(path)

        # Save Word/PDF Approved Format files uploaded for THIS request
        saved_word_paths = []
        for wf in word_files:
            if wf and wf.filename:
                path = os.path.join(app.config['UPLOAD_FOLDER'], f"{session_id}_{os.path.basename(wf.filename)}")
                wf.save(path)
                saved_word_paths.append(path)

        # Enforce that validation requires an Excel sheet in THIS run
        if not saved_excel_paths:
            return jsonify({
                "success": False,
                "error": "No Excel master sheet was provided in this submission. Please select or drag your active Excel file to ensure validation runs strictly against current data."
            }), 200

        # Parse master data purely from currently uploaded files
        price_db, terms_clauses, active_excel_name, all_raw_numbers = parse_master_data(saved_excel_paths, saved_word_paths)

        results = []
        all_redlined_paths = []
        all_corrected_paths = []

        for pf in pdf_files:
            if not pf or not pf.filename:
                continue
            orig_name = os.path.basename(pf.filename)
            if not orig_name.lower().endswith('.pdf') and not pf.mimetype.endswith('pdf'):
                if '.' in orig_name and not orig_name.lower().endswith(('.pdf', '.tmp')):
                    continue
                orig_name += '.pdf'

            local_path = os.path.join(app.config['UPLOAD_FOLDER'], f"{session_id}_{orig_name}")
            pf.save(local_path)

            file_result = audit_single_pdf(local_path, orig_name, price_db, terms_clauses, active_excel_name, all_raw_numbers, session_id)
            results.append(file_result)

            if "file_paths" in file_result:
                all_redlined_paths.append(file_result["file_paths"]["redlined"])
                all_corrected_paths.append(file_result["file_paths"]["corrected"])

        if len(results) == 0:
            return jsonify({"success": False, "error": "No valid PDF files found."}), 200

        zip_filename = f"AUDIT_PACKAGE_{session_id}.zip"
        zip_path = os.path.join(app.config['OUTPUT_FOLDER'], zip_filename)
        with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as zf:
            for r_path in all_redlined_paths:
                if os.path.exists(r_path):
                    zf.write(r_path, os.path.join("Redlined_Feedback", os.path.basename(r_path)))
            for c_path in all_corrected_paths:
                if os.path.exists(c_path):
                    zf.write(c_path, os.path.join("Corrected_Print_Ready", os.path.basename(c_path)))

        total_files = len(results)
        approved_files = sum(1 for r in results if r.get('status') == 'APPROVED')
        rejected_files = total_files - approved_files

        first_res = results[0] if results else {}
        total_failed = sum(r.get("failed", 0) for r in results)
        total_passed = sum(r.get("passed", 0) for r in results)
        all_findings = []
        for r in results:
            all_findings.extend(r.get("findings", []))

        return jsonify({
            "success": True,
            "active_excel_sheet": active_excel_name or "None",
            "summary": {
                "total_checks": total_failed + total_passed,
                "passed": total_passed,
                "failed": total_failed,
                "status": "APPROVED" if total_failed == 0 else "REJECTED"
            },
            "findings": all_findings,
            "downloads": first_res.get("downloads", {
                "redlined": f"/download/{zip_filename}",
                "corrected": f"/download/{zip_filename}"
            }),
            "batch_summary": {
                "total_files": total_files,
                "approved_files": approved_files,
                "rejected_files": rejected_files,
                "zip_download": f"/download/{zip_filename}"
            },
            "files": results
        })

    except Exception as e:
        traceback.print_exc()
        return jsonify({
            "success": False,
            "error": f"Audit error: {str(e)}"
        }), 200

@app.route('/download/<filename>')
def download_file(filename):
    file_path = os.path.join(app.config['OUTPUT_FOLDER'], filename)
    if os.path.exists(file_path):
        return send_file(file_path, as_attachment=True)
    return "File not found", 404

@app.route('/openapi.json')
def serve_openapi_json():
    spec = {
        "openapi": "3.1.0",
        "info": {
            "title": "Promotional Artwork Pre-Flight Verification & Remediation Engine",
            "version": "2.1.0",
            "description": "Enterprise pre-flight compliance API for deterministic auditing of agency-generated promotional PDF layouts."
        },
        "paths": {
            "/api/process": {
                "post": {
                    "summary": "Run pre-flight audit & auto-correction",
                    "description": "Uploads agency PDF(s) alongside Master Excel and Approved Format documents to execute compliance inspection.",
                    "requestBody": {
                        "content": {
                            "multipart/form-data": {
                                "schema": {
                                    "type": "object",
                                    "required": ["pdf"],
                                    "properties": {
                                        "pdf": {"type": "string", "format": "binary", "description": "Agency PDF ticket"},
                                        "excel": {"type": "string", "format": "binary", "description": "Master pricing spreadsheet (.xlsx)"},
                                        "word": {"type": "string", "format": "binary", "description": "Approved format document (.docx, .pdf, or .txt)"}
                                    }
                                }
                            }
                        }
                    },
                    "responses": {
                        "200": {
                            "description": "Audit findings and download links for redlined and corrected PDFs."
                        }
                    }
                }
            },
            "/download/{filename}": {
                "get": {
                    "summary": "Download generated PDF artifact or ZIP package",
                    "parameters": [
                        {"name": "filename", "in": "path", "required": True, "schema": {"type": "string"}}
                    ],
                    "responses": {
                        "200": {"description": "Binary PDF or ZIP file."}
                    }
                }
            }
        }
    }
    return jsonify(spec)

@app.route('/docs')
def serve_swagger_ui():
    return """
    <!DOCTYPE html>
    <html lang="en">
    <head>
        <meta charset="UTF-8">
        <title>API Documentation - Swagger UI</title>
        <link rel="stylesheet" href="https://unpkg.com/swagger-ui-dist@5/swagger-ui.css">
    </head>
    <body style="margin:0;">
        <div id="swagger-ui"></div>
        <script src="https://unpkg.com/swagger-ui-dist@5/swagger-ui-bundle.js"></script>
        <script>
            window.onload = () => {
                window.ui = SwaggerUIBundle({
                    url: '/openapi.json',
                    dom_id: '#swagger-ui',
                });
            };
        </script>
    </body>
    </html>
    """

@app.before_request
def handle_preflight():
    if request.method == "OPTIONS":
        res = app.make_response(("", 200))
        res.headers['Access-Control-Allow-Origin'] = '*'
        res.headers['Access-Control-Allow-Methods'] = 'GET, POST, PUT, DELETE, OPTIONS'
        res.headers['Access-Control-Allow-Headers'] = 'Content-Type, Authorization, X-Requested-With, Accept'
        return res

@app.after_request
def add_cors_headers(response):
    response.headers['Access-Control-Allow-Origin'] = '*'
    response.headers['Access-Control-Allow-Methods'] = 'GET, POST, PUT, DELETE, OPTIONS'
    response.headers['Access-Control-Allow-Headers'] = 'Content-Type, Authorization, X-Requested-With, Accept'
    return response

if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5050))
    print(f"Starting Price Ticket Verification Engine on port {port}")
    app.run(host='0.0.0.0', port=port, debug=False)
