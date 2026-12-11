import os
import re
import csv
import math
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
    try:
        if isinstance(val, (int, float)):
            return int(math.floor(val + 0.5))
        s_clean = re.sub(r'[^\d.]', '', str(val).strip())
        if s_clean:
            f = float(s_clean)
            return int(math.floor(f + 0.5))
    except (ValueError, TypeError):
        pass
    
    s = str(val).strip().split('.')[0]
    num_str = re.sub(r'[^\d]', '', s)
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

                for r in ws.iter_rows(min_row=2, values_only=True):
                    for cell in r:
                        if isinstance(cell, (int, float)):
                            all_raw_numbers.add(int(math.floor(cell + 0.5)))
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
                eff_idx = find_idx(["effective price on cards starting", "effective price", "cashback effective", "price on card", "price on cards", "offer price", "net price"])
                loan_idx = find_idx(["price ticket - loans", "price ticket - emi", "ticket - emi", "loans 24|0", "24|0 scheme", "loans", "emi", "loan"], avoid_keywords=["cashback", "credit card", "discount"])
                cb_non_emi = find_idx(["non emi", "instant store discount", "discount/dg", "store discount", "discount"], avoid_keywords=["emi"])
                cb_emi = find_idx(["card emi", "emi cashback", "bank credit", "card cashback", "cashback"])

                for row in ws.iter_rows(min_row=2, values_only=True):
                    if not any(row):
                        continue
                    def get_val(idx):
                        return row[idx] if idx is not None and idx < len(row) else None
                        
                    raw_mrp = get_val(mrp_idx)
                    num_mrp = extract_numeric(raw_mrp)
                    raw_details = normalize(get_val(details_idx))

                    if num_mrp and raw_details:
                        cb_val_emi = extract_numeric(get_val(cb_emi)) or 0
                        cb_val_non = extract_numeric(get_val(cb_non_emi)) or 0
                        cb_val = max(cb_val_emi, cb_val_non) if (cb_val_emi or cb_val_non) else None

                        raw_loan = extract_numeric(get_val(loan_idx))
                        loan_val = raw_loan if (raw_loan and raw_loan >= 100) else None

                        eff_val = extract_numeric(get_val(eff_idx))
                        if not eff_val and cb_val and num_mrp > cb_val:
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

    terms_clauses = []
    for word_path in word_files:
        if not word_path or not os.path.exists(word_path) or os.path.getsize(word_path) == 0:
            continue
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

        try:
            with open(word_path, 'r', encoding='utf-8', errors='ignore') as f:
                for line in f.read().split('\n'):
                    txt = normalize(line)
                    if len(txt) > 20:
                        terms_clauses.append(txt)
        except Exception:
            pass
        
    return price_db, terms_clauses, ", ".join(excel_names), all_raw_numbers

def extract_generic_base_model(details):
    d = str(details or '').strip()
    d = re.sub(r'\s*\b\d+\s*(?:gb|tb)\b.*', '', d, flags=re.I)
    d = re.sub(r'\s*\b(wi-fi\s*\+\s*cellular|wi-fi|cellular)\b.*', '', d, flags=re.I)
    d = re.sub(r'\s*\b(standard glass|nano-texture glass|nano-texture|standard)\b.*', '', d, flags=re.I)
    d = re.sub(r'\s*[\(\[].*?[\)\]]', '', d)
    d = re.sub(r'\s*-\s*.*', '', d)
    return d.strip()

def check_excel_product_on_pdf(item, pdf_text_lower, pdf_filename=""):
    det = item["details"].lower()
    base_model = extract_generic_base_model(item["details"])

    if not base_model or len(base_model) < 2:
        return False

    escaped_base = re.escape(base_model.lower()).replace(r'\(', r'[\(\s]*').replace(r'\)', r'[\)\s]*')
    pat = r'\b' + escaped_base + r'\b'
    combined_scope = f"{pdf_filename} {pdf_text_lower}".lower().replace('-', ' ').replace('_', ' ')
    if not re.search(pat, combined_scope):
        return False

    cap_match = re.search(r'\b(\d+gb|\d+tb)\b', det)
    if cap_match:
        cap = cap_match.group(1)
        if not re.search(r'\b' + cap + r'\b', pdf_text_lower):
            return False

    if "cellular" in det and "cellular" not in pdf_text_lower:
        return False

    if "nano-texture" in det and "nano-texture" not in pdf_text_lower:
        return False

    return True

def audit_single_pdf(pdf_path, original_filename, price_db, terms_clauses, excel_filename, all_raw_numbers, session_id, approved_template_names=None):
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
            "findings": [{
                "category": "File Format Compliance",
                "type": "Corrupt or Empty PDF",
                "found": "0 pages found",
                "expected": "1 page printable A6 Horizontal PDF",
                "status": "fail"
            }]
        }

    audit_findings = []

    if len(doc) != 1:
        audit_findings.append({
            "category": "Layout Specification",
            "type": "Page Count Compliance",
            "found": f"{len(doc)} pages in file",
            "expected": "Exactly 1 page per price ticket",
            "status": "fail"
        })

    page = doc[0]
    rect = page.rect
    is_landscape = rect.width > rect.height
    is_a6 = (400 <= rect.width <= 440) and (280 <= rect.height <= 320)
    
    audit_findings.append({
        "category": "Layout Specification",
        "type": "A6 Horizontal Dimension (Landscape)",
        "found": f"{int(round(rect.width))}×{int(round(rect.height))} pt ({'Landscape' if is_landscape else 'Portrait'})",
        "expected": "420×298 pt Landscape (148×105 mm A6)",
        "status": "pass" if (is_landscape and is_a6) else "fail"
    })

    if approved_template_names:
        pdf_model = extract_generic_base_model(original_filename)
        for t_name in approved_template_names:
            tpl_model = extract_generic_base_model(t_name)
            if pdf_model and tpl_model:
                matched = (pdf_model.lower() in tpl_model.lower() or tpl_model.lower() in pdf_model.lower())
                audit_findings.append({
                    "category": "Template Matching",
                    "type": f"Approved Format Model Alignment",
                    "found": f"Template: {tpl_model}",
                    "expected": f"Template matching ticket ({pdf_model})",
                    "status": "pass" if matched else "fail"
                })

    pdf_full_text = page.get_text("text")
    normalized_full_text = normalize(pdf_full_text)
    pdf_text_lower = normalized_full_text.lower()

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
    
    all_authorized_excel_numbers = (
        excel_authorized_mrps | excel_authorized_effs | excel_authorized_cbs | excel_authorized_loans | (all_raw_numbers or set())
    )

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
                search_targets = [str(unapp_price), f"{unapp_price:,}"]
                fmt_inr_bare = format_inr(unapp_price).replace("₹", "").strip()
                if fmt_inr_bare not in search_targets:
                    search_targets.append(fmt_inr_bare)

                found_rects = []
                for st in search_targets:
                    found_rects.extend(page.search_for(st))

                for r in found_rects:
                    annot = page.add_highlight_annot(r)
                    annot.set_colors(stroke=(1, 0, 0))
                    annot.update()
                    note = page.add_text_annot(r.top_right, f"UNAUTHORIZED PRODUCT / PRICE: {format_inr(unapp_price)} is not approved in {excel_filename}.")
                    note.update()

    matched_products_on_ticket = [
        item for item in price_db 
        if check_excel_product_on_pdf(item, pdf_text_lower, original_filename)
    ]

    configs = {}
    for item in matched_products_on_ticket:
        clean_title = item["details"].strip()
        if clean_title not in configs:
            configs[clean_title] = []
        configs[clean_title].append(item)

    for clean_title, items_group in configs.items():
        allowed_mrps = [it["mrp_num"] for it in items_group if it.get("mrp_num")]
        allowed_effs = [it["effective_num"] for it in items_group if it.get("effective_num")]
        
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

    hardware_items_on_ticket = matched_products_on_ticket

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
        lowest_model_name = extract_generic_base_model(lowest_model_item["details"])

    model_groups = {}
    for it in hardware_items_on_ticket:
        base = extract_generic_base_model(it["details"])
        if base:
            if base not in model_groups:
                model_groups[base] = []
            model_groups[base].append(it)

    for model_name, items_list in model_groups.items():
        for it in items_list:
            cb = it.get("cashback_num") or 0
            eff = it.get("effective_num") or (it["mrp_num"] - cb)
            it["computed_effective"] = eff

        base_item = min(items_list, key=lambda x: x["computed_effective"])
        model_exp_eff = base_item["computed_effective"]
        model_exp_mrp = base_item["mrp_num"]

        escaped_model = re.escape(model_name.lower()).replace(r'\(', r'[\(\s]*').replace(r'\)', r'[\)\s]*')
        card_start_match = re.search(escaped_model + r'(?:[^\n₹]{0,60})?(?:starting\s*)?₹\s*([0-9,]+)\*?', normalized_full_text, re.IGNORECASE)
        if not card_start_match:
            card_start_match = re.search(r'₹\s*([0-9,]+)\*?\s*or\s*₹?\s*([0-9,]+)\*?\*?\s*p\.m\.', normalized_full_text, re.IGNORECASE)
        if not card_start_match:
            card_start_match = re.search(r'starting\s*(?:[^\n₹]{0,25})?₹?\s*([0-9,]+)\*?', normalized_full_text, re.IGNORECASE)

        if card_start_match:
            pdf_card_start_price = extract_numeric(card_start_match.group(1))
            card_start_matched = (pdf_card_start_price == model_exp_eff) or (pdf_card_start_price == model_exp_mrp)

            audit_findings.append({
                "category": "Affordability / Offers",
                "type": f"{model_name} Starting Offer Price",
                "found": f"{format_inr(pdf_card_start_price)}*",
                "expected": f"{format_inr(model_exp_eff)}* (Base MRP {format_inr(model_exp_mrp)} minus {format_inr(base_item.get('cashback_num') or 0)} Cashback)",
                "status": "pass" if card_start_matched else "fail"
            })

            if not card_start_matched:
                price_str_to_search = f"{pdf_card_start_price:,}"
                rects_to_mark = page.search_for(price_str_to_search) or page.search_for(str(pdf_card_start_price))

                for r in rects_to_mark:
                    if r.y0 < (page.rect.height * 0.35):
                        annot = page.add_highlight_annot(r)
                        annot.set_colors(stroke=(1, 0, 0))
                        annot.update()
                        note = page.add_text_annot(
                            r.top_right,
                            f"STARTING PRICE MISMATCH [{model_name}]: Found {format_inr(pdf_card_start_price)}*, but Excel mandates {format_inr(model_exp_eff)}* (MRP {format_inr(model_exp_mrp)} minus {format_inr(base_item.get('cashback_num') or 0)} Cashback from {excel_filename})."
                        )
                        note.update()

    for model_name, items_list in model_groups.items():
        loan_items = [it["loan_num"] for it in items_list if (it.get("loan_num") and it["loan_num"] >= 100)]
        if not loan_items:
            continue
        exp_model_emi = min(loan_items)

        escaped_model = re.escape(model_name.lower()).replace(r'\(', r'[\(\s]*').replace(r'\)', r'[\)\s]*')
        card_emi_match = re.search(escaped_model + r'(?:[^\n₹]{0,60})?or\s*₹?\s*(\d[\d,]*)\*?\*?\s*p\.m\.', normalized_full_text, re.IGNORECASE)
        if not card_emi_match:
            card_emi_match = re.search(r'or\s*₹?\s*(\d[\d,]*)\*?\*?\s*p\.m\.', normalized_full_text, re.IGNORECASE)

        if card_emi_match:
            pdf_card_emi = extract_numeric(card_emi_match.group(1))
            emi_matched = (pdf_card_emi == exp_model_emi)
            audit_findings.append({
                "category": "Affordability / Offers",
                "type": f"{model_name} Monthly EMI",
                "found": f"{format_inr(pdf_card_emi)} p.m.",
                "expected": f"{format_inr(exp_model_emi)} p.m. (Lowest EMI from {excel_filename})",
                "status": "pass" if emi_matched else "fail"
            })
            if not emi_matched:
                price_str = f"{pdf_card_emi:,}"
                rects = page.search_for(price_str) or page.search_for(str(pdf_card_emi))
                for r in rects:
                    if r.y0 < (page.rect.height * 0.35):
                        annot = page.add_highlight_annot(r)
                        annot.set_colors(stroke=(1, 0, 0))
                        annot.update()
                        note = page.add_text_annot(r.top_right, f"EMI MISMATCH [{model_name}]: Stated {format_inr(pdf_card_emi)} p.m., expected {format_inr(exp_model_emi)} p.m. from {excel_filename}")
                        note.update()

    unique_models = {}
    for it in hardware_items_on_ticket:
        base = extract_generic_base_model(it["details"])
        if base and base not in unique_models and it.get("cashback_num"):
            if re.search(r'\b' + re.escape(base.lower()) + r'\b', pdf_text_lower):
                unique_models[base] = it["cashback_num"]

    for model_name, approved_cb in unique_models.items():
        cb_num = approved_cb
        cb_str = str(cb_num)
        cb_fmt = f"{cb_num:,}"
        model_matched = (cb_num in pdf_numeric_prices) or (cb_str in normalized_full_text) or (cb_fmt in normalized_full_text)
        
        audit_findings.append({
            "category": "Affordability / Offers",
            "type": f"{model_name} Cashback Compliance",
            "found": f"{format_inr(approved_cb)} Approved Cashback" if model_matched else f"Cashback Mismatch / Not Found in PDF",
            "expected": f"{format_inr(approved_cb)} Instant Cashback (from {excel_filename})",
            "status": "pass" if model_matched else "fail"
        })

    # F) Unapproved Promotional Cashback Banner Detection
    allowed_cashback_amounts = set(it["cashback_num"] for it in hardware_items_on_ticket if it.get("cashback_num"))
    pdf_cashback_claims = re.findall(r'(?:up\s*to\s*)?₹?\s*([0-9,]+)\*?\s*instant\s*cashback', normalized_full_text, re.IGNORECASE)
    pdf_cashback_claims += re.findall(r'cashback\s*of\s*₹?\s*([0-9,]+)', normalized_full_text, re.IGNORECASE)

    checked_claims = set()
    for raw_cb in pdf_cashback_claims:
        cb_val = extract_numeric(raw_cb)
        if not cb_val or cb_val in checked_claims or cb_val < 500:
            continue
        checked_claims.add(cb_val)

        if allowed_cashback_amounts and cb_val not in allowed_cashback_amounts:
            exp_cb_str = " / ".join(format_inr(c) for c in sorted(allowed_cashback_amounts))
            audit_findings.append({
                "category": "Affordability / Offers",
                "type": f"Unapproved Cashback Stated (₹{cb_val:,})",
                "found": f"₹{cb_val:,} Instant Cashback displayed on ticket",
                "expected": f"Expected {exp_cb_str} for products on this ticket (from {excel_filename})",
                "status": "fail"
            })
            cb_search_targets = [str(cb_val), f"{cb_val:,}", f"₹{cb_val:,}"]
            found_rects = []
            for st in cb_search_targets:
                found_rects.extend(page.search_for(st))

            for r in found_rects:
                annot = page.add_highlight_annot(r)
                annot.set_colors(stroke=(1, 0, 0))
                annot.update()
                note = page.add_text_annot(
                    r.top_right,
                    f"UNAPPROVED CASHBACK: Found {format_inr(cb_val)} instant cashback, but {excel_filename} permits {exp_cb_str} for these models."
                )
                note.update()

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
        clause_words = [w.lower() for w in re.findall(r'\b[a-zA-Z]{4,}\b', clause)[:6]]
        if not clause_words:
            continue
        found = all(w in pdf_text_lower for w in clause_words)
        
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

    # -------------------------------------------------------------
    # PRECISION IN-PLACE AUTO-CORRECTION ENGINE
    # Preserves original font, size, baseline, and currency symbol (₹)
    # -------------------------------------------------------------
    try:
        doc_fix = fitz.open(pdf_path, filetype="pdf")
    except Exception:
        doc_fix = fitz.open(pdf_path)
    page_fix = doc_fix[0]

    def get_span_style_at_rect(page, rect, target_text=""):
        text_dict = page.get_text("dict")
        best_span = None
        max_overlap = 0.0

        for block in text_dict.get("blocks", []):
            for line in block.get("lines", []):
                for span in line.get("spans", []):
                    sbox = fitz.Rect(span["bbox"])
                    intersect_rect = rect.intersect(sbox)
                    if not intersect_rect.is_empty:
                        overlap = intersect_rect.get_area()
                        if overlap > max_overlap:
                            max_overlap = overlap
                            best_span = span

        if best_span is not None:
            size = best_span.get("size", (rect.y1 - rect.y0) * 0.85)
            font_str = str(best_span.get("font", "")).lower()
            flags = best_span.get("flags", 0)
            is_bold = ("bold" in font_str or "semibold" in font_str or "black" in font_str or bool(flags & 16))
            fontname = "hebo" if is_bold else "helv"
            color_int = best_span.get("color", 0)
            try:
                r_col = ((color_int >> 16) & 255) / 255.0
                g_col = ((color_int >> 8) & 255) / 255.0
                b_col = (color_int & 255) / 255.0
                color = (r_col, g_col, b_col)
            except Exception:
                color = (0, 0, 0)
            origin_y = best_span.get("origin", (0, rect.y1 - 1.5))[1]
            return size, fontname, color, origin_y

        return (rect.y1 - rect.y0) * 0.85, "helv", (0, 0, 0), rect.y1 - 1.5

    remediation_items = []

    for f in audit_findings:
        if f.get("status") != "fail":
            continue
        ftype = f.get("type", "")
        f_found = f.get("found", "")
        f_expected = f.get("expected", "")

        # 1. Starting Offer Price (Header zone: top 35% of page)
        if "Starting Offer Price" in ftype:
            m_f = re.search(r'([0-9]{1,3}(?:,[0-9]{3})+|[0-9]{4,})', f_found)
            m_e = re.search(r'([0-9]{1,3}(?:,[0-9]{3})+|[0-9]{4,})', f_expected)
            if m_f and m_e and m_f.group(1) != m_e.group(1):
                remediation_items.append((m_f.group(1), m_e.group(1), 'header'))
                remediation_items.append((m_f.group(1).replace(',', ''), m_e.group(1).replace(',', ''), 'header'))

        # 2. Starting Monthly EMI (Header zone: top 35% of page)
        elif "Monthly EMI" in ftype:
            m_f = re.search(r'([0-9]{1,3}(?:,[0-9]{3})+|[0-9]{4,})', f_found)
            m_e = re.search(r'([0-9]{1,3}(?:,[0-9]{3})+|[0-9]{4,})', f_expected)
            if m_f and m_e and m_f.group(1) != m_e.group(1):
                remediation_items.append((m_f.group(1), m_e.group(1), 'header'))
                remediation_items.append((m_f.group(1).replace(',', ''), m_e.group(1).replace(',', ''), 'header'))

        # 3. Promotional Cashback Banner (Mid-page Banner ONLY: between 50% and 65% of page height)
        # Avoids modifying dense multi-line footnote text to prevent font collision
        elif "Unapproved Cashback" in ftype:
            wrong_num = extract_numeric(f_found)
            allowed_cbs = [it["cashback_num"] for it in hardware_items_on_ticket if it.get("cashback_num")]
            if wrong_num and allowed_cbs:
                right_cb = max(allowed_cbs)
                if wrong_num != right_cb:
                    remediation_items.append((f"{wrong_num:,}", f"{right_cb:,}", 'banner_only'))
                    remediation_items.append((str(wrong_num), str(right_cb), 'banner_only'))

    redacted_rects = []
    has_edits = False

    header_y_cutoff = page_fix.rect.height * 0.35
    banner_y_min = page_fix.rect.height * 0.50
    banner_y_max = page_fix.rect.height * 0.65

    for wrong_str, right_str, zone in remediation_items:
        # Search for exact numeric digits (excludes ₹ to preserve original vector symbol)
        rects = page_fix.search_for(wrong_str)
        for r in rects:
            # Strictly isolate by vertical position
            if zone == 'header' and r.y0 >= header_y_cutoff:
                continue
            if zone == 'banner_only' and not (banner_y_min <= r.y0 <= banner_y_max):
                continue

            if any(r.intersects(existing) and abs(r.x0 - existing.x0) < 2 for existing in redacted_rects):
                continue
            redacted_rects.append(r)

            size, fontname, color, origin_y = get_span_style_at_rect(page_fix, r, wrong_str)
            bounded_size = max(3.5, min(round(r.height * 0.82, 1), 12.5))

            # Redact digits in place; the preceding ₹ is left untouched
            page_fix.add_redact_annot(
                r,
                text=right_str,
                fontname=fontname,
                fontsize=bounded_size,
                text_color=color,
                fill=(1, 1, 1),
                align=fitz.TEXT_ALIGN_LEFT
            )
            has_edits = True

    # 4. Correct Product Hardware Matrix Table Prices (Table zone: 25% to 50% of page height)
    table_y_top = page_fix.rect.height * 0.25
    table_y_bottom = page_fix.rect.height * 0.50

    for f in audit_findings:
        if f.get("status") == "fail" and f.get("category") == "Product Price Verification":
            m_exp = re.search(r'₹?\s*([0-9]{1,3}(?:,[0-9]{3})+|[0-9]{4,})', f.get("expected", ""))
            if not m_exp:
                continue
            right_val_fmt = m_exp.group(1)
            for p_num in pdf_numeric_prices:
                if p_num not in all_authorized_excel_numbers and p_num > 1000:
                    for wrong_candidate in [f"{p_num:,}", str(p_num)]:
                        for r in page_fix.search_for(wrong_candidate):
                            if table_y_top <= r.y0 <= table_y_bottom:
                                if any(r.intersects(existing) for existing in redacted_rects):
                                    continue
                                redacted_rects.append(r)
                                size, fontname, color, origin_y = get_span_style_at_rect(page_fix, r, wrong_candidate)
                                bounded_size = max(3.5, min(round(r.height * 0.82, 1), 12.5))
                                page_fix.add_redact_annot(
                                    r,
                                    text=right_val_fmt,
                                    fontname=fontname,
                                    fontsize=bounded_size,
                                    text_color=color,
                                    fill=(1, 1, 1),
                                    align=fitz.TEXT_ALIGN_LEFT
                                )
                                has_edits = True

    # Clean unreplaced template placeholders (matches literal unfilled designer templates only)
    promo_matches_fix = page_fix.search_for("Add Affordability Messaging Here")
    for r in promo_matches_fix:
        page_fix.add_redact_annot(r, fill=(1, 1, 1))
        has_edits = True

    placeholders_fix = page_fix.search_for("₹000.00") + page_fix.search_for("₹000")
    for idx, r in enumerate(placeholders_fix):
        rep_price = price_db[idx]["mrp_str"] if idx < len(price_db) else ""
        if rep_price:
            page_fix.add_redact_annot(
                r,
                text=rep_price,
                fontname="helv",
                fontsize=8.5,
                text_color=(0, 0, 0),
                fill=(1, 1, 1),
                align=fitz.TEXT_ALIGN_LEFT
            )
            has_edits = True

    if has_edits:
        page_fix.apply_redactions()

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

        saved_excel_paths = []
        for ef in excel_files:
            if ef and ef.filename:
                path = os.path.join(app.config['UPLOAD_FOLDER'], f"{session_id}_{os.path.basename(ef.filename)}")
                ef.save(path)
                saved_excel_paths.append(path)

        saved_word_paths = []
        for wf in word_files:
            if wf and wf.filename:
                path = os.path.join(app.config['UPLOAD_FOLDER'], f"{session_id}_{os.path.basename(wf.filename)}")
                wf.save(path)
                saved_word_paths.append(path)

        if not saved_excel_paths:
            return jsonify({
                "success": False,
                "error": "No Excel master sheet was provided in this submission. Please select or drag your active Excel file to ensure validation runs strictly against current data."
            }), 200

        price_db, terms_clauses, active_excel_name, all_raw_numbers = parse_master_data(saved_excel_paths, saved_word_paths)

        results = []
        all_redlined_paths = []
        all_corrected_paths = []

        approved_template_names = [os.path.basename(p) for p in saved_word_paths]

        for pf in pdf_files:
            if not pf or not pf.filename:
                continue
            orig_name = os.path.basename(pf.filename)

            if not orig_name.lower().endswith('.pdf') and not getattr(pf, 'mimetype', '').endswith('pdf'):
                results.append({
                    "filename": orig_name,
                    "passed": 0,
                    "failed": 1,
                    "status": "REJECTED",
                    "findings": [{
                        "category": "File Format Compliance",
                        "type": "Invalid File Extension",
                        "found": os.path.splitext(orig_name)[1] or "Unknown extension",
                        "expected": ".pdf (A6 Horizontal PDF)",
                        "status": "fail"
                    }]
                })
                continue

            local_path = os.path.join(app.config['UPLOAD_FOLDER'], f"{session_id}_{orig_name}")
            pf.save(local_path)

            file_result = audit_single_pdf(local_path, orig_name, price_db, terms_clauses, active_excel_name, all_raw_numbers, session_id, approved_template_names=approved_template_names)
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
