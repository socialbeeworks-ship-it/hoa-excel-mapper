import openpyxl
from openpyxl import Workbook
import re


def read_headers(filepath):
    wb = openpyxl.load_workbook(filepath)
    ws = wb.active
    for i, row in enumerate(ws.iter_rows(min_row=1, max_row=10, values_only=True)):
        non_empty = [c for c in row if c]
        if len(non_empty) >= 3:
            return [str(c).strip() if c else "" for c in row], i
    return [], 0


def read_all_rows(filepath, header_row_index):
    wb = openpyxl.load_workbook(filepath)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    headers = [str(c).strip() if c else "" for c in rows[header_row_index]]
    return headers, rows[header_row_index + 1:]


def read_two_column_excel(filepath):
    wb = openpyxl.load_workbook(filepath)
    ws = wb.active
    result = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] is not None and row[1] is not None:
            unit = str(row[0]).strip().split(".")[0]
            result[unit] = row[1]
    return result


def detect_col_type(col_name):
    c = col_name.lower()
    if "unit" in c and "name" in c and "mailing" not in c:   return "unit_name"
    if "unit" in c and "address" in c and "mailing" not in c and not c.endswith("2"): return "unit_address"
    if "unit" in c and "city" in c:                            return "unit_city"
    if "unit" in c and "state" in c:                           return "unit_state"
    if ("unit" in c or "") and ("postal" in c or "zip" in c) and "mailing" not in c: return "unit_zip"
    if "first" in c and "name" in c:                           return "first_name"
    if "last" in c and "name" in c:                            return "last_name"
    if "company" in c:                                         return "company"
    if "phone" in c or ("mobile" in c and "mailing" not in c): return "phone"
    if "email" in c:                                           return "email"
    if "mailing" in c and "address" in c:                      return "mailing_address"
    if "mailing" in c and "city" in c:                         return "mailing_city"
    if "mailing" in c and "state" in c:                        return "mailing_state"
    if "mailing" in c and ("postal" in c or "zip" in c):       return "mailing_zip"
    if "lockbox" in c:                                         return "lockbox"
    if "ownership" in c or "percentage" in c or c.strip() == "%": return "ownership_pct"
    if "charge" in c or "recurring" in c or "amount" in c:    return "recurring_charge"
    return "generic"


def _split_name(raw, fmt):
    if not raw:
        return "", ""
    s = str(raw).strip()
    if fmt == "last_first" and "," in s:
        parts = s.split(",", 1)
        return parts[1].strip(), parts[0].strip()   # first, last
    parts = s.split(" ", 1)
    return parts[0].strip(), (parts[1].strip() if len(parts) > 1 else "")


def _split_emails(raw):
    if not raw:
        return "", ""
    parts = str(raw).split(";")
    return parts[0].strip(), (parts[1].strip() if len(parts) > 1 else "")


def transform(config, source_path, output_path):
    """
    config keys:
      header_row          int
      template_headers    [str]           ordered list of output column names
      column_map          {template_col: role_str}   role for each output column
      generic_map         {template_col: source_col} for "generic" role columns
      owner1_col          str
      owner2_col          str or None
      address_col         str
      unit_col            str
      phone_col           str
      email_col           str
      name_format         "last_first" | "first_last"
      split_email         bool
      multi_owner         bool
      association_streets [str]
      association_city    str (auto-detected)
      association_state   str
      association_zip     str
      unit_address_overrides {unit: address}
      ownership_pct       {unit: value}
      common_charge       {unit: value}
    """
    headers, data = read_all_rows(source_path, config["header_row"])
    col = {h: i for i, h in enumerate(headers)}

    def gv(row, col_name):
        if not col_name:
            return ""
        idx = col.get(col_name, -1)
        if idx == -1 or idx >= len(row) or row[idx] is None:
            return ""
        return str(row[idx]).strip()

    template_headers = config["template_headers"]
    column_map       = config.get("column_map", {})
    generic_map      = config.get("generic_map", {})

    owner1_col  = config.get("owner1_col", "")
    owner2_col  = config.get("owner2_col", "")
    address_col = config.get("address_col", "")
    unit_col    = config.get("unit_col", "")
    phone_col   = config.get("phone_col", "")
    email_col   = config.get("email_col", "")
    name_fmt    = config.get("name_format", "last_first")
    split_email = config.get("split_email", False)
    multi_owner = config.get("multi_owner", False)

    streets   = [s.lower() for s in (config.get("association_streets") or [])]
    overrides = config.get("unit_address_overrides") or {}
    own_pct   = config.get("ownership_pct") or {}
    charges   = config.get("common_charge") or {}

    # Auto-detect mobile columns
    mob_cols = sorted([h for h in headers if "mobile" in h.lower() or "cell" in h.lower()])
    mobile1  = mob_cols[0] if len(mob_cols) > 0 else None
    mobile2  = mob_cols[1] if len(mob_cols) > 1 else None

    # Auto-detect association city/state/zip from first on-site row
    assoc_city  = config.get("association_city", "")
    assoc_state = config.get("association_state", "")
    assoc_zip   = config.get("association_zip", "")

    city_col  = next((gk for gk, role in column_map.items() if role == "unit_city"), None)
    state_col = next((gk for gk, role in column_map.items() if role == "unit_state"), None)
    zip_col   = next((gk for gk, role in column_map.items() if role == "unit_zip"), None)

    # Map template col name back to source col for city/state/zip
    city_src  = generic_map.get(city_col,  "")  if city_col  else ""
    state_src = generic_map.get(state_col, "")  if state_col else ""
    zip_src   = generic_map.get(zip_col,   "")  if zip_col   else ""

    if not assoc_city and not assoc_state:
        for row in data:
            addr = gv(row, address_col).lower()
            if streets and any(s in addr for s in streets):
                assoc_city  = gv(row, city_src)  or assoc_city
                assoc_state = gv(row, state_src) or assoc_state
                assoc_zip   = gv(row, zip_src)   or assoc_zip
                break

    wb_out = Workbook()
    ws_out = wb_out.active
    ws_out.title = "Sheet1"
    ws_out.append(template_headers)

    for row in data:
        if not any(row):
            continue

        unit_str   = gv(row, unit_col).split(".")[0]
        owner_addr = gv(row, address_col)

        # Unit association address
        if unit_str in overrides:
            unit_addr = overrides[unit_str]
        elif streets and any(s in owner_addr.lower() for s in streets):
            unit_addr = owner_addr
        else:
            unit_addr = owner_addr

        unit_name_str = re.sub(r'\s+[Uu]nit\s+\S+\s*$', '', unit_addr).strip()
        unit_name_str = f"{unit_name_str} - Unit {unit_str}" if unit_str else unit_name_str

        # Mailing — only flag as off-site if address is a real address AND doesn't match streets
        addr_is_real = len(owner_addr) >= 6 and not owner_addr.replace(" ","").replace(".","").isdigit()
        off_site = streets and addr_is_real and not any(s in owner_addr.lower() for s in streets) and owner_addr != unit_addr
        mail_addr  = owner_addr            if off_site else ""
        mail_city  = gv(row, city_src)    if off_site else ""
        mail_state = gv(row, state_src)   if off_site else ""
        mail_zip   = gv(row, zip_src)     if off_site else ""

        # Phones
        home_ph = gv(row, phone_col)
        mob1    = gv(row, mobile1) if mobile1 else ""
        mob2    = gv(row, mobile2) if mobile2 else ""
        phone1  = mob1 or home_ph
        phone2  = mob2 or home_ph

        # Emails
        email_raw = gv(row, email_col)
        if split_email:
            email1, email2 = _split_emails(email_raw)
        else:
            email1 = email2 = email_raw

        # Names
        o1_raw = gv(row, owner1_col)
        o2_raw = gv(row, owner2_col) if owner2_col else ""
        first1, last1 = _split_name(o1_raw, name_fmt)
        first2, last2 = _split_name(o2_raw, name_fmt)

        # Charges (primary owner only)
        pct    = own_pct.get(unit_str, "")
        charge = charges.get(unit_str, "")
        if charge:
            try:
                charge = f"${float(str(charge).replace('$','').replace(',','')):,.2f}"
            except ValueError:
                pass

        def build_row(first, last, phone, email, is_primary):
            out = []
            for tc in template_headers:
                role = column_map.get(tc, "skip")
                if   role == "unit_name":       out.append(unit_name_str)
                elif role == "unit_address":     out.append(unit_addr)
                elif role == "unit_city":        out.append(assoc_city)
                elif role == "unit_state":       out.append(assoc_state)
                elif role == "unit_zip":         out.append(assoc_zip)
                elif role == "first_name":       out.append(first)
                elif role == "last_name":        out.append(last)
                elif role == "phone":            out.append(phone)
                elif role == "email":            out.append(email)
                elif role == "mailing_address":  out.append(mail_addr)
                elif role == "mailing_city":     out.append(mail_city)
                elif role == "mailing_state":    out.append(mail_state)
                elif role == "mailing_zip":      out.append(mail_zip)
                elif role == "ownership_pct":    out.append(pct    if is_primary else "")
                elif role == "recurring_charge": out.append(charge if is_primary else "")
                elif role == "generic":
                    src = generic_map.get(tc, "")
                    out.append(gv(row, src))
                else:
                    out.append("")   # skip / lockbox / company / etc.
            return out

        if o1_raw:
            ws_out.append(build_row(first1, last1, phone1, email1, is_primary=True))
        if multi_owner and o2_raw:
            ws_out.append(build_row(first2, last2, phone2, email2, is_primary=False))

    wb_out.save(output_path)
    return output_path
