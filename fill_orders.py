import re
from dataclasses import dataclass
from typing import List, Dict, Tuple, Optional
import openpyxl


TEMPLATE_PATH = "New Copy.xlsx"          #Template File
OUTPUT_PATH   = "New Copy_filled.xlsx"   #Out File

#Full order
ORDER_TEXT = r"""

"""


# ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
# Pricing rules (editable)
#--------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
PRICE_MAP_EXACT: Dict[str, float] = {
    "芋泥雪域小贝": 13,
    "巧克力蛋糕卷": 20,
    "抹茶蛋糕卷": 20,
    "草莓蛋糕卷": 20,
    "水果蛋糕卷": 20,
    "伯爵红茶蛋糕卷": 20,
    "香葱肉松卷": 20,
    "芒果毛巾卷": 12,
    "草莓毛巾卷": 12,
    "抹茶毛巾卷": 12,
    "芋泥毛巾卷": 12,
    "奥利奥毛巾卷": 12,
    "榴莲毛巾卷": 13,
    "4寸岩烧": 15,
    "6寸岩烧": 30,
    "豆乳盒子大": 10,
    "豆乳盒子小": 6,
    "芋泥盒子大": 10,
    "芋泥盒子小": 6,
    "奥利奥蛋糕盒子大": 10,
    "奥利奥蛋糕盒子小": 6,
    "榴莲雪媚娘": 13,
    "豆乳夹心雪媚娘": 12,
    "芋泥夹心雪媚娘": 12,
    "水果雪媚娘": 12,
    "奥利奥雪媚娘": 12,
    "椰奶冻": 10,
    "芋泥麻薯": 11,
}

# Keywords to detect start of order
ITEM_KEYWORDS = [
    "草莓蛋糕", "芒果蛋糕",
    "豆乳盒子", "芋泥盒子", "奥利奥蛋糕盒子",
    "肉松小贝", "芋泥夹心肉松小贝", "芋泥雪域小贝",
    "雪媚娘",
    "蛋糕卷", "毛巾卷",
    "岩烧", "蛋挞", "芋泥麻薯", "椰奶冻",
    "Cake", "蛋糕",
]

#Keywords for Pickup
PICKUP_LOCATIONS = ["Darien", "NC", "Milford"] 
PICKUP_SUFFIXES = ["取", "取货", "自取"]          


def build_pickup_re(locations: list[str], suffixes: list[str]) -> re.Pattern:
    locs = sorted([x.strip() for x in locations if x.strip()], key=len, reverse=True)
    sufs = [x.strip() for x in suffixes if x.strip()]

    loc_group = "|".join(re.escape(x) for x in locs)
    suf_group = "|".join(re.escape(x) for x in sufs) if sufs else ""

    # Avoid \b. Instead: don't allow letters/digits right next to the location.
    # This will still match Darien取 where 取 is a Chinese char.
    if suf_group:
        pattern = rf"(?i)(?<![A-Za-z0-9])({loc_group})(?:\s*(?:{suf_group}))?(?![A-Za-z0-9])"
    else:
        pattern = rf"(?i)(?<![A-Za-z0-9])({loc_group})(?![A-Za-z0-9])"

    return re.compile(pattern)

PICKUP_RE = build_pickup_re(PICKUP_LOCATIONS, PICKUP_SUFFIXES)



# Catch some exceptions
ITEM_START_REGEX = re.compile(r"(\d+\s*寸\s*(?:蛋糕|Cake|岩烧))", re.IGNORECASE)

def split_name_and_items(rest_no_pickup: str) -> tuple[str, str]:
    """
    Returns (name_part, items_part) by finding the earliest occurrence of an item keyword/regex.
    If no items detected, items_part will be "".
    """
    s = rest_no_pickup.strip()
    best_idx = None

    # 1) regex-based detection (e.g., "6寸蛋糕", "8寸Cake")
    m = ITEM_START_REGEX.search(s)
    if m:
        best_idx = m.start()

    # 2) keyword detection
    for kw in ITEM_KEYWORDS:
        idx = s.find(kw)
        if idx != -1:
            if best_idx is None or idx < best_idx:
                best_idx = idx

    if best_idx is None:
        return s, ""

    name_part = s[:best_idx].strip()
    items_part = s[best_idx:].strip()
    return name_part, items_part


def price_for_item(item_name: str) -> Optional[float]:
    """
    Best-effort pricing. Returns None if unknown.
    """
    name = item_name.strip()

    m = re.search(r"(草莓|芒果)蛋糕(大盒|小盒)", name)
    if m:
        size = m.group(2)
        return 10.0 if size == "大盒" else 6.0

    name = name.replace("$", "").replace("（私聊）", "").strip()

    # Direct hit
    if name in PRICE_MAP_EXACT:
        return float(PRICE_MAP_EXACT[name])

    return None


#--------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
# Parsing orders
#--------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
@dataclass
class LineItem:
    name: str
    qty: int

@dataclass
class Order:
    number: int
    customer: str
    pickup: str
    phone: str
    items: List[LineItem]

def parse_qty(token: str) -> Tuple[str, int]:
    """
    Parses item strings like:
      芋泥雪域小贝*2
      豆乳盒子大x1
      4寸岩烧2
      抹茶蛋糕卷3
      芒果毛巾卷2
    Returns (clean_name, qty).
    """
    s = token.strip()

    # separators like "*2", "x1"
    m = re.search(r"^(.*?)(?:\*|x|X)(\d+)\s*$", s)
    if m:
        return m.group(1).strip(), int(m.group(2))

    # trailing digits: "4寸岩烧2"
    m = re.search(r"^(.*?)(\d+)\s*$", s)
    if m and len(m.group(2)) <= 3:
        # avoid eating "6寸" as qty: require some non-digit before final digits
        base = m.group(1).strip()
        qty = int(m.group(2))
        if base:  # must have a base name
            return base, qty

    return s, 1

def parse_orders(text: str) -> List[Order]:
    orders: List[Order] = []
    # Match lines like: "2. Nancy Lu ... "
    for line in text.splitlines():
        line = line.strip()
        m = re.match(r"^(\d+)\.\s*(.+)$", line)
        if not m:
            continue

        num = int(m.group(1))
        rest = m.group(2).strip()
        
        parts = re.split(r"[，,]\s*", rest)

        # Start orders from 2
        if num < 2:
            continue

        # Pickup heuristics (Looks for Darien, etc)
        pickup = ""
        phone = ""

        # Extract pickup from tail chunks if they contain 取 or look like a place
        # Extract pickup from the "tail" chunks (after commas), else search anywhere
        pickup = ""
        pm = PICKUP_RE.search(rest)
        if pm:
            pickup = pm.group(0).strip()          # e.g. "Darien取" or "Darien 取"
            rest_no_pickup = PICKUP_RE.sub("", rest).strip()
        else:
            rest_no_pickup = rest

        # Split name and items by detecting item start
        name_part, items_part = split_name_and_items(rest_no_pickup)

        head = name_part        # customer name
        items_area = items_part # items only


        # Split items by common separators: ， , + / 、
        raw_items = re.split(r"[，,+/、]\s*", items_area)
        raw_items = [x.strip() for x in raw_items if x.strip()]

        items: List[LineItem] = []
        for tok in raw_items:
            name, qty = parse_qty(tok)
            # ignore obvious non-item fragments
            if name in {"取"}:
                continue
            if name:
                items.append(LineItem(name=name, qty=qty))

        orders.append(Order(
            number=num,
            customer=head,
            pickup=pickup,
            phone=phone,
            items=items
        ))

    return orders


# -------------------------
# Excel box mapping + fill
# -------------------------
def find_order_boxes(ws) -> Dict[int, Dict[str, int]]:
    """
    Finds each box by locating cells containing "Order Form\n#<n>".
    Returns mapping:
      order_number -> {
        "anchor_row": r,
        "anchor_col": c,
        "name_col": c,
        "item_col": item_col,
        "price_col": price_col,
        "total_row": total_row
      }
    """
    boxes = {}
    pattern = re.compile(r"Order Form\s*#\s*(\d+)", re.IGNORECASE)

    for row in range(1, ws.max_row + 1):
        for col in range(1, ws.max_column + 1):
            v = ws.cell(row, col).value
            if not isinstance(v, str):
                continue
            m = pattern.search(v)
            if not m:
                continue

            order_num = int(m.group(1))
            anchor_row, anchor_col = row, col

            # Determine left vs right by anchor column
            # In your template:
            # left anchor starts at A (col 1), right anchor starts at G (col 7)
            if anchor_col <= 3:  # left box
                name_col = 1  # A
                item_col = 4  # D
                price_col = 5 # E
                total_label_col = 4  # D
            else:               # right box
                name_col = 7  # G
                item_col = 10 # J
                price_col = 11# K
                total_label_col = 10 # J

            # Find the "名字：" row for this box (within next 10 rows in name_col)
            name_row = None
            for rr in range(anchor_row, min(anchor_row + 15, ws.max_row + 1)):
                vv = ws.cell(rr, name_col).value
                if isinstance(vv, str) and "名字" in vv:
                    name_row = rr
                    break

            # Find the "Total:" row (within next 20 rows in total_label_col)
            total_row = None
            for rr in range(anchor_row, min(anchor_row + 25, ws.max_row + 1)):
                vv = ws.cell(rr, total_label_col).value
                if isinstance(vv, str) and "Total" in vv:
                    total_row = rr
                    break

            if name_row is None or total_row is None:
                continue

            boxes[order_num] = {
                "anchor_row": anchor_row,
                "anchor_col": anchor_col,
                "name_row": name_row,
                "name_col": name_col,
                "item_col": item_col,
                "price_col": price_col,
                "total_row": total_row,
            }

    return boxes

def write_order_into_box(ws, box: Dict[str, int], order: Order) -> None:
    name_row = box["name_row"]
    name_col = box["name_col"]
    item_col = box["item_col"]
    price_col = box["price_col"]
    total_row = box["total_row"]

    # Fill name cell (merged in your template, so write into the top-left cell)
    ws.cell(name_row, name_col).value = f"名字： {order.customer}"

    # Fill address+payment row (usually next row)
    ws.cell(name_row + 1, name_col).value = f"地止+付款： {order.pickup}".strip()

    # Phone row is sometimes present (often name_row+2 contains 电话号码)
    phone_cell_val = ws.cell(name_row + 2, name_col).value
    if isinstance(phone_cell_val, str) and "电话" in phone_cell_val:
        ws.cell(name_row + 2, name_col).value = f"电话号码： {order.phone}".strip()

    # Determine available item rows: from anchor_row+1 up to (name_row-1)
    start_row = box["anchor_row"] + 1
    end_row = name_row - 1
    capacity = max(0, end_row - start_row + 1)

    # Clear old contents in item area
    for rr in range(start_row, end_row + 1):
        ws.cell(rr, item_col).value = None
        ws.cell(rr, price_col).value = None

    # Write items
    total = 0.0
    for i, li in enumerate(order.items[:capacity]):
        rr = start_row + i
        display_name = f"{li.name} x{li.qty}" if li.qty != 1 else li.name
        ws.cell(rr, item_col).value = display_name

        p = price_for_item(li.name)
        if p is not None:
            line_total = p * li.qty
            ws.cell(rr, price_col).value = line_total
            total += line_total
        else:
            ws.cell(rr, price_col).value = ""  # unknown price

    # Write total (only if we computed any priced items)
    # Total label is already in total_row; value goes in the price column of that row.
    if total > 0:
        ws.cell(total_row, price_col).value = total


def main():
    wb = openpyxl.load_workbook(TEMPLATE_PATH)
    ws = wb.active

    boxes = find_order_boxes(ws)
    orders = parse_orders(ORDER_TEXT)

    missing = []
    for o in orders:
        if o.number not in boxes:
            missing.append(o.number)
            continue
        write_order_into_box(ws, boxes[o.number], o)

    wb.save(OUTPUT_PATH)

    if missing:
        print("Could not find boxes for order numbers:", missing)
    print("Done. Saved:", OUTPUT_PATH)


if __name__ == "__main__":
    main()
