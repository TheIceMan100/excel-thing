# Material-to-work-center lookup used when importing demand workbooks.
import re

WORK_CENTER_MAP = {
    "RACETRACK-4PCF": ["1303896001","1371686001","1387316001","W1181776001","W442B7701","W442H3601","W442H3901","0920260200","0920260300","0920260900","1027352001","1508291001","1557013001","20227601","20230901","20230902","20230903","20374401","20374701","20529901","205299011","22353301","23612901","442E1701","465D3801","4920300600","880542801","880548201","881546604","881546605","893846205","893846207","893846505","897343401","897346293","CURV2-1616-F-FM","CURV2-1618-F-FM","CURV2-1816-F-FM","CURV2-1818-F-FM","CURV2-2016-F-FM","CURV2-2018-F-FM","W1026314001","W21652201","W880548202","W881546600","W881546601","W893841601","W893846504","W893849004","W900746200"],
    "A20": ["000541","000551","246856011","246856021","W1058479001","W1058501001","W1058501002","W24685601","W24685602","W24686201","W24686202"],
    # Add your remaining work centers here...
}

def build_reverse_map():
    mapping = {}
    for wc, materials in WORK_CENTER_MAP.items():
        for m in materials:
            mapping[m] = wc
    return mapping

MATERIAL_TO_WORK_CENTER = build_reverse_map()

def get_work_center_for_material(material_number):
    return MATERIAL_TO_WORK_CENTER.get(material_number, "Unknown")


def normalize_fg_number(value):
    if value is None:
        return None
    text = str(value).strip()
    if not re.fullmatch(r"\d+", text):
        return None
    return re.sub(r"^0+", "", text) or "0"


def wip_numeric_prefix(item_number):
    text = str(item_number).strip()
    if not text.upper().startswith("W"):
        return None
    match = re.match(r"^W(\d+)", text)
    if not match:
        return None
    return re.sub(r"^0+", "", match.group(1)) or "0"


def build_wip_prefix_index(item_numbers):
    index = {}
    for item_number in item_numbers:
        prefix = wip_numeric_prefix(item_number)
        if prefix is None:
            continue
        item = str(item_number).strip()
        # Index by every non-empty prefix of the numeric base (e.g. W1066485001 indexes under 1..1066485001)
        for i in range(1, len(prefix) + 1):
            key = prefix[:i]
            if key not in index:
                index[key] = []
            if item not in index[key]:
                index[key].append(item)
    for key in index:
        index[key].sort()
    return index


def wips_for_fg(fg, index):
    key = normalize_fg_number(fg)
    if key is None:
        return []
    return list(index.get(key, []))