# Material-to-work-center lookup used when importing demand workbooks.
import re

WORK_CENTER_MAP = {
    "RACETRACK-4PCF": ["1303896001","1371686001","1387316001","W1181776001","W442B7701","W442H3601","W442H3901","0920260200","0920260300","0920260900","1027352001","1508291001","1557013001","20227601","20230901","20230902","20230903","20374401","20374701","20529901","205299011","22353301","23612901","442E1701","465D3801","4920300600","880542801","880548201","881546604","881546605","893846205","893846207","893846505","897343401","897346293","CURV2-1616-F-FM","CURV2-1618-F-FM","CURV2-1816-F-FM","CURV2-1818-F-FM","CURV2-2016-F-FM","CURV2-2018-F-FM","W1026314001","W21652201","W880548202","W881546600","W881546601","W893841601","W893846504","W893849004","W900746200"],
    "A20": ["000541","000551","246856011","246856021","W1058479001","W1058501001","W1058501002","W24685601","W24685602","W24686201","W24686202"],
    # Will add remaining work centers here dw abt it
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


def normalize_part_key(value):
    """Normalize a part number for FG-to-WIP association lookups."""
    if value is None:
        return None
    if isinstance(value, float) and value.is_integer():
        text = str(int(value))
    else:
        text = str(value).strip()
    if not text:
        return None
    if re.fullmatch(r"\d+", text):
        return re.sub(r"^0+", "", text) or "0"
    return text.upper()


def build_wip_association_index(pairs):
    """Build an FG-keyed lookup index from explicit (FG, WIP) pairs."""
    index = {}
    for fg, wip in pairs:
        key = normalize_part_key(fg)
        item = "" if wip is None else str(wip).strip()
        if key is None or not item:
            continue
        bucket = index.setdefault(key, [])
        if item not in bucket:
            bucket.append(item)
    for bucket in index.values():
        bucket.sort()
    return index


def wips_for_fg(fg, index):
    key = normalize_part_key(fg)
    if key is None:
        return []
    return list(index.get(key, []))


def normalize_wip_key(value):
    """Normalize a WIP item number for requirement and inventory joins."""
    if value is None:
        return None
    text = str(value).strip().upper()
    return text or None
