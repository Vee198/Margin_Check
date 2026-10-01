# -*- coding: utf-8 -*-
"""
category_map.py — จัดหมวดบริการ 2 ชั้น (หมวดใหญ่ / หมวดย่อย) ให้ทุก service รวมที่ไม่มี BOM

ทำไมไม่ใช้สีชีตในไฟล์ Q2 ตรงๆ: สีในไฟล์เดิมเป็นการจัดตามความสะดวกของคนทำ (Ulthera เขียวแต่ Ulthera Prime เหลือง,
Juvgen เขียวทั้งที่เป็นยาฉีด) ที่นี่ใช้เกณฑ์มาตรฐานวงการคลินิกความงาม (ISAPS / ASDS จัด "ศัลยกรรม vs ไม่ผ่าตัด"
แล้วแยกไม่ผ่าตัดเป็น "ยาฉีด" กับ "เครื่องมือพลังงาน") ผสมกับโครงรหัส ServiceID ของ Revones ซึ่งแม่นมาก:
  NIJ ฉีด · NST เครื่องยกกระชับ · NRJ เลเซอร์ผิว · NBR ลดสัดส่วน · NHR กำจัดขน · NTM ทรีตเมนต์ ·
  HHT/HIJ/HRJ/HTM ผม · WLW/WHH/WLB/WPO/WWM Wellness (S'Rene) · SFN/SBS/SFR/SBL/SFT/SOS ศัลยกรรม ·
  MEF ดมยา · OPF ค่า OR/แอดมิท · NIV IV
ผลลัพธ์: category_map.csv (แก้เองได้ — pipeline อ่านไฟล์นี้ถ้ามี ไม่มีก็ใช้กฎในนี้) และคอลัมน์ group/subgroup ใน margin_data.json
"""
import re
import pandas as pd

GROUPS = {   # group -> (สีที่ใกล้เคียงในไฟล์ Q2, คำอธิบาย)
    "ศัลยกรรม":            ("ฟ้า/เขียวอ่อน (Claire, Balloon)", "ผ่าตัดโดยศัลยแพทย์: หน้า ตา จมูก หน้าอก ดูดไขมัน ฉีดไขมัน รวมค่าดมยา/ห้องผ่าตัด/แอดมิท"),
    "ยาฉีด":               ("ชมพู/ม่วง", "Injectables: โบท็อกซ์ ฟิลเลอร์ สารกระตุ้นคอลลาเจน สกินบูสเตอร์ สลายไขมัน"),
    "เครื่องมือพลังงาน":    ("เหลือง", "Energy-based devices: HIFU / RF / เลเซอร์ / EMS / ลดสัดส่วน / กำจัดขน — ต้นทุนหลักคือหัว-ทิป-แผ่นแปะ"),
    "ทรีตเมนต์ผิว":        ("เทา (Treatment)", "ทรีตเมนต์หน้าโดยเธอราปิสต์ มาส์ก ผลัดเซลล์ สิว — วัสดุเป็นเวชสำอางบัลค์"),
    "เส้นผม":              ("แดง (Hair AAW)", "ปลูกผม FUE/FUT/Long Hair, ฉีดผม, เลเซอร์ผม, ทรีตเมนต์ผม"),
    "Wellness / Longevity": ("ส้ม-เหลือง (S'Rene)", "S'Rene: IV / วิตามิน / ฮอร์โมน / Lab / กายภาพ / ควบคุมน้ำหนัก (GLP-1, Balloon)"),
    "สินค้า":              ("ส้มแดง (Product Sale)", "ขายสินค้า/เวชสำอาง (ไม่อยู่ใน Revones service export — ใช้ในตัวจำลองผ่านสินค้าพ่วง)"),
    "อื่นๆ":               ("—", "ค่าบริการอื่น / ไม่เข้าเกณฑ์"),
}

PREFIX = {
    "NIJ": "ยาฉีด", "NST": "เครื่องมือพลังงาน", "NRJ": "เครื่องมือพลังงาน", "NBR": "เครื่องมือพลังงาน",
    "NHR": "เครื่องมือพลังงาน", "NTM": "ทรีตเมนต์ผิว", "NIV": "Wellness / Longevity",
    "HHT": "เส้นผม", "HIJ": "เส้นผม", "HRJ": "เส้นผม", "HTM": "เส้นผม",
    "WLW": "Wellness / Longevity", "WHH": "Wellness / Longevity", "WLB": "Wellness / Longevity",
    "WPO": "Wellness / Longevity", "WWM": "Wellness / Longevity",
    "SFN": "ศัลยกรรม", "SBS": "ศัลยกรรม", "SFR": "ศัลยกรรม", "SBL": "ศัลยกรรม", "SFT": "ศัลยกรรม",
    "SOS": "ศัลยกรรม", "MEF": "ศัลยกรรม", "OPF": "ศัลยกรรม", "OTF": "อื่นๆ",
}

# subgroup rules: (regex on machine or service name, subgroup) — first match wins, evaluated within the group
SUB = {
    "ยาฉีด": [
        (r"botox|dysport|hutox|nabota|allergan|xeomin|toxin|โบท็อก", "Neurotoxin (Botox)"),
        (r"sculptra|radiesse|harmonyca|juvelook|juvgen|ultracol|ellanse|therafill|collaju|deusaderm|colla|gouri|lenisna|plla|pcl|aesthefill", "Biostimulator (กระตุ้นคอลลาเจน)"),
        (r"profhilo|peofhilo|baby skin|glow code|snow white|white shot|rejuran|pn dewy|dna shot|bright skin|shinning|peptide|skinvive|skin ?booster|meso|nctf|exo|reju shot|cell booster|j\.a\.", "Skin booster (ฟื้นฟูผิว)"),
        (r"v-?fat|aqualyx|lipo|fat dissol|สลายไขมัน|kybella|deoxychol", "Fat dissolving (สลายไขมัน)"),
        (r"filler|juvederm|belotero|restylane|neuramis|definisse|volux|hyaluron|ฟิลเลอร์|hair formula|keloid", "HA Filler"),
    ],
    "เครื่องมือพลังงาน": [
        (r"ulthera|ultherapy|hifu|ultra ?former|liftera|ultera", "HIFU (Ulthera)"),
        (r"thermage|oligio|volnewmer|morpheus|viveve|thermiva|rf|radiofrequency|sylfirm|scarlet|potenza|m-?lift|line lift|xerf|endolift", "RF / Microneedle RF"),
        (r"emface|emsculpt|ems|tesla|trusculpt|vela|cool ?sculpt|coolsculpting|cool tech|venus|body|ลดสัดส่วน|slim", "ลดสัดส่วน / กระชับ (Body)"),
        (r"hair removal|diode|miradry|กำจัดขน|laser hair", "กำจัดขน / เหงื่อ"),
        (r"pico|co2|fraxel|ipl|yag|laser|เลเซอร์|led|acne|white laser|dual bright|rejuvanation", "เลเซอร์ผิว / ฟื้นฟู"),
    ],
    "ทรีตเมนต์ผิว": [
        (r"pora cool|acne|สิว", "ทรีตเมนต์สิว / Pora Cool"),
        (r"mask|มาส์ก|hydrat|moisture|golden|collagen", "มาส์ก / บำรุง"),
        (r"meso|nano|aqua|dermabrasion|deep clean|peel|ผลัด", "ผลัดเซลล์ / Meso"),
    ],
    "เส้นผม": [
        (r"transplant|fue|fut|long hair|ปลูกผม|กราฟ|eyebrow", "ปลูกผม (Transplant)"),
        (r"hair formula|stem cell|shot|ฉีด", "ฉีดผม (Hair injection)"),
        (r"laser|fraxel|led", "เลเซอร์ / LED ผม"),
    ],
    "Wellness / Longevity": [
        (r"mounja|ozempic|wegovy|glp|balloon|weight|น้ำหนัก|semaglutide|tirzepatide", "ควบคุมน้ำหนัก (GLP-1 / Balloon)"),
        (r"hormone|testost|andropause|placenta|his -|her -|vascular", "ฮอร์โมน / HIS-HER"),
        (r"lab|test|vitamin d,|total|dhea|blood|ตรวจ", "Lab test"),
        (r"physio|shockwave|magneto|office syndrome|po -|ortho|joint", "กายภาพ / Physio"),
        (r"iv|drip|nad|vitamin|detox|booster|stem cell|hyperbaric|oxygen|glutath|bright|glow", "IV / วิตามิน / บูสเตอร์"),
    ],
    "ศัลยกรรม": [
        (r"หน้าอก|breast|motiva|mentor|implant|เต้านม", "ศัลยกรรมหน้าอก"),
        (r"vaser|ดูดไขมัน|lipo|renuvion|body lift|tummy|abdomino|gastric|กระเพาะ|sleeve", "ดูดไขมัน / Body"),
        (r"fat transfer|ฉีดไขมัน|maft|stemcell", "ฉีดไขมัน (Fat transfer)"),
        (r"ดมยา|anesthes|admit|แอดมิท|ห้องผ่าตัด|dvt|ค่าความเสี่ยง|ปั่นยาชา|or ", "ค่าดมยา / OR / แอดมิท"),
        (r"ตา|eye|จมูก|nose|rhino|คิ้ว|brow|ดึงหน้า|face ?lift|คาง|chin|ปาก|lip|หน้าผาก|forehead|แก้ม|cheek|เหนียง|neck|thread|ไหม", "ศัลยกรรมใบหน้า"),
    ],
}


def classify(service_id, service_name, category, machine):
    sid = str(service_id or ""); pre = sid[:3]
    name = f"{machine or ''} {service_name or ''}".lower()
    cat = (category or "").strip().lower()
    group = PREFIX.get(pre)
    if not group and sid.startswith("SU"):      # SU0xxxx = old surgery codes
        group = "ศัลยกรรม"
    if not group:
        # NS0xx = old codes: use BOM category
        if "inject" in cat: group = "ยาฉีด"
        elif cat in ("skin tightening", "rejuvinate", "body reshaping", "hair removal"): group = "เครื่องมือพลังงาน"
        elif "treatment" in cat: group = "ทรีตเมนต์ผิว"
        elif cat.startswith("hair"): group = "เส้นผม"
        elif "wellness" in cat or "longevity" in cat: group = "Wellness / Longevity"
        elif "surgery" in cat: group = "ศัลยกรรม"
        elif re.search(r"srn|s'rene|ฉีด|botox|filler|laser|เลเซอร์|ศัลยกรรม", name):
            group = ("ศัลยกรรม" if "ศัลยกรรม" in name else "Wellness / Longevity" if re.search(r"srn|s'rene", name)
                     else "เครื่องมือพลังงาน" if re.search(r"laser|เลเซอร์", name) else "ยาฉีด")
        else: group = "อื่นๆ"
    sub = "อื่นๆ"
    for pat, sg in SUB.get(group, []):
        if re.search(pat, name):
            sub = sg; break
    if sub == "อื่นๆ" and group == "เครื่องมือพลังงาน":
        sub = {"NST": "RF / Microneedle RF", "NRJ": "เลเซอร์ผิว / ฟื้นฟู", "NBR": "ลดสัดส่วน / กระชับ (Body)", "NHR": "กำจัดขน / เหงื่อ"}.get(pre, "อื่นๆ")
    if sub == "อื่นๆ" and group == "ศัลยกรรม":
        sub = {"SFN": "ศัลยกรรมใบหน้า", "SBS": "ศัลยกรรมหน้าอก", "SFR": "ดูดไขมัน / Body", "SBL": "ดูดไขมัน / Body",
               "SFT": "ฉีดไขมัน (Fat transfer)", "MEF": "ค่าดมยา / OR / แอดมิท", "OPF": "ค่าดมยา / OR / แอดมิท"}.get(pre, "ศัลยกรรมอื่น")
    if sub == "อื่นๆ" and group == "Wellness / Longevity":
        sub = {"WWM": "ควบคุมน้ำหนัก (GLP-1 / Balloon)", "WHH": "ฮอร์โมน / HIS-HER", "WLB": "Lab test", "WPO": "กายภาพ / Physio"}.get(pre, "IV / วิตามิน / บูสเตอร์")
    return group, sub


def apply_category_map(records, csv_path=None):
    """Adds group/subgroup to each service record. If category_map.csv exists, rows there (by machine, then
    by service_id) override the rules — the owner can re-file anything by editing the CSV."""
    ovr_m, ovr_s = {}, {}
    if csv_path:
        try:
            cm = pd.read_csv(csv_path, encoding="utf-8-sig", dtype=str).fillna("")
            for _, r in cm.iterrows():
                if r.get("service_id"): ovr_s[r["service_id"]] = (r["group"], r["subgroup"])
                elif r.get("machine"): ovr_m[r["machine"]] = (r["group"], r["subgroup"])
        except FileNotFoundError:
            pass
    for s in records:
        g, sg = classify(s["service_id"], s.get("service_name"), s.get("category"), s.get("machine"))
        if s.get("machine") in ovr_m: g, sg = ovr_m[s["machine"]]
        if s["service_id"] in ovr_s: g, sg = ovr_s[s["service_id"]]
        s["group"], s["subgroup"] = g, sg
    return records


def write_category_map(records, path):
    """machine-level map (one row per machine, majority group/subgroup by revenue) for the owner to edit."""
    df = pd.DataFrame([{"machine": s.get("machine"), "group": s["group"], "subgroup": s["subgroup"],
                        "revenue": s.get("revenue") or 0, "example": s.get("service_name")} for s in records])
    df = df[df["machine"].notna() & (df["machine"] != "(ไม่มี BOM)")]
    top = (df.groupby(["machine", "group", "subgroup"]).agg(revenue=("revenue", "sum"), example=("example", "first"))
             .reset_index().sort_values("revenue", ascending=False).drop_duplicates("machine"))
    top["service_id"] = ""
    top = top[["machine", "service_id", "group", "subgroup", "revenue", "example"]].sort_values(["group", "revenue"], ascending=[True, False])
    top.to_csv(path, index=False, encoding="utf-8-sig")
    return top
