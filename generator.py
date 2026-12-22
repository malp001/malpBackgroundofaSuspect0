import zipfile
import io
import os
import re
import base64
import xml.etree.ElementTree as ET
from PIL import Image

W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
XML_SPACE = '{http://www.w3.org/XML/1998/namespace}space'

def create_default_placeholder():
    w, h = 600, 800
    img = Image.new('RGB', (w, h), color=(245, 247, 250))
    buf = io.BytesIO()
    img.save(buf, format='JPEG', quality=80)
    return buf.getvalue()

DEFAULT_PLACEHOLDER = create_default_placeholder()

def decode_image_data(image_input):
    """
    Decodes base64 data URL, base64 string, or raw bytes into bytes.
    """
    if not image_input:
        return None
    if isinstance(image_input, bytes):
        return image_input
    if isinstance(image_input, str):
        if ',' in image_input and 'base64' in image_input:
            image_input = image_input.split(',', 1)[1]
        try:
            return base64.b64decode(image_input)
        except Exception as e:
            print(f"Error decoding base64: {e}")
            return None
    return None

def set_p_content(p_elem, runs_spec):
    """
    runs_spec is a list of tuples: (text, bold_bool, size_pt)
    """
    pPr = p_elem.find(f'{{{W_NS}}}pPr')
    for child in list(p_elem):
        if child != pPr:
            p_elem.remove(child)
    p_elem.text = None
    
    for text, bold, size_pt in runs_spec:
        r = ET.SubElement(p_elem, f'{{{W_NS}}}r')
        rPr = ET.SubElement(r, f'{{{W_NS}}}rPr')
        
        rFonts = ET.SubElement(rPr, f'{{{W_NS}}}rFonts')
        rFonts.attrib[f'{{{W_NS}}}ascii'] = 'TH SarabunIT๙'
        rFonts.attrib[f'{{{W_NS}}}hAnsi'] = 'TH SarabunIT๙'
        rFonts.attrib[f'{{{W_NS}}}cs'] = 'TH SarabunIT๙'
        
        sz = ET.SubElement(rPr, f'{{{W_NS}}}sz')
        sz.attrib[f'{{{W_NS}}}val'] = str(int(size_pt * 2))
        szCs = ET.SubElement(rPr, f'{{{W_NS}}}szCs')
        szCs.attrib[f'{{{W_NS}}}val'] = str(int(size_pt * 2))
        
        if bold:
            ET.SubElement(rPr, f'{{{W_NS}}}b')
            ET.SubElement(rPr, f'{{{W_NS}}}bCs')
            
        t = ET.SubElement(r, f'{{{W_NS}}}t')
        t.attrib[XML_SPACE] = 'preserve'
        t.text = text or ""

def process_image_to_jpeg_bytes(raw_bytes, max_dim=(1600, 2000), quality=88):
    if not raw_bytes:
        return None
    try:
        img = Image.open(io.BytesIO(raw_bytes))
        img = img.convert('RGB')
        img.thumbnail(max_dim, Image.Resampling.LANCZOS)
        out = io.BytesIO()
        img.save(out, format='JPEG', quality=quality, optimize=True)
        return out.getvalue()
    except Exception as e:
        print(f"Error processing image: {e}")
        return None

def normalize_data(data):
    """
    Normalizes field names between various aliases
    """
    d = dict(data)
    # title / prefix
    title = (d.get('title') or d.get('prefix') or '').strip()
    # firstname
    fname = (d.get('firstname') or d.get('first_name') or '').strip()
    # If title is in firstname like "นายณัฐพงษ์"
    if not title:
        for prefix in ['นาย', 'นางสาว', 'น.ส.', 'นาง', 'ด.ช.', 'ด.ญ.', 'ว่าที่ ร.ต.', 'ร.ต.']:
            if fname.startswith(prefix):
                title = prefix
                fname = fname[len(prefix):].strip()
                break

    d['title'] = title
    d['firstname'] = fname
    d['first_name'] = fname

    # lastname
    lname = (d.get('lastname') or d.get('last_name') or '').strip()
    d['lastname'] = lname
    d['last_name'] = lname

    # cid / id_card
    cid = (d.get('cid') or d.get('id_card') or '').strip()
    d['cid'] = cid
    d['id_card'] = cid

    # phone
    phone = (d.get('phone') or d.get('Phone') or '').strip()
    d['phone'] = phone
    d['Phone'] = phone

    # dates
    arr_date = (d.get('arrestDate') or d.get('arrest_date') or d.get('record_date') or '').strip()
    d['arrestDate'] = arr_date
    d['arrest_date'] = arr_date
    d['record_date'] = arr_date

    # times
    arr_time = (d.get('arrestTime') or d.get('arrest_time') or d.get('record_time') or '').strip()
    d['arrestTime'] = arr_time
    d['arrest_time'] = arr_time
    d['record_time'] = arr_time

    # address
    d['address_no'] = (d.get('address_no') or d.get('house_no') or '-').strip()
    d['moo'] = (d.get('moo') or '-').strip()
    d['soi'] = (d.get('soi') or '-').strip()
    d['road'] = (d.get('road') or '-').strip()
    d['subdistrict'] = (d.get('subdistrict') or '-').strip()
    d['district'] = (d.get('district') or '-').strip()
    d['province'] = (d.get('province') or '-').strip()

    return d

def replace_template_tags_in_xml(root, data):
    """
    Replaces any {{tag}} occurrences across all text nodes in the XML tree.
    """
    lookup = {k.lower(): str(v) for k, v in data.items() if v is not None}
    
    # Custom combined tags
    fullname = f"{data.get('title', '')}{data.get('firstname', '')} {data.get('lastname', '')}".strip()
    lookup['fullname'] = fullname
    lookup['name'] = fullname

    def repl(m):
        key = m.group(1).strip().lower()
        return lookup.get(key, '')

    for t_elem in root.iter(f'{{{W_NS}}}t'):
        if t_elem.text and '{{' in t_elem.text:
            t_elem.text = re.sub(r'\{\{\s*([a-zA-Z0-9_]+)\s*\}\}', repl, t_elem.text)

def build_docx(template_path, raw_data, image_inputs_dict):
    """
    template_path: str, path to template.docx
    raw_data: dict of text fields
    image_inputs_dict: dict of 'front', 'back', 'left', 'right', 'registration' (base64 string or bytes or None)
    returns: bytes of the final docx
    """
    data = normalize_data(raw_data)

    # 1. Process 4 suspect images
    img_front = process_image_to_jpeg_bytes(decode_image_data(image_inputs_dict.get('front')))
    img_back = process_image_to_jpeg_bytes(decode_image_data(image_inputs_dict.get('back')))
    img_left = process_image_to_jpeg_bytes(decode_image_data(image_inputs_dict.get('left')))
    img_right = process_image_to_jpeg_bytes(decode_image_data(image_inputs_dict.get('right')))
    
    include_registration = data.get('include_registration', True)
    img_reg = None
    if include_registration:
        img_reg = process_image_to_jpeg_bytes(decode_image_data(image_inputs_dict.get('registration')), max_dim=(1800, 2400))

    # Media mapping in template:
    # Front: image4.png, image40.png
    # Back: image3.png, image30.png
    # Left: image2.png, image20.png
    # Right: image1.png, image10.png
    media_map = {
        'word/media/image4.png': img_front,
        'word/media/image40.png': img_front,
        'word/media/image3.png': img_back,
        'word/media/image30.png': img_back,
        'word/media/image2.png': img_left,
        'word/media/image20.png': img_left,
        'word/media/image1.png': img_right,
        'word/media/image10.png': img_right,
    }

    # Extract and modify document.xml
    with zipfile.ZipFile(template_path, 'r') as zin:
        doc_xml = zin.read('word/document.xml')
        all_entries = {item.filename: zin.read(item.filename) for item in zin.infolist()}

    root = ET.fromstring(doc_xml)
    body = root.find(f'{{{W_NS}}}body')
    tbl = root.find(f'.//{{{W_NS}}}tbl')
    trs = tbl.findall(f'{{{W_NS}}}tr')

    # Row 1: Name & Surname
    # First name with title
    tc1_1 = trs[1].findall(f'{{{W_NS}}}tc')[1]
    p1_1 = tc1_1.find(f'{{{W_NS}}}p')
    title_val = data.get('title', '')
    fname_val = data.get('firstname', '')
    fullname_first = f"{title_val}{fname_val}".strip()
    set_p_content(p1_1, [(fullname_first, False, 16)])

    # Surname & Age
    tc1_3 = trs[1].findall(f'{{{W_NS}}}tc')[3]
    p1_3 = tc1_3.find(f'{{{W_NS}}}p')
    age_val = data.get('age', '')
    age_str = f"อายุ {age_val} ปี" if age_val else ""
    surname_val = data.get('lastname', '')
    set_p_content(p1_3, [(f"{surname_val}      {age_str}".strip(), False, 16)])

    # Row 2: ID card
    tc2_1 = trs[2].findall(f'{{{W_NS}}}tc')[1]
    p2_1 = tc2_1.find(f'{{{W_NS}}}p')
    cid_val = data.get('cid', '')
    set_p_content(p2_1, [(f" {cid_val}", False, 16)])

    # Row 3: Address, Marital, Parents, Contact, Vehicle, Occupation
    tc3_0 = trs[3].findall(f'{{{W_NS}}}tc')[0]
    p3_list = tc3_0.findall(f'{{{W_NS}}}p')
    
    # P0: ที่อยู่
    soi_val = data.get('soi', '-')
    road_val = data.get('road', '-')
    soi_road = f"ซอย {soi_val}" if soi_val != '-' else ""
    if road_val and road_val != '-':
        soi_road = f"{soi_road} ถนน {road_val}".strip()
    if not soi_road:
        soi_road = "ซอย -"

    addr_str = f"ที่อยู่\t{data.get('address_no', '-')}\tหมู่ที่\t{data.get('moo', '-')}\t{soi_road}\tตำบล\t{data.get('subdistrict', '-')}\tอำเภอ\t{data.get('district', '-')}\tจังหวัด\t{data.get('province', '-')}"
    set_p_content(p3_list[0], [(addr_str, False, 16)])

    # P1: สามี/ภรรยา & สัญชาติ
    spouse_str = f"สามี/ภรรยา  {data.get('marital_status', '-')}\tสัญชาติ {data.get('nationality', 'ไทย')}"
    set_p_content(p3_list[1], [(spouse_str, False, 16)])

    # P2: บิดา & มารดา
    father_str = data.get('father_name', '-').strip() or '-'
    mother_str = data.get('mother_name', '-').strip() or '-'
    parents_str = f"บิดาชื่อ {father_str}\tมารดาชื่อ {mother_str}"
    set_p_content(p3_list[2], [(parents_str, False, 16)])

    # P3: เบอร์โทร & โซเชียล
    contact_str = f"เบอร์โทร\t {data.get('phone', '-')}\tเฟสบุ๊ก  {data.get('facebook', '-')}\tไอดีไลน์\t{data.get('line_id', '-')}"
    set_p_content(p3_list[3], [(contact_str, False, 16)])

    # P4: รถยนต์ & จักรยานยนต์
    veh_str = f"รถยนต์  {data.get('car', 'ไม่มี')}\tรถจักรยานยนต์  {data.get('motorcycle', 'ไม่มี')}"
    set_p_content(p3_list[4], [(veh_str, False, 16)])

    # P5: อาชีพ
    occ_str = f"อาชีพ  {data.get('occupation', '-')}"
    set_p_content(p3_list[5], [(occ_str, False, 16)])

    # P6 is header: (2) วัน เวลา และสถานที่ที่ทำประวัติ

    # Row 4: วันที่ & เวลา
    tc4_1 = trs[4].findall(f'{{{W_NS}}}tc')[1]
    p4_1 = tc4_1.find(f'{{{W_NS}}}p')
    set_p_content(p4_1, [(f" {data.get('arrest_date', '')}", False, 16)])

    tc4_3 = trs[4].findall(f'{{{W_NS}}}tc')[3]
    p4_3 = tc4_3.find(f'{{{W_NS}}}p')
    set_p_content(p4_3, [(data.get('arrest_time', ''), False, 16)])

    # Row 5: สถานที่เกิดเหตุ
    tc5_1 = trs[5].findall(f'{{{W_NS}}}tc')[1]
    p5_1 = tc5_1.find(f'{{{W_NS}}}p')
    set_p_content(p5_1, [(data.get('incident_place', '-'), False, 16)])

    # Row 6: พฤติการณ์ในการจับ
    tc6_0 = trs[6].findall(f'{{{W_NS}}}tc')[0]
    p6_0 = tc6_0.find(f'{{{W_NS}}}p')
    set_p_content(p6_0, [
        (" (3) พฤติการณ์ในการจับ   ", True, 16),
        (data.get('arrest_details', '-'), False, 16)
    ])

    # Row 7: ข้อหา, ของกลาง, อาวุธ
    tc7_0 = trs[7].findall(f'{{{W_NS}}}tc')[0]
    p7_list = tc7_0.findall(f'{{{W_NS}}}p')
    # P0: ข้อหา
    set_p_content(p7_list[0], [
        ("(4) ข้อหา       ", True, 16),
        (data.get('charges', '-'), True, 16)
    ])
    # P1: ของกลาง
    set_p_content(p7_list[1], [
        ("ของกลาง   ", True, 16),
        (data.get('evidence', 'ไม่มี'), True, 16)
    ])
    # P2: อาวุธ
    set_p_content(p7_list[2], [
        ("อาวุธที่ใช้  ", True, 16),
        (data.get('weapon', 'ไม่มี'), True, 16)
    ])

    # Signatures
    body_children = list(body)
    for i, elem in enumerate(body_children):
        t_text = "".join(elem.itertext()).strip()
        if 'ผู้ให้ข้อมูล' in t_text and i + 1 < len(body_children):
            inf_p = body_children[i + 1]
            inf_name = data.get('informant_name') or f"{fullname_first} {data.get('lastname', '')}".strip()
            set_p_content(inf_p, [(f"( {inf_name} )", False, 16)])
            
        if 'ผู้จัดทำ' in t_text:
            rank = data.get('officer_rank', 'ส.ต.ต.')
            set_p_content(elem, [(f"{rank}\t\t\tผู้จัดทำ", False, 16)])
            
            if i + 1 < len(body_children):
                off_name_p = body_children[i + 1]
                set_p_content(off_name_p, [(f"(  {data.get('officer_name', '')} )", False, 16)])
                
            if i + 2 < len(body_children):
                off_pos_p = body_children[i + 2]
                set_p_content(off_pos_p, [(data.get('officer_position', ''), False, 16)])

    # Also replace any remaining {{...}} tags anywhere in the entire document
    replace_template_tags_in_xml(root, data)

    # Serialize modified document.xml
    modified_xml = ET.tostring(root, encoding='utf-8', xml_declaration=True)

    # Repack into docx zip
    out_buf = io.BytesIO()
    with zipfile.ZipFile(out_buf, 'w', zipfile.ZIP_DEFLATED) as zout:
        for fname, content in all_entries.items():
            if fname == 'word/document.xml':
                zout.writestr(fname, modified_xml)
            elif fname in media_map:
                if media_map[fname] is not None:
                    zout.writestr(fname, media_map[fname])
                else:
                    zout.writestr(fname, content)
            else:
                zout.writestr(fname, content)

    # If civil registration image is present, open with docx to append it to page 3
    if img_reg:
        out_buf.seek(0)
        import docx
        from docx.shared import Inches
        doc = docx.Document(out_buf)
        p = doc.add_paragraph()
        p.alignment = docx.enum.text.WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run()
        run.add_picture(io.BytesIO(img_reg), width=Inches(6.5))
        
        final_buf = io.BytesIO()
        doc.save(final_buf)
        return final_buf.getvalue()

    return out_buf.getvalue()
