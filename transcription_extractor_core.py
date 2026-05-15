"""
Extractor Excel -> ELAN (.eaf)

Genera solo los tiers que salen del Excel:
- {HABLANTE}_phon
- {HABLANTE}_int-turno
- {HABLANTE}_an-int, {HABLANTE}_an-int_II, ... si hay columnas binarias

Construye el .eaf desde cero con cabecera, vocabularios y tipos necesarios.
"""

import math
import mimetypes
import os
import re
import uuid
import xml.etree.ElementTree as ET
from collections import OrderedDict, defaultdict
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import pandas as pd


# ============================
# Configuración
# ============================

BASE_DIR = Path(r"D:\Sara\Curso 2025-2026\Cosas María")
EXCEL_PATH = BASE_DIR / "prueba excel.xlsx"
OUTPUT_EAF_PATH = BASE_DIR / "baseXML_desde_excel3.eaf"
# Pon aquí el audio que quieras asociar al .eaf. Usa None si no quieres audio.
AUDIO_PATH = BASE_DIR / "LACLAVE_1976_Campos de internamiento.wav"
SHEET_NAME = None

COLUMN_DURACION = "DURACION"
COLUMN_CONTENIDO = "CONTENIDO"
COLUMN_NOMBRE = "NOMBRE"
COLUMN_INTERVENCION = "INTERVENCION2"


# ============================
# Constantes ELAN
# ============================

ROMAN_SUFFIXES = ["", "_II", "_III", "_IV", "_V", "_VI", "_VII", "_VIII", "_IX", "_X"]
FIXED_AN_INT_TIERS = 4
SCHEMA_LOCATION = "http://www.mpi.nl/tools/elan/EAFv3.0.xsd"
XSI_NS = "http://www.w3.org/2001/XMLSchema-instance"

ET.register_namespace("xsi", XSI_NS)

INT_TURNO_MAP = {
    "I.I": '<I t="i"><T/></I>',
    "I.R": '<I t="r"><T/></I>',
    "I.R.I": '<I t="r-i"><T/></I>',
    "I.IND": '<I t="ind"></I>',
}

AN_INT_COLUMNS = OrderedDict([
    ("PREGUNTA_DIRECTA", "<P_D/>"),
    ("SELECCION_HABLANTE", "<S_H/>"),
    ("PETICION_TURNO", "<P_T/>"),
    ("AUTOSELECCION", "<AS/>"),
    ("SUPERPOSICION", "<SP/>"),
    ("SOLAPAMIENTO", "<SP/>"),
    ("INTERRUPCION", "<IT/>"),
    ("DIRECCION_SUPERPOSICION", "<D_SP/>"),
    ("ACUERDO_SUPERPOSICION", "<A_SP/>"),
    ("DESACUERDO_SUPERPOSICION", "<DS_SP/>"),
])

AN_INT_EXTRA_VOCABULARY = [
    "<M-T/>",
    "<T-M/>",
    "<T-T/>",
]


# ============================
# Utilidades
# ============================

def hms_to_ms(hms: str) -> int:
    h, m, s = hms.split(":")
    return (int(h) * 3600 + int(m) * 60 + int(s)) * 1000


def normalize_hms(value: str) -> Optional[str]:
    parts = [part.strip() for part in value.split(":")]
    if len(parts) != 3 or not all(part.isdigit() for part in parts):
        return None
    h, m, s = parts
    return f"{int(h):02d}:{int(m):02d}:{int(s):02d}"


def normalize_duration_range(raw_value: str) -> Optional[Tuple[str, str]]:
    text = str(raw_value).strip()
    if not text:
        return None

    # Corrige separadores frecuentes mal escritos entre los dos tiempos.
    compact_match = re.match(r"^\s*(\d{1,2}:\d{2}:\d{2})[.:](\d{1,2}:\d{2}:\d{2})\s*$", text)
    if compact_match:
        text = f"{compact_match.group(1)}-{compact_match.group(2)}"

    match = re.match(r"^\s*(\d{1,2}:\d{2}:\d{2})\s*-\s*(\d{1,2}:\d{2}:\d{2})\s*$", text)
    if not match:
        return None

    start_norm = normalize_hms(match.group(1))
    end_norm = normalize_hms(match.group(2))
    if start_norm is None or end_norm is None:
        return None
    return start_norm, end_norm


def next_an_int_tier_id(spk_code: str, index: int) -> str:
    if index < len(ROMAN_SUFFIXES):
        return f"{spk_code}_an-int{ROMAN_SUFFIXES[index]}"
    return f"{spk_code}_an-int_{index + 1}"


def indent_xml(elem: ET.Element, level: int = 0) -> None:
    indent = "\n" + level * "    "
    if len(elem):
        if not elem.text or not elem.text.strip():
            elem.text = indent + "    "
        for child in elem:
            indent_xml(child, level + 1)
        if not child.tail or not child.tail.strip():
            child.tail = indent
    elif level and (not elem.tail or not elem.tail.strip()):
        elem.tail = indent


def normalize_name_mapping(names_in_order: List[str]) -> Dict[str, str]:
    mapping: Dict[str, str] = {}
    next_code = ord("A")
    for name in names_in_order:
        if name not in mapping:
            mapping[name] = chr(next_code)
            next_code += 1
    return mapping


def file_path_to_media_url(path: Path) -> str:
    return path.resolve().as_uri()


def file_path_to_relative_media_url(audio_path: Path, output_eaf_path: Path) -> str:
    relative_path = Path(os.path.relpath(
        str(audio_path.resolve()),
        str(output_eaf_path.resolve().parent),
    ))
    relative_str = relative_path.as_posix()
    if not relative_str.startswith("."):
        relative_str = f"./{relative_str}"
    return relative_str


def guess_mime_type(path: Path) -> str:
    mime_type, _ = mimetypes.guess_type(str(path))
    return mime_type or "application/octet-stream"


def current_elan_timestamp() -> str:
    from datetime import datetime
    return datetime.now().astimezone().isoformat(timespec="seconds")


# ============================
# Lectura Excel
# ============================

def read_interventions_from_excel(
    excel_path: str,
    sheet_name: Optional[str],
    col_duracion: str,
    col_contenido: str,
    col_nombre: str,
    col_interv: str,
) -> Tuple[List[Dict], Dict[str, str]]:
    df = pd.read_excel(excel_path, sheet_name=sheet_name)
    if isinstance(df, dict):
        df = list(df.values())[0]

    df.rename(columns={c: str(c).strip().upper() for c in df.columns}, inplace=True)

    required = [col_duracion, col_contenido, col_nombre]
    for expected in required:
        if expected not in df.columns:
            raise ValueError(f"Columna requerida no encontrada: {expected}")

    names_in_order: List[str] = []
    for _, row in df.iterrows():
        raw_name = row[col_nombre]
        if isinstance(raw_name, float) and math.isnan(raw_name):
            continue
        name = str(raw_name).strip()
        if name:
            names_in_order.append(name)
    name_map = normalize_name_mapping(names_in_order)

    items: List[Dict] = []
    for _, row in df.iterrows():
        contenido = "" if (isinstance(row[col_contenido], float) and math.isnan(row[col_contenido])) else str(row[col_contenido]).strip()
        nombre = "" if (isinstance(row[col_nombre], float) and math.isnan(row[col_nombre])) else str(row[col_nombre]).strip()
        duracion_raw = "" if (isinstance(row[col_duracion], float) and math.isnan(row[col_duracion])) else str(row[col_duracion]).strip()

        if not contenido or not nombre or not duracion_raw:
            continue

        normalized_range = normalize_duration_range(duracion_raw)
        if not normalized_range:
            continue

        start_hms, end_hms = normalized_range
        start_ms = hms_to_ms(start_hms)
        end_ms = max(hms_to_ms(end_hms), start_ms + 1)

        int_token = None
        if col_interv in df.columns:
            raw_int = row[col_interv]
            if not (isinstance(raw_int, float) and math.isnan(raw_int)):
                int_token = INT_TURNO_MAP.get(str(raw_int).strip().upper())

        an_tokens: List[str] = []
        for column_name, token in AN_INT_COLUMNS.items():
            if column_name not in df.columns:
                continue
            value = row[column_name]
            try:
                is_true = int(value) == 1
            except Exception:
                is_true = False
            if is_true and token not in an_tokens:
                an_tokens.append(token)

        items.append({
            "spk_name": nombre,
            "spk_code": name_map.get(nombre, nombre),
            "text": contenido,
            "start_ms": int(start_ms),
            "end_ms": int(end_ms),
            "int_turno_token": int_token,
            "an_int_tokens": an_tokens,
        })

    items.sort(key=lambda x: (x["start_ms"], x["end_ms"], x["spk_code"]))
    return items, name_map


def build_cv_maps(root: ET.Element) -> Dict[str, Dict[str, str]]:
    result: Dict[str, Dict[str, str]] = {"Int_turno": {}, "An_int": {}}
    for cv in root.findall("CONTROLLED_VOCABULARY"):
        cv_id = cv.get("CV_ID")
        if cv_id not in result:
            continue
        for entry in cv.findall("CV_ENTRY_ML"):
            cve_id = entry.get("CVE_ID")
            value_node = entry.find("CVE_VALUE")
            if cve_id and value_node is not None and value_node.text:
                result[cv_id][value_node.text.strip()] = cve_id
    return result


def update_last_used_annotation_id(root: ET.Element, last_id: int) -> None:
    header = root.find("HEADER")
    if header is None:
        return
    target = None
    for prop in header.findall("PROPERTY"):
        if prop.get("NAME") == "lastUsedAnnotationId":
            target = prop
            break
    if target is None:
        target = ET.SubElement(header, "PROPERTY", {"NAME": "lastUsedAnnotationId"})
    target.text = str(last_id)


def update_media_descriptor(root: ET.Element, audio_path: Path, output_eaf_path: Path) -> None:
    header = root.find("HEADER")
    if header is None:
        return

    media_descriptor = header.find("MEDIA_DESCRIPTOR")
    if media_descriptor is None:
        media_descriptor = ET.SubElement(header, "MEDIA_DESCRIPTOR")

    media_descriptor.set("MEDIA_URL", file_path_to_media_url(audio_path))
    media_descriptor.set("RELATIVE_MEDIA_URL", file_path_to_relative_media_url(audio_path, output_eaf_path))
    media_descriptor.set("MIME_TYPE", guess_mime_type(audio_path))


def create_elan_document(output_eaf_path: str, audio_path: Optional[str], keep_an_int: bool) -> ET.Element:
    root = ET.Element(
        "ANNOTATION_DOCUMENT",
        {
            "AUTHOR": "",
            "DATE": current_elan_timestamp(),
            "FORMAT": "3.0",
            "VERSION": "3.0",
            f"{{{XSI_NS}}}noNamespaceSchemaLocation": SCHEMA_LOCATION,
        },
    )

    header = ET.SubElement(root, "HEADER", {"MEDIA_FILE": "", "TIME_UNITS": "milliseconds"})
    ET.SubElement(header, "PROPERTY", {"NAME": "URN"}).text = f"urn:nl-mpi-tools-elan-eaf:{uuid.uuid4()}"
    ET.SubElement(header, "PROPERTY", {"NAME": "lastUsedAnnotationId"}).text = "0"

    if audio_path:
        update_media_descriptor(root, Path(audio_path), Path(output_eaf_path))

    ensure_required_definitions(root, keep_an_int=keep_an_int)
    return root


def ensure_language_elements(root: ET.Element) -> None:
    existing = {node.get("LANG_ID") for node in root.findall("LANGUAGE")}
    if "spa" not in existing:
        root.append(ET.Element(
            "LANGUAGE",
            {
                "LANG_DEF": "http://cdb.iso.org/lg/CDB-00138504-001",
                "LANG_ID": "spa",
                "LANG_LABEL": "Spanish; Castilian (spa)",
            },
        ))
    if "und" not in existing:
        root.append(ET.Element(
            "LANGUAGE",
            {
                "LANG_DEF": "http://cdb.iso.org/lg/CDB-00130975-001",
                "LANG_ID": "und",
                "LANG_LABEL": "undetermined (und)",
            },
        ))


def ensure_constraint_elements(root: ET.Element) -> None:
    wanted = {
        "Time_Subdivision": "Time subdivision of parent annotation's time interval, no time gaps allowed within this interval",
        "Symbolic_Subdivision": "Symbolic subdivision of a parent annotation. Annotations refering to the same parent are ordered",
        "Symbolic_Association": "1-1 association with a parent annotation",
        "Included_In": "Time alignable annotations within the parent annotation's time interval, gaps are allowed",
    }
    existing = {node.get("STEREOTYPE") for node in root.findall("CONSTRAINT")}
    for stereotype, description in wanted.items():
        if stereotype in existing:
            continue
        root.append(ET.Element("CONSTRAINT", {"DESCRIPTION": description, "STEREOTYPE": stereotype}))


def ensure_linguistic_type_elements(root: ET.Element, keep_an_int: bool) -> None:
    existing = {node.get("LINGUISTIC_TYPE_ID") for node in root.findall("LINGUISTIC_TYPE")}

    if "phon" not in existing:
        root.append(ET.Element(
            "LINGUISTIC_TYPE",
            {
                "LINGUISTIC_TYPE_ID": "phon",
                "TIME_ALIGNABLE": "true",
                "GRAPHIC_REFERENCES": "false",
            },
        ))

    if "Int_turno" not in existing:
        root.append(ET.Element(
            "LINGUISTIC_TYPE",
            {
                "LINGUISTIC_TYPE_ID": "Int_turno",
                "TIME_ALIGNABLE": "true",
                "GRAPHIC_REFERENCES": "false",
                "CONTROLLED_VOCABULARY_REF": "Int_turno",
            },
        ))

    if keep_an_int and "An_int" not in existing:
        root.append(ET.Element(
            "LINGUISTIC_TYPE",
            {
                "LINGUISTIC_TYPE_ID": "An_int",
                "TIME_ALIGNABLE": "true",
                "GRAPHIC_REFERENCES": "false",
                "CONTROLLED_VOCABULARY_REF": "An_int",
            },
        ))


def make_cv_entry(cve_id: str, value_text: str) -> ET.Element:
    entry = ET.Element("CV_ENTRY_ML", {"CVE_ID": cve_id})
    value = ET.SubElement(entry, "CVE_VALUE", {"LANG_REF": "und"})
    value.text = value_text
    return entry


def ensure_controlled_vocabularies(root: ET.Element, keep_an_int: bool) -> None:
    existing = {node.get("CV_ID"): node for node in root.findall("CONTROLLED_VOCABULARY")}

    if "Int_turno" not in existing:
        cv = ET.Element("CONTROLLED_VOCABULARY", {"CV_ID": "Int_turno"})
        ET.SubElement(cv, "DESCRIPTION", {"LANG_REF": "und"})
        cv.append(make_cv_entry("cve_i", '<I t="i"><T/></I>'))
        cv.append(make_cv_entry("cve_r", '<I t="r"><T/></I>'))
        cv.append(make_cv_entry("cve_ri", '<I t="r-i"><T/></I>'))
        cv.append(make_cv_entry("cve_ind", '<I t="ind"></I>'))
        root.append(cv)

    if keep_an_int and "An_int" not in existing:
        cv = ET.Element("CONTROLLED_VOCABULARY", {"CV_ID": "An_int"})
        ET.SubElement(cv, "DESCRIPTION", {"LANG_REF": "und"})
        an_int_tokens = list(OrderedDict.fromkeys([
            *AN_INT_COLUMNS.values(),
            *AN_INT_EXTRA_VOCABULARY,
        ]))
        for token in an_int_tokens:
            key = token.strip("<>/").replace("/", "").replace("<", "").replace(">", "").replace(" ", "").replace('"', "").replace("=", "_").replace("t_", "")
            cv.append(make_cv_entry(f"cve_{key}", token))
        root.append(cv)


def ensure_required_definitions(root: ET.Element, keep_an_int: bool) -> None:
    ensure_linguistic_type_elements(root, keep_an_int)
    ensure_language_elements(root)
    ensure_constraint_elements(root)
    ensure_controlled_vocabularies(root, keep_an_int)


def group_items_by_speaker(items: List[Dict]) -> OrderedDict[str, Dict[str, List[Dict]]]:
    grouped: OrderedDict[str, Dict[str, List[Dict]]] = OrderedDict()
    for item in items:
        code = item["spk_code"]
        if code not in grouped:
            grouped[code] = {"phon": [], "int": [], "an_rows": []}
        grouped[code]["phon"].append(item)
        if item.get("int_turno_token"):
            grouped[code]["int"].append(item)
        if item.get("an_int_tokens"):
            grouped[code]["an_rows"].append(item)
    return grouped


def build_time_slots(
    grouped: OrderedDict[str, Dict[str, List[Dict]]]
) -> Tuple[ET.Element, Dict[Tuple, Tuple[str, str]]]:
    multiplicities: Dict[int, int] = defaultdict(int)

    for spk_code, speaker_data in grouped.items():
        for item in speaker_data["phon"]:
            multiplicities[item["start_ms"]] += 1
            multiplicities[item["end_ms"]] += 1

        for item in speaker_data["int"]:
            multiplicities[item["start_ms"]] += 1
            multiplicities[item["end_ms"]] += 1

        for item in speaker_data["an_rows"]:
            for _ in item["an_int_tokens"]:
                multiplicities[item["start_ms"]] += 1
                multiplicities[item["end_ms"]] += 1

    time_order = ET.Element("TIME_ORDER")
    time_pools: Dict[int, List[str]] = {}
    counter = 1
    for time_value in sorted(multiplicities):
        ids: List[str] = []
        for _ in range(multiplicities[time_value]):
            ts_id = f"ts{counter}"
            ET.SubElement(time_order, "TIME_SLOT", {"TIME_SLOT_ID": ts_id, "TIME_VALUE": str(time_value)})
            ids.append(ts_id)
            counter += 1
        time_pools[time_value] = ids

    assigned: Dict[int, int] = defaultdict(int)

    def assign_range(start_ms: int, end_ms: int) -> Tuple[str, str]:
        start_pos = assigned[start_ms]
        end_pos = assigned[end_ms]
        start_id = time_pools[start_ms][start_pos]
        end_id = time_pools[end_ms][end_pos]
        assigned[start_ms] += 1
        assigned[end_ms] += 1
        return start_id, end_id

    slot_refs: Dict[Tuple, Tuple[str, str]] = {}
    for spk_code, speaker_data in grouped.items():
        for idx, item in enumerate(speaker_data["phon"]):
            slot_refs[(spk_code, "phon", idx)] = assign_range(item["start_ms"], item["end_ms"])
        for idx, item in enumerate(speaker_data["int"]):
            slot_refs[(spk_code, "int", idx)] = assign_range(item["start_ms"], item["end_ms"])
        for row_idx, item in enumerate(speaker_data["an_rows"]):
            for token_idx, _ in enumerate(item["an_int_tokens"]):
                slot_refs[(spk_code, "an", row_idx, token_idx)] = assign_range(item["start_ms"], item["end_ms"])

    return time_order, slot_refs


def make_alignable_annotation(
    ann_id: int,
    start_ref: str,
    end_ref: str,
    text: str,
    cve_ref: Optional[str] = None,
) -> ET.Element:
    annotation = ET.Element("ANNOTATION")
    attrs = {
        "ANNOTATION_ID": f"a{ann_id}",
        "TIME_SLOT_REF1": start_ref,
        "TIME_SLOT_REF2": end_ref,
    }
    if cve_ref:
        attrs["CVE_REF"] = cve_ref
    alignable = ET.SubElement(annotation, "ALIGNABLE_ANNOTATION", attrs)
    value = ET.SubElement(alignable, "ANNOTATION_VALUE")
    value.text = text
    return annotation


def ensure_tier(
    ordered_tiers: List[ET.Element],
    tier_id: str,
    participant: str,
    linguistic_type: str,
) -> ET.Element:
    attrs = {
        "TIER_ID": tier_id,
        "PARTICIPANT": participant,
        "LINGUISTIC_TYPE_REF": linguistic_type,
        "LANG_REF": "spa",
    }
    if linguistic_type == "phon":
        attrs["DEFAULT_LOCALE"] = "es"
    tier = ET.Element("TIER", attrs)

    ordered_tiers.append(tier)
    return tier


def generate_elan_from_items(
    items: List[Dict],
    output_eaf_path: str,
    audio_path: Optional[str] = None,
) -> str:
    if not items:
        raise ValueError("No hay intervenciones válidas para exportar.")

    grouped = group_items_by_speaker(items)
    excel_has_an_int = any(item.get("an_int_tokens") for item in items)
    keep_an_int = excel_has_an_int
    global_max_parallel_an = FIXED_AN_INT_TIERS if keep_an_int else 0
    root = create_elan_document(output_eaf_path, audio_path, keep_an_int)
    cv_maps = build_cv_maps(root)
    last_annotation_id = 0

    time_order, slot_refs = build_time_slots(grouped)
    root.append(time_order)

    new_tiers: List[ET.Element] = []
    for spk_code, speaker_data in grouped.items():
        phon_tier = ensure_tier(
            new_tiers,
            f"{spk_code}_phon",
            spk_code,
            "phon",
        )
        for idx, item in enumerate(speaker_data["phon"]):
            last_annotation_id += 1
            start_ref, end_ref = slot_refs[(spk_code, "phon", idx)]
            phon_tier.append(make_alignable_annotation(last_annotation_id, start_ref, end_ref, item["text"]))

        int_tier = ensure_tier(
            new_tiers,
            f"{spk_code}_int-turno",
            spk_code,
            "Int_turno",
        )
        for idx, item in enumerate(speaker_data["int"]):
            last_annotation_id += 1
            start_ref, end_ref = slot_refs[(spk_code, "int", idx)]
            token = item["int_turno_token"]
            int_tier.append(
                make_alignable_annotation(
                    last_annotation_id,
                    start_ref,
                    end_ref,
                    token,
                    cv_maps["Int_turno"].get(token),
                )
            )

        if keep_an_int:
            for token_idx in range(global_max_parallel_an):
                an_tier_id = next_an_int_tier_id(spk_code, token_idx)
                an_tier = ensure_tier(
                    new_tiers,
                    an_tier_id,
                    spk_code,
                    "An_int",
                )

                for row_idx, item in enumerate(speaker_data["an_rows"]):
                    if token_idx >= len(item["an_int_tokens"]):
                        continue
                    token = item["an_int_tokens"][token_idx]
                    last_annotation_id += 1
                    start_ref, end_ref = slot_refs[(spk_code, "an", row_idx, token_idx)]
                    an_tier.append(
                        make_alignable_annotation(
                            last_annotation_id,
                            start_ref,
                            end_ref,
                            token,
                            cv_maps["An_int"].get(token),
                        )
                    )

    for tier in new_tiers:
        root.append(tier)

    update_last_used_annotation_id(root, last_annotation_id)

    indent_xml(root)
    xml_text = ET.tostring(root, encoding="unicode")
    return '<?xml version="1.0" encoding="UTF-8"?>\n' + xml_text


# ============================
# Postproceso
# ============================

def transform_uppercase_in_annotation_value(xml_text: str) -> str:
    uppercase_pattern = re.compile(r"\b([A-ZÁÉÍÓÚÑ]{2,})\b")
    root = ET.fromstring(xml_text)

    for tier in root.findall("TIER"):
        if tier.get("LINGUISTIC_TYPE_REF") != "phon":
            continue
        for node in tier.findall(".//ANNOTATION_VALUE"):
            if not node.text:
                continue
            node.text = uppercase_pattern.sub(
                lambda match: f'<enf t="prm">{match.group(1).lower()}</enf>',
                node.text,
            )

    indent_xml(root)
    return '<?xml version="1.0" encoding="UTF-8"?>\n' + ET.tostring(root, encoding="unicode")


def save_to_file(text: str, file_path: str) -> None:
    with open(file_path, "w", encoding="utf-8", newline="\n") as file:
        file.write(text)
    print(f"Archivo guardado en: {file_path}")


def run_conversion(
    excel_path: str,
    output_eaf_path: str,
    audio_path: Optional[str] = None,
    sheet_name: Optional[str] = None,
    col_duracion: str = COLUMN_DURACION,
    col_contenido: str = COLUMN_CONTENIDO,
    col_nombre: str = COLUMN_NOMBRE,
    col_interv: str = COLUMN_INTERVENCION,
) -> str:
    items, _ = read_interventions_from_excel(
        excel_path=excel_path,
        sheet_name=sheet_name,
        col_duracion=col_duracion,
        col_contenido=col_contenido,
        col_nombre=col_nombre,
        col_interv=col_interv,
    )

    elan_text = generate_elan_from_items(
        items=items,
        output_eaf_path=output_eaf_path,
        audio_path=audio_path,
    )

    elan_filtered = transform_uppercase_in_annotation_value(elan_text)
    save_to_file(elan_filtered, output_eaf_path)
    return output_eaf_path


def main() -> None:
    run_conversion(
        excel_path=str(EXCEL_PATH),
        output_eaf_path=str(OUTPUT_EAF_PATH),
        audio_path=str(AUDIO_PATH) if AUDIO_PATH else None,
        sheet_name=SHEET_NAME,
    )


if __name__ == "__main__":
    main()
