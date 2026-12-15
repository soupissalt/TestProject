"""로컬 Excel 알람 목록을 GB2312 또는 EUC-KR XML로 변환합니다."""
import re
import traceback
import xml.etree.ElementTree as ET
from collections import Counter
from contextlib import closing
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string

FIELDS = ("영역", "주소", "비트(HEX)", "ENG", "KOR", "CHN", "ALCD", "ALID", "사용여부")
DEFAULT = "C D F G H I J K L"
CODES = {"2": "A", "1": "C", "": "C", "A": "A", "C": "C"}


def text_value(v):
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return "" if v is None else str(v)


def error_detail(exc):
    frame = traceback.extract_tb(exc.__traceback__)[-1]
    return f"{exc}\n\n{Path(frame.filename).name} {frame.lineno}줄 · {frame.name}()"


def value(cell):
    if cell is None:
        return ""
    if cell.data_type == "e":
        raise ValueError(f"{cell.coordinate} Excel 오류 {cell.value}")
    return text_value(cell.value)


def number(s, field):
    s = text_value(s).strip()
    if not re.fullmatch("[0-9]+", s):
        raise ValueError(f"{field}에 0 이상의 정수가 필요합니다 ({s!r})")
    return str(int(s))


def xml_encoding(xml):
    """XML 선언에서 저장 인코딩을 읽는다."""
    match = re.match(r'<[?]xml version="1.0" encoding="(GB2312|EUC-KR)"[?]>', xml)
    if not match:
        raise ValueError("지원하지 않는 XML 인코딩 선언입니다.")
    return match[1]


def encode_xml(xml):
    codec = xml_encoding(xml)
    payload = xml.encode(codec, errors="xmlcharrefreplace")
    restored = ET.fromstring(payload.decode(codec))
    if ET.tostring(restored) != ET.tostring(ET.fromstring(xml)):
        raise ValueError("인코딩 후 XML 내용이 달라 저장을 중단했습니다.")
    return payload


def prepare_output(xml, literal_amp=True):
    # 표준 XML을 먼저 검증하고 마지막 출력 단계에서만 원래 &를 복원한다.
    payload = encode_xml(xml)
    if literal_amp:
        return xml.replace("&amp;", "&"), payload.replace(b"&amp;", b"&")
    return xml, payload


HAN = re.compile(r"[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff\U00020000-\U0002ffff\U00030000-\U000323af]")


def convert(sheet, start, columns=DEFAULT, include_blank=True):
    indices = [column_index_from_string(c.upper()) for c in columns.split()]
    if len(indices) != len(FIELDS) or len(set(indices)) != len(indices) or max(indices) > 16384:
        raise ValueError("서로 다른 Excel 열 9개를 입력하세요.")
    if start < 1:
        raise ValueError("시작 행은 1 이상이어야 합니다.")
    root = ET.Element("AlarmList")
    area = address = ""
    warnings = []
    blanks = []
    ids = Counter()
    devices = {}
    has_chinese = False
    rows = sheet.iter_rows(min_row=start, max_col=max(indices))
    for n, row in enumerate(rows, start):
        try:
            cells = [row[i - 1] for i in indices]
            region, base = map(value, cells[:2])
            status = value(cells[-1]).strip().upper()
            if region.strip() and region.strip() != area:
                area, address = region.strip(), ""
            if base.strip():
                address = base.strip()
            if status == "X":
                continue
            if not status and not any(c.value is not None and str(c.value).strip() for c in cells[:-1]):
                continue
            if not status:
                blanks.append(n)
                if not include_blank:
                    continue
            bit, eng, kor, chn, code, aid = map(value, cells[2:-1])
            eng, kor, chn = (s.replace("\r", "").replace("\n", "") for s in (eng, kor, chn))
            if not re.fullmatch("[A-Za-z]+", area) or not re.fullmatch("[0-9]+", address):
                raise ValueError("영역과 주소를 확인하세요. 병합된 첫 데이터 행부터 시작하세요.")
            hex_bit = text_value(bit).strip()
            if not re.fullmatch(r"0*[0-9a-fA-F]", hex_bit):
                cell = f"{columns.split()[2].upper()}{n}"
                raise ValueError(f"{cell} 비트 값 {bit!r} — 16진수 0~F를 입력하세요. "
                                 "수식이면 Excel에서 재계산 후 저장하세요.")
            bit = int(hex_bit, 16)
            alarm_id = number(aid, "ALID")
            code = text_value(code).strip().upper()
            if code not in CODES:
                raise ValueError(f"정의되지 않은 ALCD {code!r}")
            if not any(s.strip() for s in (eng, kor, chn)):
                raise ValueError("설명이 모두 비어 있습니다. 수식이면 Excel에서 재계산 후 저장하세요.")
            device = f"{area}{address}_{bit}"
            if device in devices:
                raise ValueError(f"{devices[device]}행과 주소 중복 ({device})")
            devices[device] = n
            ids[alarm_id] += 1
            if eng.strip() and not (kor.strip() or chn.strip()):
                g, h, i = columns.upper().split()[3:6]
                warnings.append(f"{sheet.title} {n}행 — ENG({g}{n})만 입력됨. "
                                f"KOR({h}{n}), CHN({i}{n}) 누락. ALTX는 빈 값입니다.")
            if HAN.search(chn):
                has_chinese = True
            ET.SubElement(root, "Alarm", ALID=alarm_id, ALCD=CODES[code],
                          SECS_SubEQ="0", ALTX=chn if chn.strip() else kor if kor.strip() else "",
                          **({"NameEng": eng} if eng.strip() else {}), EQAlarmID=device, DeviceAddr=device,
                          Description="", Available="TRUE")
        except AttributeError as exc:
            raise ValueError(f"{sheet.title} {n}행 — {error_detail(exc)}") from exc
        except ValueError as exc:
            raise ValueError(f"{sheet.title} {n}행 — {exc}") from exc
    if not len(root):
        raise ValueError("변환할 데이터가 없습니다.")
    encoding = "GB2312" if has_chinese else "EUC-KR"
    for alarm in root:
        n = devices[alarm.get("DeviceAddr")]
        for field in ("ALTX", "NameEng"):
            try:
                alarm.get(field, "").encode(encoding)
            except UnicodeEncodeError as error:
                warnings.append(f"{sheet.title} {n}행 — {field}의 ‘{error.object[error.start]}’ 등 "
                                f"{encoding} 범위 밖 문자는 XML 숫자 참조로 저장됩니다.")
    lines = [ET.tostring(e, encoding="unicode").removesuffix(" />") + "/>" for e in root]
    xml = f'<?xml version="1.0" encoding="{encoding}"?>\n<AlarmList>\n' + "\n".join(lines) + "\n</AlarmList>\n"
    ET.fromstring(xml)
    duplicates = [key for key, count in ids.items() if count > 1]
    return xml, len(lines), duplicates, warnings, blanks


def main():
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk
    from tkinter.scrolledtext import ScrolledText

    window = tk.Tk()
    window.title("TestProject  ·  Alarm XML v1.6.1")
    window.title("TestProject  ·  Alarm XML v1.7")
    panel = ttk.Frame(window, padding=16)
    panel.pack(fill="both", expand=True)
    source = tk.StringVar()
    start = tk.StringVar(value="4")
    columns = tk.StringVar(value=DEFAULT)
    literal_amp = tk.BooleanVar(value=True)
    include_blank = tk.BooleanVar(value=True)
    sheet = ttk.Combobox(panel, state="readonly", width=40)
    preview = ScrolledText(panel, height=14, width=85, wrap="char")

    def choose():
        path = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx")])
        if not path:
            return
        try:
            with closing(load_workbook(path, read_only=True)) as wb:
                sheet["values"] = wb.sheetnames
                sheet.current(0)
                source.set(path)
                preview.delete("1.0", "end")
        except Exception as exc:
            messagebox.showerror("파일 열기 실패", str(exc))

    def run(save=False):
        preview.delete("1.0", "end")
        try:
            if not source.get():
                raise ValueError("먼저 XLSX 파일을 선택하세요.")
            path = Path(source.get())
            with closing(load_workbook(path, read_only=True, data_only=True)) as wb:
                data, count, duplicates, warnings, blanks = convert(wb[sheet.get()], int(start.get()),
                                                  columns.get(), include_blank.get())
            encoding = xml_encoding(data)
            payload = encode_xml(data)
            if literal_amp.get() and "&amp;" in data:
                warnings.insert(0, "단독 &가 포함되어 표준 XML 파서에서 읽지 못할 수 있습니다.")
            data, payload = prepare_output(data, literal_amp.get())
            summary = f"{encoding}   총 {count}건"
            if duplicates:
                summary += "   중복 ALID 있음 (최대 10개 표시) " + ", ".join(duplicates[:10])
            if blanks:
                action = "포함" if include_blank.get() else "제외"
                summary += f"   사용여부 공백 {len(blanks)}건 {action}"
            if warnings:
                summary += f"   확인 필요 {len(warnings)}건"
            preview.insert("end", "\n".join([summary, *warnings, data[:5000]]))
            notice = "\n".join([summary, *warnings[:5]])
            if len(warnings) > 5:
                notice += "\n전체 목록은 미리보기에서 확인하세요."
            if not save:
                if warnings:
                    messagebox.showwarning("확인 필요", notice)
                return
            if (duplicates or warnings or blanks) and not messagebox.askyesno(
                    "저장 전 확인", notice + "\n현재 설정으로 저장할까요?", default="no"):
                return
            ext = ".xml"
            dest = filedialog.asksaveasfilename(initialdir=str(path.parent),
                initialfile=path.stem + "_alarms" + ext, defaultextension=ext,
                filetypes=[("Alarm", "*" + ext)])
            if dest:
                if Path(dest).suffix.lower() != ext:
                    raise ValueError(f"{ext} 확장자로 저장하세요.")
                Path(dest).write_bytes(payload)
                messagebox.showinfo("저장 완료", f"{encoding} · {count}건 저장\n{dest}")
        except Exception as exc:
            messagebox.showerror("변환 실패", error_detail(exc))

    ttk.Button(panel, text="XLSX 선택", command=choose).pack(anchor="w")
    ttk.Label(panel, textvariable=source, wraplength=620).pack(anchor="w")
    sheet.pack(anchor="w")
    for label, var in [("첫 데이터 행 번호", start), ("열 순서   " + "   ".join(FIELDS), columns)]:
        ttk.Label(panel, text=label).pack(anchor="w", pady=(10, 2))
        ttk.Entry(panel, textvariable=var, width=42).pack(anchor="w")
    ttk.Label(panel, text="자동 인코딩  ·  CHN에 한자 포함 시 GB2312, 그 외 EUC-KR").pack(anchor="w")
    ttk.Checkbutton(panel, text="사용여부 공백 행 포함 (X 또는 x는 항상 제외)",
                    variable=include_blank).pack(anchor="w")
    ttk.Checkbutton(panel, text="& 그대로 출력 (해제하면 표준 XML 형식)",
                    variable=literal_amp).pack(anchor="w")
    ttk.Button(panel, text="미리보기 (첫 5,000자)", command=run).pack(anchor="w", pady=6)
    preview.pack(fill="both", expand=True)
    ttk.Button(panel, text="현재 설정으로 변환 및 저장", command=lambda: run(True)).pack(pady=8)
    window.mainloop()


if __name__ == "__main__":
    main()