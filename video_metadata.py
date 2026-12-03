from pathlib import Path
from datetime import datetime
from collections import defaultdict
from zipfile import ZipFile, ZIP_DEFLATED
from xml.sax.saxutils import escape
import json
import re
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

# ================== 仅修改这里 ==================
BASE_DIR = Path(__file__).resolve().parent

ROOT_DIR = BASE_DIR / "data"
OUTPUT_DIR = BASE_DIR / "output"
# =================================================

VIDEO_EXTENSIONS = {'.mp4', '.avi', '.mov', '.mkv', '.flv', '.wmv', '.m4v', '.ts'}
TIME_FMT = '%Y%m%d%H%M%S'
HEADERS = [
    ('video_id', '视频编号'),
    ('workshop', '车间编号'),
    ('direction', '车间方位'),
    ('floor', '车间楼层'),
    ('camera', '监控点位'),
    ('start_time', '视频开始时间'),
    ('end_time', '视频结束时间'),
    ('video_link', '视频链接'),
]


def parse_folders(relative_dirs):
    """按 车间/方位/楼层/监控点 的顺序识别，允许缺失楼层等字段。"""
    result = {'workshop': '未知', 'direction': '未知', 'floor': '未知', 'camera': '未知'}
    directions = {'东', '西', '南', '北', '东北', '东南', '西北', '西南'}
    for name in relative_dirs:
        n = name.strip()
        if re.search(r'车间|号库|仓库', n) and result['workshop'] == '未知':
            result['workshop'] = n
        elif re.fullmatch(r'(?:地下)?(?:\d+|[一二三四五六七八九十]+)楼|B\d+|F\d+|负\d+层|\d+层', n, re.I):
            result['floor'] = n
        elif n in directions:
            result['direction'] = n
        elif re.search(r'监控点|摄像头|摄像机|机位|点位', n) and result['camera'] == '未知':
            result['camera'] = n

    # 兼容目录名称未包含关键词、但已经严格按规定四级组织的情况
    if len(relative_dirs) == 4:
        keys = ['workshop', 'direction', 'floor', 'camera']
        for key, name in zip(keys, relative_dirs):
            if result[key] == '未知':
                result[key] = name
    elif len(relative_dirs) == 3:
        # 如 三车间/东/IP监控点3，楼层缺失
        if result['workshop'] == '未知':
            result['workshop'] = relative_dirs[0]
        if result['camera'] == '未知':
            result['camera'] = relative_dirs[-1]
    return result


def parse_filename(file_path):
    """文件名格式：14位开始时间_14位结束时间_数字识别码.mp4"""
    match = re.fullmatch(r'(\d{14})_(\d{14})_(\d+)', file_path.stem)
    if not match:
        return '未知', '未知', '未知', False
    try:
        start = datetime.strptime(match.group(1), TIME_FMT)
        end = datetime.strptime(match.group(2), TIME_FMT)
        if end <= start:
            return match.group(3), '未知', '未知', False
        return match.group(3), start.strftime('%Y-%m-%d %H:%M:%S'), end.strftime('%Y-%m-%d %H:%M:%S'), True
    except ValueError:
        return match.group(3), '未知', '未知', False


def build_records(root):
    files = sorted((p for p in root.rglob('*') if p.is_file() and p.suffix.lower() in VIDEO_EXTENSIONS),
                   key=lambda p: str(p.relative_to(root)).casefold())
    counts = defaultdict(int)
    records = []
    for file in files:
        relative = file.relative_to(root)
        folders = parse_folders(relative.parts[:-1])
        source_id, start, end, ok = parse_filename(file)
        # 相同原始识别码：第一个保留原号，之后依次添加 _001、_002……
        if source_id != '未知':
            suffix_no = counts[source_id]
            video_id = source_id if suffix_no == 0 else f'{source_id}_{suffix_no:03d}'
            counts[source_id] += 1
        else:
            video_id = f'UNKNOWN_{len(records)+1:06d}'
        status = '完整' if ok and all(v != '未知' for v in folders.values()) else '信息缺失或异常'
        records.append({
            'video_id': video_id,
            'source_id': source_id,
            **folders,
            'start_time': start,
            'end_time': end,
            'file_name': file.name,
            'relative_path': str(relative),
            'video_path': str(file.resolve()),
            'status': status,
            'video_link': str(file.resolve()),
        })
    return records


def xml_text(value):
    # Excel XML 不允许部分控制字符
    value = re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', '', str(value if value is not None else ''))
    return escape(value)


def col_letter(n):
    value = ''
    while n:
        n, mod = divmod(n - 1, 26)
        value = chr(65 + mod) + value
    return value



def write_xlsx(records, filepath):
    """使用 openpyxl 生成 Excel，并添加本地视频超链接"""

    wb = Workbook()
    ws = wb.active
    ws.title = "视频数据汇总"

    # 1. 写入表头
    headers = [name for _, name in HEADERS]
    ws.append(headers)

    # 2. 设置表头样式
    for cell in ws[1]:
        cell.font = Font(
            bold=True,
            color="FFFFFF"
        )
        cell.fill = PatternFill(
            "solid",
            fgColor="164E63"
        )
        cell.alignment = Alignment(
            horizontal="center"
        )

    # 3. 写入每个视频的数据
    for r in records:

        row_values = [
            r.get(key, "未知")
            for key, _ in HEADERS
        ]

        ws.append(row_values)

        # 获取当前行最后一列（视频链接）
        cell = ws.cell(
            row=ws.max_row,
            column=len(HEADERS)
        )

        video_path = r.get("video_link")

        if video_path and video_path != "未知":

            # 使用真实的 Windows 本地路径
            # 创建 Excel 原生超链接
            cell.value = "打开视频"
            cell.hyperlink = video_path

            # 设置蓝色下划线
            cell.font = Font(
                color="0563C1",
                underline="single"
            )

    # 4. 设置列宽
    widths = [
        23, 17, 14, 14,
        20, 23, 23, 18
    ]

    for i, width in enumerate(widths, start=1):
        ws.column_dimensions[
            ws.cell(1, i).column_letter
        ].width = width

    # 5. 冻结表头
    ws.freeze_panes = "A2"

    # 6. 添加筛选功能
    ws.auto_filter.ref = ws.dimensions

    # 7. 保存 Excel
    wb.save(filepath)



def main():
    if not ROOT_DIR.is_dir():
        raise FileNotFoundError(f'视频根目录不存在：{ROOT_DIR}')
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    records = build_records(ROOT_DIR)
    summary = {
        'total_videos': len(records),
        'complete_videos': sum(r['status'] == '完整' for r in records),
        'incomplete_videos': sum(r['status'] != '完整' for r in records),
        'duplicate_source_ids': len(records) - len({r['source_id'] for r in records if r['source_id'] != '未知'})
                              - sum(r['source_id'] == '未知' for r in records),
    }
    data = {'root_dir': str(ROOT_DIR), 'tableHeader': {k: v for k, v in HEADERS},
            'summary': summary, 'records': records}
    json_path = OUTPUT_DIR / '视频数据汇总.json'
    excel_path = OUTPUT_DIR / '视频数据汇总.xlsx'
    json_path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding='utf-8')
    write_xlsx(records, excel_path)
    print('统计完成：', summary)
    print('JSON：', json_path)
    print('Excel：', excel_path)
    if summary['incomplete_videos']:
        print('提示：存在缺失字段的记录，请在 Excel 的“解析状态”列筛选检查。')


if __name__ == '__main__':
    main()
