from http.server import BaseHTTPRequestHandler
import json, base64, io
import openpyxl
from openpyxl.styles import PatternFill, Font

# 테마 색상 → RGB 변환 테이블
THEME_COLORS = {
    0: 'FFFFFF', 1: '000000', 2: 'E7E6E6', 3: '44546A',
    4: '4472C4', 5: 'ED7D31', 6: 'A9D18E', 7: 'BDD7EE',
    8: '8EA9C1', 9: 'F4B183',
}

def resolve_color(color):
    if color is None: return None
    if color.type == 'rgb' and color.rgb not in ('00000000', '000000'): return color.rgb
    if color.type == 'theme':
        base = THEME_COLORS.get(color.theme, 'FFFFFF')
        tint = getattr(color, 'tint', 0) or 0
        if tint != 0:
            r, g, b = int(base[0:2],16), int(base[2:4],16), int(base[4:6],16)
            if tint > 0:
                r = int(r+(255-r)*tint); g = int(g+(255-g)*tint); b = int(b+(255-b)*tint)
            else:
                r = int(r*(1+tint)); g = int(g*(1+tint)); b = int(b*(1+tint))
            base = f"{min(255,r):02X}{min(255,g):02X}{min(255,b):02X}"
        return 'FF' + base
    return None

def convert_theme_colors(wb):
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        for row in ws.iter_rows():
            for cell in row:
                if cell.fill and hasattr(cell.fill, 'fgColor') and cell.fill.fgColor.type == 'theme':
                    rgb = resolve_color(cell.fill.fgColor)
                    if rgb:
                        cell.fill = PatternFill(patternType='solid', fgColor=rgb, bgColor=rgb)
                if cell.font and cell.font.color and cell.font.color.type == 'theme':
                    rgb = resolve_color(cell.font.color)
                    if rgb:
                        old = cell.font
                        cell.font = Font(name=old.name, size=old.size, bold=old.bold,
                                        italic=old.italic, underline=old.underline, color=rgb)
    return wb

class handler(BaseHTTPRequestHandler):

    def do_OPTIONS(self):
        self.send_response(200)
        self.send_header('Access-Control-Allow-Origin', '*')
        self.send_header('Access-Control-Allow-Methods', 'POST, OPTIONS')
        self.send_header('Access-Control-Allow-Headers', 'Content-Type, Authorization, apikey')
        self.end_headers()

    def do_POST(self):
        try:
            length = int(self.headers.get('Content-Length', 0))
            data = json.loads(self.rfile.read(length))

            xlsx_bytes = base64.b64decode(data.get('templateB64', ''))
            sku_row_map = data.get('skuRowMap', {})
            quantities = data.get('quantities', {})
            date_label = data.get('dateLabel', '')

            # 파일 로드
            wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes))

            # 테마 색상 → RGB 변환 (원본/RGB변환 모두 대응)
            wb = convert_theme_colors(wb)

            ws = wb.active

            # 작성일자
            if date_label:
                ws['D3'] = date_label

            # 품목별 수량
            for item_id, row_num in sku_row_map.items():
                qty = quantities.get(item_id)
                if qty and float(qty) > 0:
                    ws[f'I{int(row_num)}'] = float(qty)

            # 저장
            out = io.BytesIO()
            wb.save(out)
            result_b64 = base64.b64encode(out.getvalue()).decode('utf-8')

            self._respond(200, {'fileB64': result_b64})
        except Exception as e:
            self._respond(500, {'error': str(e)})

    def _respond(self, code, body):
        payload = json.dumps(body).encode('utf-8')
        self.send_response(code)
        self.send_header('Content-Type', 'application/json')
        self.send_header('Access-Control-Allow-Origin', '*')
        self.send_header('Content-Length', str(len(payload)))
        self.end_headers()
        self.wfile.write(payload)
