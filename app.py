#!/usr/bin/env python3
"""
도장 생산계획 웹 앱
- 시스템 변수 관리
- 수요 데이터 관리 (엑셀 업로드)
- 생산계획 스케줄링
"""
import os
import io
from datetime import datetime, date
from flask import Flask, render_template, request, jsonify, send_file
from flask_sqlalchemy import SQLAlchemy
from collections import defaultdict

# .env 에서 ANTHROPIC_API_KEY 등 환경변수 로드 (있으면)
try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass

app = Flask(__name__)

# Database configuration
# 드라이버를 psycopg2로 명시(+psycopg2). 미지정 시 최신 SQLAlchemy가 psycopg3를
# 기본 선택해 'No module named psycopg'로 부팅 크래시 (psycopg2-binary만 설치됨).
database_url = os.environ.get('DATABASE_URL', 'sqlite:///paintplan.db')
if database_url.startswith('postgres://'):
    database_url = database_url.replace('postgres://', 'postgresql+psycopg2://', 1)
elif database_url.startswith('postgresql://'):
    database_url = database_url.replace('postgresql://', 'postgresql+psycopg2://', 1)

app.config['SQLALCHEMY_DATABASE_URI'] = database_url
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # 16MB max upload

db = SQLAlchemy(app)

# 전역 에러 핸들러 - 모든 에러를 JSON으로 반환
@app.errorhandler(Exception)
def handle_exception(e):
    import traceback
    return jsonify({
        'error': str(e),
        'traceback': traceback.format_exc()
    }), 500

@app.errorhandler(404)
def not_found(e):
    return jsonify({'error': 'Not found'}), 404

@app.errorhandler(500)
def server_error(e):
    return jsonify({'error': 'Internal server error', 'detail': str(e)}), 500

# ============================================
# Database Models
# ============================================

class SystemConfig(db.Model):
    """시스템 변수"""
    __tablename__ = 'system_config'
    id = db.Column(db.Integer, primary_key=True)
    key = db.Column(db.String(50), unique=True, nullable=False)
    value = db.Column(db.String(200), nullable=False)
    description = db.Column(db.String(200))
    updated_at = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)

class JigGroup(db.Model):
    """지그 그룹"""
    __tablename__ = 'jig_groups'
    id = db.Column(db.Integer, primary_key=True)
    code = db.Column(db.String(10), unique=True, nullable=False)  # A, B, B2, C, ...
    name = db.Column(db.String(100), nullable=False)
    max_jigs = db.Column(db.Integer, nullable=False)
    pcs_per_jig = db.Column(db.Integer, default=1)
    updated_at = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)

class Item(db.Model):
    """아이템 마스터"""
    __tablename__ = 'items'
    id = db.Column(db.Integer, primary_key=True)
    car_type = db.Column(db.String(50), nullable=False)  # 차종
    item_name = db.Column(db.String(50), nullable=False)  # 아이템
    detail = db.Column(db.String(50))  # 세부
    color = db.Column(db.String(20), nullable=False)  # 컬러
    jig_group = db.Column(db.String(10))  # 지그그룹
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    __table_args__ = (
        db.UniqueConstraint('car_type', 'item_name', 'detail', 'color', name='uq_item'),
    )

class DailyDemand(db.Model):
    """일별 수요"""
    __tablename__ = 'daily_demands'
    id = db.Column(db.Integer, primary_key=True)
    item_id = db.Column(db.Integer, db.ForeignKey('items.id'), nullable=False)
    demand_date = db.Column(db.Date, nullable=False)
    rotation = db.Column(db.Integer, nullable=False)  # 1-10
    quantity = db.Column(db.Integer, default=0)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    item = db.relationship('Item', backref='demands')

    __table_args__ = (
        db.UniqueConstraint('item_id', 'demand_date', 'rotation', name='uq_demand'),
    )

class Inventory(db.Model):
    """재고"""
    __tablename__ = 'inventory'
    id = db.Column(db.Integer, primary_key=True)
    item_id = db.Column(db.Integer, db.ForeignKey('items.id'), nullable=False)
    stock_date = db.Column(db.Date, nullable=False)
    quantity = db.Column(db.Integer, default=0)
    updated_at = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)

    item = db.relationship('Item', backref='inventory')

    __table_args__ = (
        db.UniqueConstraint('item_id', 'stock_date', name='uq_inventory'),
    )

# ============================================
# Default Configuration
# ============================================

DEFAULT_CONFIG = {
    'HANGERS': ('140', '컨베이어 총 행어 수'),
    'JIGS_PER_HANGER': ('2', '행어당 지그 수'),
    'ROTATIONS_PER_DAY': ('10', '일일 회전 수'),
    'JIG_BUDGET_DAY': ('150', '주간 지그교체 예산'),
    'JIG_BUDGET_NIGHT': ('150', '야간 지그교체 예산'),
    'COLOR_CHANGE_LOSS': ('6', '컬러교환 손실'),
}

DEFAULT_JIG_GROUPS = [
    ('A', 'THPE STD/LDT+SP3', 100, 1),
    ('B', 'NQ5 FRT (STD+XLINE)', 100, 1),
    ('B2', 'NQ5 FRT STD 전용', 50, 1),
    ('C', 'OV1', 80, 1),
    ('D', 'JX EV FRT', 100, 1),
    ('E', 'JX CROSS', 80, 1),
    ('F', 'JX EV RR', 50, 1),
    ('G', 'AX PE', 80, 1),
    ('H', 'THPE RR', 50, 2),
    ('I', 'NQ5 RR', 70, 1),
]

def init_db():
    """Initialize database with default values"""
    db.create_all()

    # Insert default config
    for key, (value, desc) in DEFAULT_CONFIG.items():
        existing = SystemConfig.query.filter_by(key=key).first()
        if not existing:
            db.session.add(SystemConfig(key=key, value=value, description=desc))

    # Insert default jig groups
    for code, name, max_jigs, pcs in DEFAULT_JIG_GROUPS:
        existing = JigGroup.query.filter_by(code=code).first()
        if not existing:
            db.session.add(JigGroup(code=code, name=name, max_jigs=max_jigs, pcs_per_jig=pcs))

    db.session.commit()

# ============================================
# Helper Functions
# ============================================

def get_config():
    """Get all config as dict"""
    configs = SystemConfig.query.all()
    return {c.key: int(c.value) if c.value.isdigit() else c.value for c in configs}

def get_jig_inventory():
    """Get jig groups as dict"""
    groups = JigGroup.query.all()
    return {g.code: {'name': g.name, 'max_jigs': g.max_jigs, 'pcs': g.pcs_per_jig} for g in groups}

def get_grp(ct, it, det=''):
    """아이템을 지그그룹에 배정"""
    ct = ct.upper().replace(' ','').replace('\n','')
    it = it.upper().replace(' ','').replace('\n','')
    det = det.upper().replace(' ','').replace('\n','') if det else ''

    if 'TH' in ct:
        if 'STD' in it or 'LDT' in it: return 'A'
        if 'RR' in it: return 'H'
    if 'OV' in ct: return 'C'
    if 'NQ5' in ct:
        if 'FRT' in it:
            if 'STD' in it or 'STD' in det:
                return 'B2'
            else:
                return 'B'
        return 'I'
    if 'SP3' in ct: return 'A'
    if 'JX' in ct:
        if 'CROSS' in it: return 'E'
        if 'RR' in it: return 'F'
        return 'D'
    if 'AX' in ct or 'PE' in ct: return 'G'
    return None

def load_data_from_db(demand_date):
    """DB에서 수요 데이터 로드"""
    from datetime import timedelta

    if isinstance(demand_date, str):
        demand_date = datetime.strptime(demand_date, '%Y-%m-%d').date()

    d1_date = demand_date + timedelta(days=1)
    d2_date = demand_date + timedelta(days=2)

    items = []
    all_items = Item.query.all()

    for item in all_items:
        inv = Inventory.query.filter_by(item_id=item.id, stock_date=demand_date).first()
        stk = inv.quantity if inv else 0

        def get_demands(target_date):
            demands = DailyDemand.query.filter_by(item_id=item.id, demand_date=target_date).order_by(DailyDemand.rotation).all()
            result = [0] * 10
            for d in demands:
                if 1 <= d.rotation <= 10:
                    result[d.rotation - 1] = d.quantity
            return result

        d0 = get_demands(demand_date)
        d1 = get_demands(d1_date)
        d2 = get_demands(d2_date)

        items.append({
            'ct': item.car_type,
            'it': item.item_name,
            'det': item.detail or '-',
            'clr': item.color,
            'stk': stk,
            'd0': d0, 'd0t': sum(d0),
            'd1': d1, 'd1t': sum(d1),
            'd2': d2, 'd2t': sum(d2),
            'grp': item.jig_group or get_grp(item.car_type, item.item_name, item.detail or ''),
            'cur': stk,
            'prod': [0] * 10,
            'prod1': [0] * 10,
            'prod2': [0] * 10
        })

    # 수요 있는 아이템만 포함 (재고 0이어도 수요 있으면 생산 필요)
    items = [x for x in items if x['d0t'] > 0 or x['d1t'] > 0 or x['d2t'] > 0 or x['stk'] > 0]
    return items

# ============================================
# Routes
# ============================================

@app.route('/')
def index():
    """메인 페이지"""
    return render_template('index.html')

@app.route('/api/config', methods=['GET'])
def api_get_config():
    """시스템 설정 조회"""
    configs = SystemConfig.query.all()
    return jsonify([{
        'key': c.key,
        'value': c.value,
        'description': c.description
    } for c in configs])

@app.route('/api/config', methods=['POST'])
def api_update_config():
    """시스템 설정 수정"""
    data = request.json
    for key, value in data.items():
        config = SystemConfig.query.filter_by(key=key).first()
        if config:
            config.value = str(value)
        else:
            db.session.add(SystemConfig(key=key, value=str(value)))
    db.session.commit()
    return jsonify({'success': True})

@app.route('/api/jig-groups', methods=['GET'])
def api_get_jig_groups():
    """지그그룹 조회"""
    groups = JigGroup.query.order_by(JigGroup.code).all()
    return jsonify([{
        'code': g.code,
        'name': g.name,
        'max_jigs': g.max_jigs,
        'max_hangers': g.max_jigs // 2,
        'pcs_per_jig': g.pcs_per_jig
    } for g in groups])

@app.route('/api/jig-groups', methods=['POST'])
def api_update_jig_group():
    """지그그룹 수정"""
    data = request.json
    group = JigGroup.query.filter_by(code=data['code']).first()
    if group:
        group.name = data.get('name', group.name)
        group.max_jigs = data.get('max_jigs', group.max_jigs)
        group.pcs_per_jig = data.get('pcs_per_jig', group.pcs_per_jig)
    else:
        db.session.add(JigGroup(
            code=data['code'],
            name=data['name'],
            max_jigs=data['max_jigs'],
            pcs_per_jig=data.get('pcs_per_jig', 1)
        ))
    db.session.commit()
    return jsonify({'success': True})

@app.route('/api/items', methods=['GET'])
def api_get_items():
    """아이템 목록 조회"""
    items = Item.query.order_by(Item.car_type, Item.item_name, Item.color).all()
    return jsonify([{
        'id': i.id,
        'car_type': i.car_type,
        'item_name': i.item_name,
        'detail': i.detail,
        'color': i.color,
        'jig_group': i.jig_group
    } for i in items])


@app.route('/api/items', methods=['POST'])
def api_add_item():
    """아이템 추가 (지그그룹 생략 시 차종/아이템으로 자동 추론)"""
    data = request.json or {}
    car_type = (data.get('car_type') or '').strip()
    item_name = (data.get('item_name') or '').strip()
    color = (data.get('color') or '').strip()
    detail = (data.get('detail') or '').strip()
    if not car_type or not item_name or not color:
        return jsonify({'error': '차종·아이템·컬러는 필수입니다.'}), 400
    jig_group = (data.get('jig_group') or '').strip() or get_grp(car_type, item_name, detail)
    # 중복 방지
    exists = Item.query.filter_by(car_type=car_type, item_name=item_name,
                                  detail=detail, color=color).first()
    if exists:
        return jsonify({'error': '이미 존재하는 아이템입니다.', 'id': exists.id}), 409
    item = Item(car_type=car_type, item_name=item_name, detail=detail,
                color=color, jig_group=jig_group)
    db.session.add(item)
    db.session.commit()
    return jsonify({'id': item.id, 'jig_group': jig_group, 'ok': True})


@app.route('/api/items/<int:item_id>', methods=['POST'])
def api_edit_item(item_id):
    """아이템 수정"""
    item = Item.query.get(item_id)
    if not item:
        return jsonify({'error': 'not found'}), 404
    data = request.json or {}
    for field in ('car_type', 'item_name', 'detail', 'color', 'jig_group'):
        if field in data and data[field] is not None:
            setattr(item, field, str(data[field]).strip())
    db.session.commit()
    return jsonify({'ok': True})


@app.route('/api/items/<int:item_id>', methods=['DELETE'])
def api_delete_item(item_id):
    """아이템 삭제 (관련 수요·재고도 함께 삭제)"""
    item = Item.query.get(item_id)
    if not item:
        return jsonify({'error': 'not found'}), 404
    DailyDemand.query.filter_by(item_id=item_id).delete()
    Inventory.query.filter_by(item_id=item_id).delete()
    db.session.delete(item)
    db.session.commit()
    return jsonify({'ok': True})


@app.route('/api/jig-groups/<code>', methods=['DELETE'])
def api_delete_jig_group(code):
    """지그그룹 삭제"""
    group = JigGroup.query.filter_by(code=code).first()
    if not group:
        return jsonify({'error': 'not found'}), 404
    db.session.delete(group)
    db.session.commit()
    return jsonify({'ok': True})


# ============================================
# 설정 자연어 편집 (자연어 → 설정 액션 JSON)
# ============================================
def _settings_context():
    configs = [{'key': c.key, 'value': c.value} for c in SystemConfig.query.all()]
    jigs = [{'code': g.code, 'name': g.name, 'max_jigs': g.max_jigs,
             'pcs_per_jig': g.pcs_per_jig} for g in JigGroup.query.order_by(JigGroup.code).all()]
    return configs, jigs


@app.route('/api/settings/nl/translate', methods=['POST'])
def api_settings_nl_translate():
    """자연어 → 설정 액션(JSON) 번역 + 검증. 적용하지 않고 미리보기만 반환."""
    from settings_translator import translate_settings, validate_actions, summarize_actions, SettingsError
    text = ((request.json or {}).get('text') or '').strip()
    if not text:
        return jsonify({'error': '지시문이 비어 있습니다.'}), 400
    configs, jigs = _settings_context()
    try:
        data = translate_settings(text, configs, jigs)
    except SettingsError as e:
        return jsonify({'error': f'번역 실패: {e}'}), 500
    actions = data.get('actions', [])
    try:
        validate_actions(actions)
    except SettingsError as e:
        return jsonify({'actions': actions, 'valid': False, 'error': f'검증 실패: {e}'}), 200
    return jsonify({'actions': actions, 'valid': True,
                    'summary': summarize_actions(actions), 'note': data.get('note', '')})


@app.route('/api/settings/nl/apply', methods=['POST'])
def api_settings_nl_apply():
    """승인된 설정 액션을 DB에 적용 (재검증 후)."""
    from settings_translator import validate_actions, SettingsError
    actions = (request.json or {}).get('actions', [])
    try:
        validate_actions(actions)
    except SettingsError as e:
        return jsonify({'error': f'검증 실패: {e}'}), 400

    applied, errors = [], []
    for a in actions:
        op = a['op']
        try:
            if op == 'set_config':
                key = str(a['key']).strip()
                cfg = SystemConfig.query.filter_by(key=key).first()
                if cfg:
                    cfg.value = str(a['value'])
                else:
                    db.session.add(SystemConfig(key=key, value=str(a['value'])))
                applied.append(f"설정 {key}={a['value']}")
            elif op in ('update_jig', 'add_jig'):
                code = str(a['code']).strip()
                g = JigGroup.query.filter_by(code=code).first()
                if g:
                    if 'name' in a: g.name = str(a['name'])
                    if 'max_jigs' in a: g.max_jigs = int(a['max_jigs'])
                    if 'pcs_per_jig' in a: g.pcs_per_jig = int(a['pcs_per_jig'])
                else:
                    db.session.add(JigGroup(code=code, name=str(a.get('name', code)),
                                            max_jigs=int(a.get('max_jigs', 0)),
                                            pcs_per_jig=int(a.get('pcs_per_jig', 1))))
                applied.append(f"지그 {code}")
            elif op == 'delete_jig':
                g = JigGroup.query.filter_by(code=str(a['code']).strip()).first()
                if g:
                    db.session.delete(g)
                applied.append(f"지그삭제 {a['code']}")
            elif op == 'add_item':
                ct = str(a['car_type']).strip(); it = str(a['item_name']).strip()
                clr = str(a['color']).strip(); det = str(a.get('detail', '')).strip()
                grp = str(a.get('jig_group', '')).strip() or get_grp(ct, it, det)
                if not Item.query.filter_by(car_type=ct, item_name=it, detail=det, color=clr).first():
                    db.session.add(Item(car_type=ct, item_name=it, detail=det, color=clr, jig_group=grp))
                applied.append(f"아이템추가 {ct}/{it}/{clr}")
            elif op == 'delete_item':
                q = Item.query.filter_by(car_type=str(a['car_type']).strip(),
                                         item_name=str(a['item_name']).strip(),
                                         color=str(a['color']).strip())
                if a.get('detail'):
                    q = q.filter_by(detail=str(a['detail']).strip())
                for item in q.all():
                    DailyDemand.query.filter_by(item_id=item.id).delete()
                    Inventory.query.filter_by(item_id=item.id).delete()
                    db.session.delete(item)
                applied.append(f"아이템삭제 {a['car_type']}/{a['item_name']}/{a['color']}")
        except Exception as e:
            errors.append(f"{op}: {e}")
    db.session.commit()
    return jsonify({'ok': True, 'applied': applied, 'errors': errors})

@app.route('/api/demand/upload', methods=['POST'])
def api_upload_demand():
    """엑셀 파일로 수요 업로드"""
    if 'file' not in request.files:
        return jsonify({'error': 'No file uploaded'}), 400

    file = request.files['file']
    if not file.filename.endswith(('.xlsx', '.xls')):
        return jsonify({'error': 'Excel file required'}), 400

    demand_date = request.form.get('date')
    if not demand_date:
        return jsonify({'error': 'Date required'}), 400

    try:
        from datetime import timedelta
        import openpyxl

        base_date = datetime.strptime(demand_date, '%Y-%m-%d').date()
        demand_config = [
            (0, [22, 24, 26, 28, 30, 32, 34, 36, 38, 40]),   # D0
            (1, [43, 45, 47, 49, 51, 53, 55, 57, 59, 61]),   # D+1
            (2, [67, 69, 71, 73, 75, 77, 79, 81, 83, 85]),   # D+2
        ]
        target_dates = {off: base_date + timedelta(days=off) for off, _ in demand_config}

        # 1) 엑셀 파싱 (DB 접근 없음)
        wb = openpyxl.load_workbook(file, data_only=True)
        ws = wb.active
        parsed = []  # {key, jig_grp, demands:{(date,rot):qty}, stock}
        ct, it = None, None
        for r in range(8, 200):
            a, b, c, d, e, f = [ws.cell(r, i).value for i in range(1, 7)]
            if any(v and ('합계' in str(v) or '소계' in str(v)) for v in [b, d, e]):
                continue
            if a: ct = str(a).replace('\n', ' ').strip()
            if b: it = str(b).replace('\n', ' ').strip()
            if not ct or not it:
                continue
            clr = str(f).replace('\n', '').strip() if f else ''
            if not clr or clr == 'None':
                continue
            det = str(c).replace('\n', ' ').strip() if c else ''
            if not det or det == 'None':
                det = ''
            demands = {}
            for day_offset, cols in demand_config:
                td = target_dates[day_offset]
                for rot, col in enumerate(cols, 1):
                    qv = ws.cell(r, col).value
                    demands[(td, rot)] = int(qv) if isinstance(qv, (int, float)) else 0
            g, h = ws.cell(r, 7).value, ws.cell(r, 8).value
            stock = (int(g) if isinstance(g, (int, float)) else 0) + \
                    (int(h) if isinstance(h, (int, float)) else 0)
            parsed.append({'key': (ct, it, det, clr), 'jig_grp': get_grp(ct, it, det),
                           'demands': demands, 'stock': stock})
        wb.close()

        # 2) 기존 아이템 일괄 로드 + 신규 아이템 일괄 생성 (쿼리 1회)
        item_map = {(i.car_type, i.item_name, i.detail or '', i.color): i
                    for i in Item.query.all()}
        items_created = 0
        new_items = []
        for rec in parsed:
            if rec['key'] not in item_map:
                c_, i_, d_, clr_ = rec['key']
                obj = Item(car_type=c_, item_name=i_, detail=d_, color=clr_, jig_group=rec['jig_grp'])
                db.session.add(obj)
                item_map[rec['key']] = obj
                new_items.append(obj)
                items_created += 1
        if new_items:
            db.session.flush()  # ID 할당
        item_ids = {rec['key']: item_map[rec['key']].id for rec in parsed}
        all_ids = list(set(item_ids.values()))

        # 3) 기존 수요/재고 일괄 로드 (쿼리 각 1회)
        dates = list(target_dates.values())
        demand_map, inv_map = {}, {}
        if all_ids:
            for dd in DailyDemand.query.filter(
                    DailyDemand.item_id.in_(all_ids),
                    DailyDemand.demand_date.in_(dates)).all():
                demand_map[(dd.item_id, dd.demand_date, dd.rotation)] = dd
            for iv in Inventory.query.filter(
                    Inventory.item_id.in_(all_ids),
                    Inventory.stock_date == base_date).all():
                inv_map[iv.item_id] = iv

        # 4) 메모리 상에서 업서트 → 신규는 bulk add
        demands_created = 0
        to_add = []
        for rec in parsed:
            iid = item_ids[rec['key']]
            for (td, rot), qty in rec['demands'].items():
                existing = demand_map.get((iid, td, rot))
                if existing:
                    existing.quantity = qty
                else:
                    nd = DailyDemand(item_id=iid, demand_date=td, rotation=rot, quantity=qty)
                    to_add.append(nd)
                    demand_map[(iid, td, rot)] = nd
                    demands_created += 1
            inv = inv_map.get(iid)
            if inv:
                inv.quantity = rec['stock']
            else:
                niv = Inventory(item_id=iid, stock_date=base_date, quantity=rec['stock'])
                to_add.append(niv)
                inv_map[iid] = niv
        if to_add:
            db.session.add_all(to_add)

        db.session.commit()
        return jsonify({
            'success': True,
            'items_created': items_created,
            'demands_created': demands_created
        })

    except Exception as e:
        db.session.rollback()
        import traceback
        traceback.print_exc()
        return jsonify({'error': str(e)}), 500

@app.route('/api/demand/dates', methods=['GET'])
def api_get_demand_dates():
    """저장된 수요 날짜 목록 조회"""
    # DailyDemand에서 고유 날짜 목록 조회 (최신순)
    dates = db.session.query(DailyDemand.demand_date).distinct().order_by(DailyDemand.demand_date.desc()).all()

    result = []
    for (d,) in dates:
        # 각 날짜별 아이템 수와 총 수요량 계산
        stats = db.session.query(
            db.func.count(db.func.distinct(DailyDemand.item_id)),
            db.func.sum(DailyDemand.quantity)
        ).filter(DailyDemand.demand_date == d).first()

        result.append({
            'date': d.strftime('%Y-%m-%d'),
            'item_count': stats[0] or 0,
            'total_demand': stats[1] or 0
        })

    return jsonify(result)

@app.route('/api/demand', methods=['GET'])
def api_get_demand():
    """수요 데이터 조회 (D0, D+1, D+2 전체)"""
    from datetime import timedelta

    demand_date = request.args.get('date')
    if not demand_date:
        return jsonify({'error': 'Date required'}), 400

    base_date = datetime.strptime(demand_date, '%Y-%m-%d').date()
    d1_date = base_date + timedelta(days=1)
    d2_date = base_date + timedelta(days=2)

    # 모든 아이템 조회
    all_items = Item.query.all()
    result = []

    for item in all_items:
        # 재고
        inv = Inventory.query.filter_by(item_id=item.id, stock_date=base_date).first()
        stk = inv.quantity if inv else 0

        # D0, D+1, D+2 수요
        def get_demands(target_date):
            demands = DailyDemand.query.filter_by(
                item_id=item.id, demand_date=target_date
            ).order_by(DailyDemand.rotation).all()
            result = [0] * 10
            for d in demands:
                if 1 <= d.rotation <= 10:
                    result[d.rotation - 1] = d.quantity
            return result

        d0 = get_demands(base_date)
        d1 = get_demands(d1_date)
        d2 = get_demands(d2_date)

        # 수요가 하나라도 있거나 재고가 있는 아이템만
        if sum(d0) > 0 or sum(d1) > 0 or sum(d2) > 0 or stk > 0:
            result.append({
                'car_type': item.car_type,
                'item_name': item.item_name,
                'detail': item.detail,
                'color': item.color,
                'jig_group': item.jig_group,
                'stock': stk,
                'd0': d0, 'd0_total': sum(d0),
                'd1': d1, 'd1_total': sum(d1),
                'd2': d2, 'd2_total': sum(d2)
            })

    return jsonify(result)

# 스케줄 결과 캐시 (리포트에서 재사용)
_schedule_cache = {}

@app.route('/api/schedule', methods=['POST'])
def api_schedule():
    """스케줄링 실행 (알고리즘 선택 가능)"""
    global _schedule_cache
    data = request.json
    demand_date = data.get('date')
    algorithm = data.get('algorithm', 'heuristic')

    if not demand_date:
        return jsonify({'error': 'Date required'}), 400

    try:
        from schedulers import run_scheduler
        items = load_data_from_db(demand_date)

        if not items:
            return jsonify({'error': f'데이터 없음: {demand_date}'}), 400

        result = run_scheduler(items, algorithm)

        # 결과 검증
        if result is None:
            return jsonify({'error': 'run_scheduler가 None 반환'}), 500
        if not isinstance(result, dict):
            return jsonify({'error': f'결과가 dict 아님: {type(result)}'}), 500

        # 결과 캐시 (리포트용)
        cache_key = f"{demand_date}_{algorithm}"
        _schedule_cache[cache_key] = {'items': items, 'result': result}

        return jsonify(result)
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({'error': str(e)}), 500

# ============================================
# 커스텀 제약 (자연어 → 코드, C 방식)
# ============================================
@app.route('/api/constraints', methods=['GET'])
def api_list_constraints():
    """저장된 커스텀 제약 목록."""
    from constraint_translator import load_constraints
    return jsonify(load_constraints())


@app.route('/api/constraints/translate', methods=['POST'])
def api_translate_constraint():
    """자연어 → 제약코드 번역 + AST 검증 + (선택) 실행가능성 테스트.
    저장하지 않고 미리보기만 반환한다 (사람 승인 게이트)."""
    from constraint_translator import (translate, validate_ast, ValidationError,
                                        set_preview, clear_preview)
    data = request.json or {}
    text = (data.get('text') or '').strip()
    demand_date = data.get('date')
    kind = data.get('kind', 'constraint')
    if kind not in ('constraint', 'transform'):
        kind = 'constraint'
    fn_name = 'transform' if kind == 'transform' else 'constraint'
    if not text:
        return jsonify({'error': '지시문이 비어 있습니다.'}), 400

    # 1. 번역
    try:
        code = translate(text, kind=kind)
    except RuntimeError as e:
        return jsonify({'error': f'번역 실패: {e}'}), 500

    # 2. AST 검증
    try:
        validate_ast(code, fn_name=fn_name)
    except ValidationError as e:
        return jsonify({'code': code, 'valid': False, 'kind': kind,
                        'error': f'안전성 검증 실패: {e}'}), 200

    result = {'code': code, 'valid': True, 'kind': kind,
              'feasible': None, 'feasible_msg': ''}

    # 3. 실행가능성 테스트 (날짜가 주어지면) — 제약/후처리 모두 solver 1회 돌려 확인
    if demand_date:
        try:
            from schedulers import schedule_mip
            items = load_data_from_db(demand_date)
            if items:
                set_preview(code, kind=kind)
                try:
                    res = schedule_mip(items)
                finally:
                    clear_preview()
                if isinstance(res, dict) and res.get('error'):
                    result['feasible'] = False
                    result['feasible_msg'] = res['error']
                else:
                    warns = res.get('feasibility_warnings') or []
                    if kind == 'transform' and warns:
                        result['feasible'] = False
                        result['feasible_msg'] = '후처리 후 재고부족 발생: ' + ' / '.join(warns[:5])
                    else:
                        result['feasible'] = True
                        result['feasible_msg'] = '실행가능: 해를 찾았습니다.'
            else:
                result['feasible_msg'] = f'{demand_date} 데이터 없음 — 실행가능성 미검증'
        except Exception as e:
            result['feasible'] = False
            result['feasible_msg'] = f'테스트 오류: {e}'

    return jsonify(result)


@app.route('/api/constraints', methods=['POST'])
def api_save_constraint():
    """승인된 제약을 저장 (재검증 후)."""
    from constraint_translator import (load_constraints, save_constraints,
                                        validate_ast, ValidationError)
    data = request.json or {}
    text = (data.get('text') or '').strip()
    code = (data.get('code') or '').strip()
    kind = data.get('kind', 'constraint')
    if kind not in ('constraint', 'transform'):
        kind = 'constraint'
    fn_name = 'transform' if kind == 'transform' else 'constraint'
    if not text or not code:
        return jsonify({'error': 'text와 code가 필요합니다.'}), 400
    try:
        validate_ast(code, fn_name=fn_name)
    except ValidationError as e:
        return jsonify({'error': f'안전성 검증 실패: {e}'}), 400

    constraints = load_constraints()
    new_id = max([c.get('id', 0) for c in constraints], default=0) + 1
    constraints.append({'id': new_id, 'text': text, 'code': code,
                        'kind': kind, 'enabled': True})
    save_constraints(constraints)
    return jsonify({'id': new_id, 'ok': True})


@app.route('/api/constraints/<int:cid>/toggle', methods=['POST'])
def api_toggle_constraint(cid):
    from constraint_translator import load_constraints, save_constraints
    constraints = load_constraints()
    for c in constraints:
        if c.get('id') == cid:
            c['enabled'] = not c.get('enabled', True)
            save_constraints(constraints)
            return jsonify({'id': cid, 'enabled': c['enabled']})
    return jsonify({'error': 'not found'}), 404


@app.route('/api/constraints/<int:cid>', methods=['DELETE'])
def api_delete_constraint(cid):
    from constraint_translator import load_constraints, save_constraints
    constraints = load_constraints()
    new_list = [c for c in constraints if c.get('id') != cid]
    if len(new_list) == len(constraints):
        return jsonify({'error': 'not found'}), 404
    save_constraints(new_list)
    return jsonify({'ok': True})


@app.route('/api/report', methods=['GET'])
def api_report():
    """HTML 리포트 생성 (캐시된 결과 사용)"""
    demand_date = request.args.get('date')
    algorithm = request.args.get('algorithm', 'heuristic')

    if not demand_date:
        return jsonify({'error': 'Date required'}), 400

    try:
        from generate_report import generate_html_report

        # 캐시에서 결과 조회
        cache_key = f"{demand_date}_{algorithm}"
        if cache_key in _schedule_cache:
            cached = _schedule_cache[cache_key]
            items = cached['items']
            result = cached['result']
        else:
            # 캐시 없으면 스케줄링 실행
            from schedulers import run_scheduler
            items = load_data_from_db(demand_date)
            result = run_scheduler(items, algorithm)
            _schedule_cache[cache_key] = {'items': items, 'result': result}

        html = generate_html_report(items, result)
        return html, 200, {'Content-Type': 'text/html; charset=utf-8'}
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({'error': str(e)}), 500

# ============================================
# DB 관리
# ============================================

@app.route('/api/db/reset', methods=['POST'])
def api_reset_db():
    """DB 초기화 (모든 데이터 삭제)"""
    try:
        DailyDemand.query.delete()
        Inventory.query.delete()
        Item.query.delete()
        db.session.commit()
        return jsonify({'success': True, 'message': 'DB 초기화 완료'})
    except Exception as e:
        db.session.rollback()
        return jsonify({'error': str(e)}), 500

@app.route('/api/db/status', methods=['GET'])
def api_db_status():
    """DB 상태 확인"""
    try:
        items = Item.query.count()
        demands = DailyDemand.query.count()
        inventories = Inventory.query.count()
        return jsonify({
            'items': items,
            'demands': demands,
            'inventories': inventories
        })
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/api/test/ortools', methods=['GET'])
def api_test_ortools():
    """OR-Tools 설치 테스트"""
    try:
        from ortools.linear_solver import pywraplp
        solver = pywraplp.Solver.CreateSolver('SCIP')
        if solver:
            return jsonify({'status': 'OK', 'solver': 'SCIP'})
        solver = pywraplp.Solver.CreateSolver('CBC')
        if solver:
            return jsonify({'status': 'OK', 'solver': 'CBC'})
        return jsonify({'status': 'ERROR', 'message': 'No solver available'})
    except ImportError as e:
        return jsonify({'status': 'ERROR', 'message': f'Import failed: {e}'})
    except Exception as e:
        return jsonify({'status': 'ERROR', 'message': str(e)})

# ============================================
# Main
# ============================================

@app.before_request
def ensure_db():
    """첫 요청 시 DB 초기화"""
    if not hasattr(app, '_db_initialized'):
        init_db()
        app._db_initialized = True

if __name__ == '__main__':
    with app.app_context():
        init_db()
    port = int(os.environ.get('PORT', 5002))
    app.run(host='0.0.0.0', port=port, debug=True)
