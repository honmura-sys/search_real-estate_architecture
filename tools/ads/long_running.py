# Meta広告_全件（2026年12月4日時点で配信中）を、配信日数で「長く続く（180日以上）」と「新しい（60日未満）」に分け、
# 訴求の言葉が出てくる割合を比べる。医療（search_medical）の分析と同じやり方。
import json, re, datetime as dt
M = json.load(open('tools/data/meta.json'))
D0 = dt.date(2026, 12, 4)
CATS = {
 '採用': {
  '休み（週休2日・年間休日・土日）': r'週休|年間休日|土日|休日',
  '給与・賞与（月給・年収・万円）': r'月給|年収|日給|賞与|ボーナス|昇給|万円',
  '未経験・資格・育成': r'未経験|資格|研修|育成|教育',
  '地元・転勤なし': r'転勤なし|地元|Uターン|Ｕターン|地域',
  '仕事の中身（何をつくるか・実績）': r'施工実績|手がけ|手掛け|地図に残|街を|まちを|まちづくり|建物|インフラ|道路|橋',
  '人・雰囲気（社員・先輩）': r'社員|先輩|雰囲気|アットホーム|仲間|チーム',
  '若手・年齢': r'20代|30代|若手|若い',
  '女性': r'女性',
  '応募のしやすさ（見学・説明会・LINE・面接）': r'見学|説明会|LINE|面接|カジュアル|気軽|応募',
 },
 '住まい': {
  '駅からの近さ': r'駅徒歩|駅.{0,4}徒歩|徒歩\d|駅近|駅まで',
  '駐車場': r'駐車場|平面駐車|駐車',
  '学校・子育て': r'小学校|中学校|学校|子育て|お子',
  '価格・支払い（万円・月々・家賃並み）': r'万円|月々|家賃|ローン',
  '眺望・南向き・角住戸': r'眺望|南向き|角住戸|角部屋|日当たり',
  '設備・セキュリティ・共用施設': r'セキュリティ|顔認証|ラウンジ|宅配|床暖|食洗|共用|ジム|スタディ',
  '性能（断熱・耐震・ZEH・省エネ）': r'断熱|耐震|ZEH|省エネ|高性能|長期優良',
  '来場予約・見学会・相談会': r'来場|予約|見学会|相談会|モデルルーム|モデルハウス|内覧',
  '特典・キャンペーン・限定': r'特典|プレゼント|キャンペーン|QUO|限定|今だけ|先着',
  '補助金・減税': r'補助金|減税|給付',
 }}
def days(r):
    try: return (D0 - dt.datetime.strptime(r[4], '%Y/%m/%d').date()).days
    except: return None
groups = {
 '採用（建設・その他の採用広告）': ('採用', [r for r in M['all'] if r[1] == '採用' and r[0] in ('建設','その他','造船','住宅','リフォーム・解体')]),
 '不動産（マンション）': ('住まい', [r for r in M['all'] if r[0] == '不動産（マンション）' and r[1] != '採用']),
 '住宅（注文住宅・建売）': ('住まい', [r for r in M['all'] if r[0] == '住宅' and r[1] != '採用']),
}
out = {}
for g, (c, rows) in groups.items():
    rows = [r for r in rows if days(r) is not None]
    L = [r for r in rows if days(r) >= 180]; N = [r for r in rows if days(r) < 60]
    ds = sorted(days(r) for r in rows); med = ds[len(ds)//2] if ds else 0
    tab = []
    for name, pat in CATS[c].items():
        pl = sum(bool(re.search(pat, r[5])) for r in L) / len(L) * 100 if L else 0
        pn = sum(bool(re.search(pat, r[5])) for r in N) / len(N) * 100 if N else 0
        tab.append((name, round(pl), round(pn)))
    out[g] = {'total': len(rows), 'median_days': med, 'long': len(L), 'new': len(N), 'table': tab,
              'longest': sorted(([days(r), r[2], r[3], r[5][:80]] for r in L), reverse=True)[:5]}
json.dump(out, open('data/ads/long_running.json', 'w'), ensure_ascii=False, indent=1)
for g, v in out.items():
    print(f"## {g}: {v['total']}件 中央値{v['median_days']}日 長く続く{v['long']}件 新しい{v['new']}件")
    for t in v['table']: print('  ', t)
    for l in v['longest']: print('   longest', l)
