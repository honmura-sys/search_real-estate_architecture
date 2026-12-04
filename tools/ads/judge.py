# 広告文の規制の一次判定（機械的なチェック）。最終判断は広告主または専門家。
#  不動産・住宅：不動産の表示に関する公正競争規約（特定用語・二重価格・おとり広告になりやすい表現）
#  採用：男女雇用機会均等法（性別）、労働施策総合推進法（年齢）、職業安定法（的確表示）
import json, re
RE = {
 '特定用語（合理的な根拠がないと使えない）': r'完全|完ぺき|完璧|絶対|万全|日本一|日本初|業界一|No\.?1|ナンバーワン|超[^え]|当社だけ|抜群|特選|厳選|最高|最上級|極(?!力)|最高峰',
 '価格の表現（根拠が要る）': r'買得|掘出|格安|投売|破格|特安|激安|バーゲン|安値|値下げ|旧価格|より\d+万円',
 '売り切り・限定の表現（事実と合っているか確認）': r'残りわずか|ラスト|最終|先着|限定\d|完売間近',
}
JOB = {
 '性別を限る表現（均等法）': r'男性(限定|のみ|募集)|女性(限定|のみ)|主婦(限定|のみ)|営業マン|職人さん募集（男',
 '年齢を限る表現（労働施策総合推進法）': r'\d{2}歳(まで|以下|未満)|\d{2}代(まで|限定|のみ)',
 '条件の誇張（職業安定法の的確表示）': r'誰でも|必ず稼げ|絶対|高収入保証|月収\d+万円以上確約',
}
def judge(text, kind):
    rules = JOB if kind == '採用' else RE
    hits = [f"{k}：{'・'.join(sorted(set(m.group(0) for m in re.finditer(p, text))))}" for k, p in rules.items() if re.search(p, text)]
    if kind != '採用' and re.search(r'徒歩\d', text): hits.append('確認：徒歩分数は80m=1分で計算しているか（規約）')
    return ('確認が必要な表現あり' if any(not h.startswith('確認：') for h in hits) else '目立った問題表現なし'), hits
if __name__ == '__main__':
    M = json.load(open('tools/data/meta.json'))
    res = []
    for r in M['all']:
        kind = '採用' if r[1] == '採用' else ('住まい' if r[0] in ('不動産（マンション）','住宅','不動産（売買・賃貸）','リフォーム・解体') else None)
        if not kind: continue
        v, h = judge(r[5], kind); res.append({'業種': r[0], '目的': r[1], '広告主': r[2], '地元': r[3], '判定': v, '指摘': h, 'リンク': r[6]})
    loc = json.load(open('data/ads/ad_details.json'))['ads']
    target = []
    for i, a in loc.items():
        v, h = judge(a.get('body',''), '住まい'); target.append({'id': i, '広告主': a['advertiser'], '判定': v, '指摘': h, '本文': a.get('body','')[:120]})
    json.dump({'all': res, 'targets': target}, open('data/ads/judged.json', 'w'), ensure_ascii=False, indent=1)
    from collections import Counter
    print(Counter((x['目的']=='採用', x['判定']) for x in res))
    for x in res:
        if x['判定'] != '目立った問題表現なし' and x['地元']=='○': print('地元', x['広告主'], x['指摘'])
    seen=set()
    for t in target:
        k=(t['広告主'],t['本文'][:40])
        if k in seen: continue
        seen.add(k); print('T', t['広告主'], t['判定'], t['指摘'], '|', t['本文'][:60])
