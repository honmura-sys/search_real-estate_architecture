import os, sys
HERE=os.path.dirname(os.path.abspath(__file__)); ROOT=os.path.dirname(HERE); sys.path.insert(0,os.path.join(HERE,"data"))
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

F="Arial"
wb=Workbook()
ws=wb.active; ws.title="ターゲット一覧"

media=["マイナビ","リクナビ","キャリタス","キャリアマップ","転職サイト","国の説明会・面接会"]
head=["No","優先","業種","会社名","所在地","①お金がある（根拠）","②困りごと","③動き・採用の出し方メモ"]+media+["掲載媒体数","提案の切り口","想定媒体","次に確認すること","出典","ステータス","担当","営業メモ"]

O="○"
rows=[
# 造船
["高","造船","内海造船","尾道市（瀬戸田・因島）",
 "国の供給確保計画に認定。2034年度までに111億円の設備投資（助成最大43億円）。瀬戸田工場でクレーン2基・27億円（2028年3月完了予定）",
 "建造能力を増やす＝現場の人手がさらに必要",
 "マイナビ（2026/8/7更新）で「セミナー→内々定まで最短2週間」と打ち出し。高卒求人票向けの企業PRも国の場に提出",
 [O,"",O,"","",O],
 "「造船所が大きく増産投資」という前向きな話題を、高校生・保護者が通る駅で見せる。工場のある島しょ部（因島・瀬戸田）方面への通学路線を意識",
 "尾道駅・三原駅・福山駅の駅看板／ポスター、車内広告",
 "高卒採用人数、Instagram等SNSの有無、採用窓口の担当部署",
 "https://www.logi-today.com/999607 ／ https://job.mynavi.jp/27/pc/search/corp58162/outline.html ／ https://jakunen-hiroshima.mhlw.go.jp/setsumeiHS/pdf/companypr_fukuyama_38naikaizosen.pdf"],
["高","造船","尾道造船","尾道市山波町",
 "売上約560億円（2025年度）・従業員426名（2026年4月）とする資料あり ※会社名の取り違えがないか要確認",
 "技能職社員が約6割。育休取得率100%など働きやすさを訴求している＝人集めに力を入れている",
 "マイナビ（28卒）・キャリタスに掲載。国の若者向け企業PRにも出展",
 [O,"",O,"","",O],
 "「尾道で最大級の造船所」の働きやすさ（育休100%等）を、本社に近い尾道駅で保護者にも届ける",
 "尾道駅・東尾道駅のポスター／看板",
 "売上・人数の出典を公式資料で確認、高卒採用の有無と人数",
 "https://job.mynavi.jp/28/pc/search/corp51214/outline.html ／ https://job.career-tasu.jp/corp/00092672/ ／ https://www.mlit.go.jp/common/001415122.pdf"],
["中〜高","造船","常石造船","福山市沼隈町",
 "国内建造量4位（グループ含む・2025年）。従業員847名（単体）。大卒初任給28万円",
 "採用人数が多く、大卒中心。高校生の保護者向けイベント「オヤカク」にも参加（2025年3月）＝高卒にも手を広げたい",
 "マイナビ・リクナビ・キャリタスすべてに掲載。採用にかなりお金をかけている",
 [O,O,O,"","",""],
 "大手で採用広報は充実。福山駅など人の多い場所での知名度づくり、高校生の保護者向け訴求が切り口",
 "福山駅の大型看板・デジタルサイネージ",
 "広告会社が入っているか（窓口は直接か代理店か）、高卒採用の方針",
 "https://job.mynavi.jp/28/pc/search/corp51226/outline.html ／ https://job.career-tasu.jp/corp/00004633/ ／ https://www.logi-today.com/741706"],
["中","造船","向島ドック","尾道市向島町",
 "要確認",
 "配管・鉄工・エンジン整備などの技能職を繰り返し中途募集（3〜5名）＝現場の人手が足りない",
 "マイナビ転職（2026/7で掲載終了）、国の合同面接会に出展",
 ["","","","",O,O],
 "中途の技能職向け。尾道駅など通勤者の目に触れる場所で「向島で働く」を訴求。費用の小さいポスターから",
 "尾道駅ポスター",
 "業績・規模、次の募集時期",
 "https://tenshoku.mynavi.jp/jobinfo-331574-5-3-1/ ／ https://hiroshima-jobfair2026.mhlw.go.jp/pdf/dock.pdf"],
# 建設
["高","建設","三洋工業","尾道市高須町（福山にも拠点）",
 "2026年5月に尾道市高須町で新社屋が完成（国の企業PR資料）",
 "毎年4〜7人を採用し続けている（R4〜R6）",
 "国の若者向け企業PRに出展。民間の就職サイトでの掲載は確認できず",
 ["","","","","",O],
 "新社屋完成の年。会社の名前を地域に広める広告と採用をセットで提案",
 "東尾道駅・尾道駅・福山駅のポスター／看板",
 "正式な本社所在地と事業内容、売上規模、採用サイトの有無",
 "https://jakunen-hiroshima.mhlw.go.jp/setsumeiHS/pdf/companypr_fukuyama_29sanyokougyou.pdf"],
["高","建設","HGCホールディングス","三原市新倉",
 "年間売上約74.6億円（2024年7月期）。従業員約240名（グループ）",
 "2027年度に5〜10名の採用予定（2026年度実績6名）。施工管理・住宅営業を募集",
 "キャリタスに掲載、中途はマイナビエージェント。県の「ひろしま就活サポーター」にも参加。住宅事業もあり、一般のお客さん向けの集客もしている",
 ["","",O,"",O,""],
 "採用と住宅の集客の2本立てで提案。三原駅を起点に、三原〜広島の住宅営業エリアも意識",
 "三原駅の看板・ポスター、車内広告",
 "住宅事業のブランド名、現在の広告の出し方",
 "https://job.career-tasu.jp/corp/10000106/ ／ https://www.pref.hiroshima.lg.jp/go-hiroshima-database-kigyo/go-data-01142.html ／ https://www.pref.hiroshima.lg.jp/site/hiroshima-uij/supporter-25.html"],
["中〜高","建設","三和鉄構建設","尾道市高須町",
 "要確認（建設・住宅・鉄構の3事業）",
 "27卒で建築施工管理3名・住宅営業1名を募集",
 "リクナビ・キャリアマップに掲載。国の企業PRにも出展。戸建住宅の集客もしている",
 ["",O,"",O,"",O],
 "採用＋戸建住宅の集客。地元（尾道・福山・三原）で転勤なしの働き方を訴求",
 "東尾道駅・尾道駅のポスター",
 "売上規模、住宅ブランド名",
 "https://job.rikunabi.com/selection/job_descriptions/4a5652e79765f690/ ／ https://www.careermap.jp/jobs/337612 ／ https://jakunen-hiroshima.mhlw.go.jp/setsumeiHS/pdf/companypr_fukuyama_44sanwa.pdf"],
["中〜高","建設","大和建設","福山市若松町",
 "創業1958年、資本金6,000万円、64名（2026年2月）。民間の建設工事が中心",
 "規模の割に新卒採用に取り組んでいる",
 "マイナビ2027に掲載＝小さな会社でも採用にお金を払っている",
 [O,"","","","",""],
 "福山駅で「福山の街をつくる会社」として名前を覚えてもらう",
 "福山駅ポスター",
 "売上規模、採用人数",
 "https://job.mynavi.jp/27/pc/search/corp232399/outline.html ／ https://www.pref.hiroshima.lg.jp/go-hiroshima-database-kigyo/go-data-0390.html"],
["中","建設","山陽建設","三原市宮沖",
 "2023年ごろに新本社へ移転（2022年着工）。三原市と災害協定",
 "2027年卒の新卒採用を開始（2026年5月）",
 "自社の採用ページが中心",
 ["","","","","",""],
 "三原駅で地元の安心を支える会社として知名度づくり",
 "三原駅ポスター",
 "売上規模、民間就職サイトへの掲載有無",
 "https://www.pref.hiroshima.lg.jp/go-hiroshima-database-kigyo/go-data-01108.html"],
["中","建設","富士建設","福山市神島町",
 "1951年創業。建築・土木。福山市と災害支援協定",
 "建築・土木の施工管理を2名募集",
 "キャリアマップに掲載",
 ["","","",O,"",""],
 "福山駅で地域の暮らしを守る会社として知名度づくり",
 "福山駅ポスター",
 "売上規模",
 "https://www.careermap.jp/jobs/327484"],
["中","建設","松原組","福山市引野町",
 "要確認",
 "土木・建築の施工管理を3名募集",
 "キャリアマップに掲載",
 ["","","",O,"",""],
 "東福山駅・福山駅周辺での採用ポスター",
 "福山駅ポスター",
 "売上規模、事業内容",
 "https://www.careermap.jp/jobs/331836/f"],
# 不動産
["高","不動産","信和不動産（トーレ・ヴェルディ西町）","物件：福山市西町1丁目",
 "20階建て・128戸の大型物件。2,508万〜5,308万円",
 "先着順で販売中＝売れ残り住戸がある。引渡しは2028年7月下旬予定と先が長い",
 "モデルルーム公開中。アットホーム等のポータルに掲載",
 ["","","","","",""],
 "福山駅徒歩7分の近さを、福山駅の利用者に直接見せる。モデルルーム来場の集客",
 "福山駅の看板・デジタルサイネージ・ポスター",
 "決める窓口（本社か広告会社か）、販売の進み具合",
 "https://sumaity.com/mansion_new/prop_13194/ ／ https://www.athome.co.jp/mansion/shinchiku/realestate/CM10428/hiroshima/fukuyama-st/list/"],
["高","不動産","タカラレーベン（レーベン福山 ONE MAJESTY）","物件：福山市西町1丁目",
 "15階建て・72戸。全国展開の会社",
 "2026年11月中旬に販売開始したばかり＝モデルルームへの集客がいちばん大事な時期",
 "モデルルーム公開中。ポータルに掲載",
 ["","","","","",""],
 "販売初期の集客。福山駅での看板・サイネージで物件名を覚えてもらう",
 "福山駅の看板・デジタルサイネージ",
 "決める窓口（本社・広告会社）",
 "https://www.athome.co.jp/mansion/shinchiku/hiroshima/fukuyama/list/ ／ https://sumaity.com/mansion_new/prop_13538/"],
["中","不動産","穴吹工務店（ザ・マークスコート福山）","物件：福山市",
 "全国展開の会社",
 "販売中（引渡し2027年2月中旬予定）＝完成前に売り切りたい",
 "ポータルに掲載",
 ["","","","","",""],
 "完成間近の物件の売り切り集客",
 "福山駅ポスター・サイネージ",
 "残り戸数、窓口",
 "https://www.athome.co.jp/mansion/shinchiku/hiroshima/fukuyama-st/list/"],
["中","不動産","章栄不動産（フローレンス三之丸西御門）","物件：福山市三之丸",
 "要確認",
 "第4期（最終期）で即入居可＝売り切りたい段階",
 "ポータルに掲載",
 ["","","","","",""],
 "福山城そばの立地を福山駅で訴求。最終期の売り切り",
 "福山駅ポスター",
 "残り戸数、窓口",
 "https://www.athome.co.jp/mansion/shinchiku/hiroshima/fukuyama/list/"],
]

hfill=PatternFill("solid",fgColor="1F3864")
yfill=PatternFill("solid",fgColor="FFF2CC")
thin=Side(style="thin",color="BFBFBF")
bd=Border(left=thin,right=thin,top=thin,bottom=thin)
for c,h in enumerate(head,1):
    cell=ws.cell(1,c,h); cell.font=Font(name=F,bold=True,color="FFFFFF"); cell.fill=hfill
    cell.alignment=Alignment(wrap_text=True,vertical="center",horizontal="center"); cell.border=bd
mstart=9; mend=mstart+len(media)-1
cnt_col=mend+1
pfill={"高":"F8CBAD","中〜高":"FCE4D6","中":"FFFFFF"}
for i,r in enumerate(rows,2):
    pri,ind,name,loc,m1,m2,m3,flags,angle,medium,todo,src=r
    vals=[i-1,pri,ind,name,loc,m1,m2,m3]+flags+[f'=COUNTIF({get_column_letter(mstart)}{i}:{get_column_letter(mend)}{i},"○")',angle,medium,todo,src,"未着手","",""]
    for c,v in enumerate(vals,1):
        cell=ws.cell(i,c,v); cell.font=Font(name=F,size=10); cell.border=bd
        cell.alignment=Alignment(wrap_text=True,vertical="top",horizontal="center" if (c<=3 or mstart<=c<=cnt_col) else "left")
    ws.cell(i,2).fill=PatternFill("solid",fgColor=pfill[pri])
    for c in range(len(head)-2,len(head)+1): ws.cell(i,c).fill=yfill
widths=[5,7,8,22,16,34,30,34]+[8]*len(media)+[8,34,22,26,40,10,10,24]
for c,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(c)].width=w
ws.row_dimensions[1].height=32
ws.freeze_panes="E2"
ws.auto_filter.ref=f"A1:{get_column_letter(len(head))}{len(rows)+1}"
dv=DataValidation(type="list",formula1='"未着手,アポ取り中,訪問済み,提案済み,受注,見送り"',allow_blank=True)
ws.add_data_validation(dv); sc=get_column_letter(len(head)-2); dv.add(f"{sc}2:{sc}{len(rows)+1}")

# 読み方
w2=wb.create_sheet("採用媒体の読み方")
data=[["出し方","読み取れること","提案の考え方"],
["マイナビ・リクナビに新卒で掲載","有料の採用媒体にすでにお金を払っている。広告予算の考え方がある","「いまの採用費の一部を地元での知名度づくりに」と話せる"],
["キャリタス・キャリアマップに掲載","お金はかけているが全国媒体ほどではない。地元で目立つ手を探している可能性","地元の駅で名前を覚えてもらう提案と相性が良い"],
["転職サイトで技能職を繰り返し募集","現場の人が足りず、本当に困っている","通勤者に向けた中途採用の告知"],
["国の説明会・面接会に出ている","無料の場も使っている。採用に必死なサイン","高校生・保護者に向けた知名度づくり"],
["Indeed・ハローワークだけ","採用にお金をかけていない","費用の小さいポスターなどから"],
]
for i,r in enumerate(data,1):
    for c,v in enumerate(r,1):
        cell=w2.cell(i,c,v); cell.border=bd; cell.alignment=Alignment(wrap_text=True,vertical="top")
        cell.font=Font(name=F,bold=(i==1),color="FFFFFF" if i==1 else "000000",size=10)
        if i==1: cell.fill=hfill
for c,w in enumerate([30,50,44],1): w2.column_dimensions[get_column_letter(c)].width=w

# 使い方
w3=wb.create_sheet("使い方")
notes=["使い方",
"・「ターゲット一覧」のうち、黄色の列（ステータス・担当・営業メモ）に記入してください。ステータスは一覧から選べます。",
"・例：ステータス「アポ取り中」、担当「山田」、営業メモ「12/10 人事部に電話、採用担当につないでもらう」",
"・採用媒体の列は、ネット検索で掲載が確認できたものに「○」。空欄は「見つからなかった」であり「掲載していない」とは限りません。確認できたら「○」を入れると「掲載媒体数」が自動で数え直されます。",
"・優先：高＝お金・困りごと・動きの3つがそろっている／中〜高＝2つ＋α／中＝困りごとは見えるがお金か動きが未確認。",
"・「要確認」と書いた数字・事実は、訪問前に各社の採用ページや決算で確かめてください。",
"・情報は2026年12月時点のネット検索（就職サイト、国・県の資料、不動産ポータル、ニュース）にもとづきます。出典は各行の「出典」列。",
"・今回拾えなかった候補：三原の造船所（幸陽船渠など）、因島の会社（三和ドック、JMU因島）、造船所の協力会社・舶用機器メーカー。"]
for i,n in enumerate(notes,1):
    c=w3.cell(i,1,n); c.font=Font(name=F,bold=(i==1),size=12 if i==1 else 10); c.alignment=Alignment(wrap_text=True)
w3.column_dimensions["A"].width=120

# PEST
w4=wb.create_sheet("PEST")
pest=[["業種","区分","外部環境","会社にとって"],
["建設","P 政治","・残業の上限規制（2024年4月〜）\n・国の防災・減災、国土強靱化の予算\n・現場の人の給料を上げる流れ（公共工事の労務単価の引き上げ）\n・外国人材の制度見直し（技能実習→育成就労）","仕事はあるが、人がいないと受けられない"],
["建設","E 経済","・資材と人件費の上昇\n・金利上昇で民間の建設投資が慎重に\n・地方は人口減で需要が先細り","売上は増えても利益が残りにくい"],
["建設","S 社会","・働く人の約3分の1が55歳以上\n・若者の「きつい・危険」というイメージ\n・西日本豪雨（2018年）以降、地元の防災意識が高い","若手採用と地域での信頼づくりが最大の課題"],
["建設","T 技術","・ICT施工、ドローン、BIMなど現場のデジタル化\n・人手不足を機械で補う動き","「最新技術を使う仕事」は若者に売り込める材料"],
["造船","P 政治","・国が造船を経済安全保障の重要産業と位置づけ、再生基金で建造量を増やす方針\n・設備投資への国の助成（例：内海造船）\n・外国人材の制度見直し","国の追い風が強い。投資と採用を増やす局面"],
["造船","E 経済","・新造船の価格が上がり、注文は数年分ある\n・円安は輸出に有利\n・鋼材価格の変動が利益を左右","業績は良い。お金を使える状態"],
["造船","S 社会","・技能職の高齢化と若手不足\n・外国人労働者への依存が年々大きい\n・島や海沿いの工場は通勤が不便に見える\n・BtoBで地元でも知られていない","お金はあるのに人が来ない。知名度づくりがそのまま課題解決になる"],
["造船","T 技術","・LNG・アンモニア・水素など脱炭素燃料の船\n・溶接ロボットや設計のデジタル化","「世界の脱炭素を支える仕事」として若者に打ち出せる"],
["不動産","P 政治","・住宅ローン減税の縮小（省エネ住宅は優遇）\n・空き家対策の強化\n・駅周辺に街をまとめる自治体の方針（福山駅前の再開発など）","駅近の物件が有利"],
["不動産","E 経済","・建築費の上昇でマンション価格が上昇\n・金利上昇で買う決断が鈍る\n・地方の買い手の予算と合わない","売り切るまでの期間が長くなっている"],
["不動産","S 社会","・人口減少と空き家の増加\n・駅近の便利さを求める高齢者や共働き世帯\n・郊外の一戸建てから街なかのマンションへの住み替え","駅近の物件に需要が集まる"],
["不動産","T 技術","・物件探しはネット中心（ポータル、SNS）\n・ネット広告の費用が上昇し、差がつけにくい","ネットだけでは埋もれる。現地の駅で見せる意味がある"],
["共通","P 政治","外国人材の制度見直し。人手不足を国も認めている",""],
["共通","E 経済","物価・人件費・金利がいずれも上昇。お金を使う先を選ぶようになる",""],
["共通","S 社会","人口減少と若者の流出。三原・尾道・福山でも高校を出た若者が県外へ出ていく",""],
["共通","T 技術","デジタル化が進む一方、地元の人の目に触れる「場所」の価値が見直されている",""],
]
ifill={"建設":"E2EFDA","造船":"DDEBF7","不動産":"FCE4D6","共通":"EDEDED"}
for i,r in enumerate(pest,1):
    for c,v in enumerate(r,1):
        cell=w4.cell(i,c,v); cell.border=bd; cell.alignment=Alignment(wrap_text=True,vertical="top")
        cell.font=Font(name=F,bold=(i==1 or c<=2),color="FFFFFF" if i==1 else "000000",size=10)
        if i==1: cell.fill=hfill
        elif c<=2: cell.fill=PatternFill("solid",fgColor=ifill[r[0]])
n=len(pest)+2
tips=["広告提案への生かし方",
"・建設・造船：P（国の後押し）とE（お金がある）が追い風。S（若者が来ない・知られていない）が残った課題なので、「お金がある今のうちに、地元の若者と保護者に名前を知ってもらう」と提案する。T（新技術）は広告で見せる中身になる。",
"・不動産：E（価格高騰・金利上昇）で売れるまでの期間が延びている。S（駅近志向）とT（ネットで埋もれる）を合わせ、「駅近の物件は、その駅で見せるのがいちばん効く」と提案する。",
"※数字や政策は一般的に引用される目安（2026年12月時点）。提案書に使うときは最新の出典で確認してください。"]
for k,t in enumerate(tips):
    c=w4.cell(n+k,1,t); w4.merge_cells(start_row=n+k,start_column=1,end_row=n+k,end_column=4)
    c.font=Font(name=F,bold=(k==0),size=11 if k==0 else 10); c.alignment=Alignment(wrap_text=True,vertical="top")
    if k in (1,2): w4.row_dimensions[n+k].height=42
for c,w in enumerate([10,10,70,44],1): w4.column_dimensions[get_column_letter(c)].width=w
w4.freeze_panes="C2"

import json as _j
M=_j.load(open(os.path.join(HERE,"data","meta.json")))
fix={"1839259787458202":"2026/06/03","2324725111652407":"2026/11/11"}
def table(w,rows,widths,link_col=None):
    for i,r in enumerate(rows,1):
        for c,v in enumerate(r,1):
            cell=w.cell(i,c,v); cell.border=bd; cell.alignment=Alignment(wrap_text=True,vertical="top")
            cell.font=Font(name=F,bold=(i==1),color="FFFFFF" if i==1 else "000000",size=10)
            if i==1: cell.fill=hfill
            if link_col and c==link_col and i>1: cell.hyperlink=v; cell.font=Font(name=F,size=10,color="0563C1",underline="single")
    for c,wd in enumerate(widths,1): w.column_dimensions[get_column_letter(c)].width=wd
    w.freeze_panes="A2"
w5=wb.create_sheet("業界別 誰に・何のため")
table(w5,M["summary"],[18,30,30,40,40,44])
n=len(M["summary"])+2
for k,t in enumerate(["※Meta広告ライブラリ（2026年12月4日時点で配信中の広告）331件をもとにまとめた。",
 "※日本の一般広告は、年齢・性別などの配信先が公開されない。「誰に」は広告の文面から読み取ったもの。"]):
    c=w5.cell(n+k,1,t); c.font=Font(name=F,size=9,color="595959")
cur=[["業界","広告主","地域","誰に（文面から推定）","目的","訴求ポイント","掲載開始日","広告ライブラリのリンク"]]
for r in M["cur"]:
    r=list(r); 
    if not r[6]: r[6]=fix.get(r[7].split("=")[-1],"")
    cur.append(r)
w6=wb.create_sheet("Meta広告事例")
table(w6,cur,[18,32,16,28,24,46,12,52],link_col=8)
w6.auto_filter.ref=f"A1:H{len(cur)}"
allr=[["業種（自動分類）","目的（自動分類）","広告主","地元・近県","掲載開始日","広告文（冒頭）","広告ライブラリのリンク","検索キーワード"]]+sorted(M["all"],key=lambda r:(r[3]!="○",r[0],r[1]))
w7=wb.create_sheet("Meta広告_全件")
table(w7,allr,[18,16,26,8,12,70,50,18],link_col=7)
w7.auto_filter.ref=f"A1:H{len(allr)}"

import journey as J
w8=wb.create_sheet("ペルソナ")
table(w8,J.personas,[18,44,44,44])
for i in range(2,len(J.personas)+1): w8.cell(i,1).fill=PatternFill("solid",fgColor="D9E1F2"); w8.cell(i,1).font=Font(name=F,bold=True,size=10)
n=len(J.personas)+2
for k,t in enumerate(["※ターゲット＝お金を投じる相手の集まり、ペルソナ＝その共通点をまとめた架空の人物（THE MOLTS資料の考え方）。","※人物像は、これまでの調査（業界の課題・PEST・Meta広告）からつくった仮説。実際の商談で聞いた話で書き換えてください。"]):
    c=w8.cell(n+k,1,t); c.font=Font(name=F,size=9,color="595959")
stagefill=PatternFill("solid",fgColor="FFF2CC")
def journey_sheet(name,blocks,default_stages,note):
    w=wb.create_sheet(name); r=1
    for b in blocks:
        title=b[0]; stages=b[1] if len(b)==3 else default_stages; rows=b[2] if len(b)==3 else b[1]
        c=w.cell(r,1,title); c.font=Font(name=F,bold=True,size=12); r+=1
        tg,pp=J.meta[title[0]]
        for lab,val in (("ターゲット",tg),("目的",pp)):
            a=w.cell(r,1,lab); a.font=Font(name=F,bold=True,size=10); a.fill=PatternFill("solid",fgColor="FCE4D6"); a.border=bd
            b=w.cell(r,2,val); b.font=Font(name=F,size=10); b.border=bd; w.merge_cells(start_row=r,start_column=2,end_row=r,end_column=6); r+=1
        for j,sname in enumerate([""]+stages):
            c=w.cell(r,1+j,sname); c.font=Font(name=F,bold=True,color="FFFFFF",size=10); c.fill=hfill; c.border=bd
            c.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
        for j in range(1,len(stages)): w.cell(r,1+j).value=stages[j-1]+" →"
        r+=1
        for row in rows:
            for j,v in enumerate(row):
                c=w.cell(r,1+j,v); c.border=bd; c.alignment=Alignment(wrap_text=True,vertical="top")
                c.font=Font(name=F,size=10,bold=(j==0))
                if j==0: c.fill=PatternFill("solid",fgColor="D9E1F2")
                if row[0] in ("鉄道広告の打ち手","駅広告の役割") and j>0: c.fill=stagefill
            r+=1
        r+=1
    c=w.cell(r,1,note); c.font=Font(name=F,size=9,color="595959")
    w.column_dimensions["A"].width=20
    for j in range(2,7): w.column_dimensions[get_column_letter(j)].width=36
journey_sheet("ジャーニー（広告主）",J.journeys,J.STAGES,"※態度＝その段階での気持ち、接点＝触れる場所、刺激＝次の段階に動かすために言うこと・見せるもの。名前を知られた状態で相談が来るほど受注率が高いので、「日常」の段階で名前を覚えてもらう打ち手から始める。")
journey_sheet("ジャーニー（エンドユーザー）",J.end_users,J.STAGES,"※広告主への提案で「お客さんの先にいる人」がどう動くかを見せるための表。高卒の求人票公開（7月）・応募（9月）の時期は例年の全国ルールにもとづく目安。")

w0=wb.create_sheet("目的とターゲット")
def block(w,r,title,rows,widths=None):
    c=w.cell(r,1,title); c.font=Font(name=F,bold=True,size=12); r+=1
    for i,row in enumerate(rows):
        for j,v in enumerate(row):
            c=w.cell(r,1+j,v); c.border=bd; c.alignment=Alignment(wrap_text=True,vertical="top")
            c.font=Font(name=F,size=10,bold=(i==0),color="FFFFFF" if i==0 else "000000")
            if i==0: c.fill=hfill
            elif "◎ " in str(v) or v in("メイン①","メイン②"): c.fill=PatternFill("solid",fgColor="F8CBAD")
        r+=1
    return r+1
c=w0.cell(1,1,"全体の目的"); c.font=Font(name=F,bold=True,size=12)
c=w0.cell(2,1,J.GOAL); c.font=Font(name=F,bold=True,size=11); c.fill=PatternFill("solid",fgColor="FFF2CC"); w0.merge_cells("A2:I2")
r=4
r=block(w0,r,"1. セグメンテーション（市場を分ける）",J.seg)
r=block(w0,r,"2. ターゲティング（どこに力を入れるか）と目的",J.targets)
r=block(w0,r,"3. 各表の目的",J.usage)
c=w0.cell(r,1,"4. 数字の目標（営業で記入）"); c.font=Font(name=F,bold=True,size=12); r+=1
for lab,ex in (("期間","例：2027年3月まで"),("受注件数","例：メイン①で2件、メイン②で2件"),("商談数","例：受注の3倍＝12件"),("最初に会う会社","例：信和不動産、三洋工業")):
    a=w0.cell(r,1,lab); a.font=Font(name=F,bold=True,size=10); a.border=bd
    b=w0.cell(r,2,ex); b.font=Font(name=F,size=10,color="808080"); b.fill=yfill; b.border=bd; w0.merge_cells(start_row=r,start_column=2,end_row=r,end_column=5); r+=1
r+=1
c=w0.cell(r,1,"※考え方：市場を分けて（セグメンテーション）→力を入れる先を選び（ターゲティング）→その共通点を1人にまとめる（ペルソナ）→動き方を描く（ジャーニー）。THE MOLTS「カスタマージャーニー」資料の順番に合わせた。"); c.font=Font(name=F,size=9,color="595959")
for j,wd in enumerate([30,34,18,22,24,24,18,20,40],1): w0.column_dimensions[get_column_letter(j)].width=wd

import sources as S
w9=wb.create_sheet("情報源")
table(w9,S.SRC,[6,12,10,34,40,40,10,12,44,7])
for i in range(2,len(S.SRC)+1):
    w9.cell(i,10).fill=yfill
    v=w9.cell(i,9).value or ""
    if "http" in v:
        u=v[v.index("http"):].split("（")[0]; w9.cell(i,9).hyperlink=u; w9.cell(i,9).font=Font(name=F,size=10,color="0563C1",underline="single")
w9.auto_filter.ref=f"A1:J{len(S.SRC)}"
r=len(S.SRC)+3
c=w9.cell(r,1,"2週間の勉強プラン"); c.font=Font(name=F,bold=True,size=12); r+=1
for i,row in enumerate(S.PLAN):
    for j,v in enumerate(row):
        cc=w9.cell(r,[1,4,5][j] if False else j*2+2 if j else 2,None)
    r+=0
for i,row in enumerate(S.PLAN):
    for j,v in enumerate(row):
        col=[2,4,5][j]; cc=w9.cell(r,col,v); cc.border=bd; cc.alignment=Alignment(wrap_text=True,vertical="top")
        cc.font=Font(name=F,size=10,bold=(i==0),color="FFFFFF" if i==0 else "000000")
        if i==0: cc.fill=hfill
    w9.merge_cells(start_row=r,start_column=2,end_row=r,end_column=3); r+=1
r+=1
c=w9.cell(r,1,"※「読んだ」列（黄色）に日付や○を入れて進み具合を管理してください。リンクは2026年12月時点。有料のものは図書館や会社の購読を確認。"); c.font=Font(name=F,size=9,color="595959")

import industry_targets as IT
w10=wb.create_sheet("業界別ターゲット（調査）")
c=w10.cell(1,1,"広告で誰を狙うか（業界別のまとめ）"); c.font=Font(name=F,bold=True,size=12)
for i,row in enumerate(IT.SUMMARY,2):
    for j,v in enumerate(row,1):
        cc=w10.cell(i,j,v); cc.border=bd; cc.alignment=Alignment(wrap_text=True,vertical="top")
        cc.font=Font(name=F,size=10,bold=(i==2),color="FFFFFF" if i==2 else "000000")
        if i==2: cc.fill=hfill
r0=len(IT.SUMMARY)+3
c=w10.cell(r0,1,"詳細と根拠"); c.font=Font(name=F,bold=True,size=12)
for i,row in enumerate([IT.HEAD]+IT.ROWS,r0+1):
    for j,v in enumerate(row,1):
        cc=w10.cell(i,j,v); cc.border=bd; cc.alignment=Alignment(wrap_text=True,vertical="top")
        cc.font=Font(name=F,size=10,bold=(i==r0+1),color="FFFFFF" if i==r0+1 else "000000")
        if i==r0+1: cc.fill=hfill
        elif j==2 and v=="主ターゲット": cc.fill=PatternFill("solid",fgColor="F8CBAD")
for j,wd in enumerate([18,24,36,48,40,40,14,40],1): w10.column_dimensions[get_column_letter(j)].width=wd

wb._sheets.sort(key=lambda x:["使い方","目的とターゲット","業界別ターゲット（調査）","ターゲット一覧","採用媒体の読み方","PEST","業界別 誰に・何のため","Meta広告事例","Meta広告_全件","ペルソナ","ジャーニー（広告主）","ジャーニー（エンドユーザー）","情報源"].index(x.title))
wb.active=1
OUT=os.path.join(ROOT,"三原尾道福山_ターゲット一覧.xlsx")
import news_sheets; news_sheets.add(wb,ROOT)
wb.save(OUT)
