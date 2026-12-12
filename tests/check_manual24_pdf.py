from pathlib import Path
import re,subprocess,json,urllib.parse,hashlib,pymupdf,argparse
ap=argparse.ArgumentParser();ap.add_argument("--ref",default="origin/main");ap.add_argument("--edition",choices=["20261024","20261212"],default="20261024");args=ap.parse_args()
p=Path(f'docs/manuals/2DSoilFEM_Manual_{args.edition}.pdf');d=pymupdf.open(p);tracked=set(subprocess.check_output(['git','ls-files'] if args.ref=='INDEX' else ['git','ls-tree','-r','--name-only',args.ref],text=True,encoding='utf-8').splitlines());links=sorted({x['uri'] for pg in d for x in pg.get_links() if x.get('uri')});repo=[]
for u in links:
 m=re.search(r'(?:github.com/tak063495-prog/excel-vba-soil-fem/(?:blob|tree)/|raw.githubusercontent.com/tak063495-prog/excel-vba-soil-fem/)([^/]+)/(.+)',u)
 if not m:continue
 assert m[1]=='main',u
 target=urllib.parse.unquote(m[2].split('#')[0].split('?')[0]);assert target in tracked or any(t.startswith(target.rstrip('/')+'/') for t in tracked),u;repo.append({'url':u,'path':target,'object_verified_at_ref':args.ref})
overflow=[];blank=[];caption_without_image=[];orphans=[]
source=Path(f'docs/manuals/2DSoilFEM_Manual_{args.edition}.md').read_text(encoding='utf-8');heads={re.sub(r'\s+','',h) for h in re.findall(r'^### (.+)$',source,re.M)}
for i,pg in enumerate(d):
 body=re.sub(r'\s+','',re.sub(r'\d+ / \d+\s*$','',pg.get_text()))
 if any(body.endswith(h) for h in heads):orphans.append(i+1)
 if len(pg.get_text().strip())<10:blank.append(i+1)
 for b in pg.get_text('blocks'):
  if b[6]==0 and (b[0]<-1 or b[1]<-1 or b[2]>pg.rect.width+1 or b[3]>pg.rect.height+1):overflow.append((i+1,b[:5]))
 if re.search(r'(?m)^図\d+(?:-[\dA-Za-z]+)*[　 ]',pg.get_text()) and not pg.get_images():caption_without_image.append(i+1)
if args.edition=="20261212":
 pages=[re.sub(r'\s+','',pg.get_text()) for pg in d]
 assert "Phase6（SRM再開修正版）" in pages[0] and "ab80be2" not in pages[0]
 example=next(page for page in pages if "groundwater_cutoff.xlsm" in page)
 old,new=example.split("現行ブックに転記して再計算")
 assert "「水条件」の「水圧プレビュー」" in old and "「操作パネル」の「解析前：メッシュを確認」" in old
 assert "「このメッシュで解析を開始」" in old and "「確認したメッシュで解析」" not in old
 assert "再メッシュしません" in new and "「確認したメッシュで解析」" in new
 for group in [("配布時は方式3","保存メッシュ"),("「材料データ」A:N","「載荷」A:K","「接合」A:G"),
               ("配布時の生成方式は3","生成ボタンを押しません"),("解析後「7結果」C4","水圧を確認（指定・定常）","元の結果表を開く"),
               ("V2の時間連成の照査枝","時刻別の図","この時刻を表示","保存済み結果","照査枝は再開元に選べません"),
               ("旧形式（V1以前）","V2","SRM_FMAX","固定Fsの結果","SRM前の成功状態","D13を空欄にして先頭から再計算","run.log"),
               ("材料データA:N","ステージA:F")]:
  assert any(all(t in page for t in group) for page in pages),group
assert not blank and not overflow and not orphans,(blank,overflow,orphans)
out={'status':'PASS','link_object_ref':args.ref,'pdf_sha256':hashlib.sha256(p.read_bytes()).hexdigest(),'pages':len(d),'main_file_links_checked':repo,'unique_external_links':len(links),'out_of_page_text_blocks':overflow,'orphan_heading_pages':orphans,'blank_pages':blank,'caption_pages_without_image_for_review':caption_without_image,'source_sha256':hashlib.sha256(Path(f'docs/manuals/2DSoilFEM_Manual_{args.edition}.md').read_bytes()).hexdigest()}
report_dir=Path('tests/tmp/manual24' if args.edition=='20261024' else 'tests/tmp/manual1212')
report_dir.mkdir(parents=True,exist_ok=True)
(report_dir/'pdf_link_bounds_checks.json').write_text(json.dumps(out,ensure_ascii=False,indent=2)+'\n',encoding='utf-8');print('PASS',len(d),'pages;',len(repo),'main file links; caption-only candidates',caption_without_image)
