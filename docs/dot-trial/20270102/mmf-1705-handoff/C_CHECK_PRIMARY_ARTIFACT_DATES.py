"""Read-only checker for the fixed synthetic primary-print fixture, not a new renderer.
Usage: python check_primary_artifact_dates.py --format primary-detail --xlsx ... --pdf ...
A HOLD does not start or request a new workflow.
"""
import argparse
import json
import re
from collections import defaultdict
from pathlib import Path
import fitz
import openpyxl

def norm(value):
    return ''.join(str(value or '').split())

def coordinates(page,ncols,nrows):
    xs=set();ys=set()
    for d in page.get_drawings():
        if d.get('fill')!=(0.,0.,0.):continue
        r=d['rect']
        if r.width<1.2 and r.height>10:xs.add(round((r.x0+r.x1)/2,3))
        if r.height<1.2 and r.width>100:ys.add(round((r.y0+r.y1)/2,3))
    xs=sorted(xs);ys=sorted(ys)
    if len(xs)!=ncols+1 or len(ys)!=nrows+1:raise ValueError('UNVERIFIED_DATA_GRID')
    return xs,ys

def chars_by_cell(page,xs,ys):
    out=defaultdict(list)
    for b in page.get_text('rawdict')['blocks']:
        for l in b.get('lines',[]):
            for s in l.get('spans',[]):
                for c in s['chars']:
                    box=c['bbox'];x=(box[0]+box[2])/2;y=(box[1]+box[3])/2
                    ri=next((i for i in range(len(ys)-1) if ys[i]<y<ys[i+1]),None)
                    ci=next((i for i in range(len(xs)-1) if xs[i]<x<xs[i+1]),None)
                    if ri is not None and ci is not None:
                        out[ri,ci].append((round(c['origin'][1],1),c['origin'][0],c['c'],s['font'],s['size']))
    return out

def check(workbook,pdf,fmt):
    portrait=fmt=='primary-detail'
    problems=[];dates=0;cells=0;amount_pairs=0
    book=openpyxl.load_workbook(workbook,read_only=False,rich_text=True)
    try:
        with fitz.open(pdf) as doc:
            if len(doc)!=len(book.worksheets) or len(doc)!=(2 if portrait else 1):
                raise ValueError('SYNTHETIC_PAGE_COUNT_MISMATCH')
            for p,sheet in zip(doc,book.worksheets):
                if not str(sheet['A2'].value).startswith('顧客：SYNPRIMARY / 2024-01-01'):
                    raise ValueError('SYNTHETIC_FIXTURE_REQUIRED')
                w,h=(595.2,841.68) if portrait else (841.68,595.2)
                if abs(p.rect.width-w)>1 or abs(p.rect.height-h)>1:
                    raise ValueError('A4_ORIENTATION_HOLD')
                if sheet.page_setup.orientation!=('portrait' if portrait else 'landscape'):
                    raise ValueError('WORKBOOK_ORIENTATION_HOLD')
                nrows=sheet.max_row-6;ncols=sheet.max_column
                if ncols!=(10 if portrait else 8):raise ValueError('PRIMARY_COLUMNS_HOLD')
                xs,ys=coordinates(p,ncols,nrows);chars=chars_by_cell(p,xs,ys)
                for r in range(nrows):
                    for c in range(ncols):
                        expected=sheet.cell(r+6,c+1).value
                        got=sorted(chars[r,c]);text=''.join(x[2] for x in got)
                        cells+=1
                        if norm(text)!=norm(expected):problems.append({'sheet':sheet.title,'row':r+6,'column':c+1,'reason':'DATA_TEXT_MISMATCH'})
                        if c in ((0,) if portrait else (0,1)) and norm(expected):
                            dates+=1
                            lines={x[0] for x in got if x[2].strip()}
                            if not re.fullmatch(r'[0-9]{4}/[0-9]{2}/[0-9]{2}',str(expected)) or len(lines)!=1:
                                problems.append({'sheet':sheet.title,'row':r+6,'column':c+1,'reason':'DATE_NOT_SINGLE_BASELINE','lines':len(lines)})
                        if portrait and c in (3,7):
                            amount_pairs+=1
                            lines=sorted({x[0] for x in got})
                            if len(lines)!=2:
                                problems.append({'sheet':sheet.title,'row':r+6,'column':c+1,'reason':'AMOUNT_PAIR_LAYOUT'})
                            else:
                                upper=[x for x in got if x[0]==lines[0]]
                                lower=[x for x in got if x[0]==lines[1]]
                                if not norm(''.join(x[2] for x in upper)).startswith('(') or max(x[4] for x in upper)>=min(x[4] for x in lower) or any('Bold' not in x[3] for x in lower if x[2].strip()):
                                    problems.append({'sheet':sheet.title,'row':r+6,'column':c+1,'reason':'AMOUNT_PAIR_STYLE'})
                if not portrait:
                    if tuple(sheet.cell(8,col).value for col in range(4,9))!=('50','300','150','350','350') or tuple(sheet.cell(10,col).value for col in range(4,9))!=('50','200','150','250','250'):
                        problems.append({'sheet':sheet.title,'reason':'SUMMARY_EXPECTED_VALUES'})
    finally:book.close()
    return {'format':fmt,'status':'HOLD' if problems else 'PASS','data_cells_checked':cells,'date_cells_checked':dates,
            'styled_amount_pairs_checked':amount_pairs,'problems':problems}

if __name__=='__main__':
    p=argparse.ArgumentParser()
    p.add_argument('--format',choices=('primary-detail','primary-summary'),required=True)
    p.add_argument('--xlsx',type=Path,required=True);p.add_argument('--pdf',type=Path,required=True)
    args=p.parse_args()
    try:r=check(args.xlsx,args.pdf,args.format)
    except (OSError,ValueError):r={'status':'HOLD','reason':'INPUT_OR_LAYOUT_UNVERIFIED'}
    print(json.dumps(r,ensure_ascii=False))
    raise SystemExit(0 if r['status']=='PASS' else 2)
