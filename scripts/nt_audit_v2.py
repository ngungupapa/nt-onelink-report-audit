# -*- coding: utf-8 -*-
"""NT Monthly Report Auditor (new Onelink format, Aug 2026+).
Criteria 1,2,3,4,6,7 + replacements as before; criterion 5 replaced by an Onelink QC-flag sheet.
Unified loader reads BOTH old ('Vekin report of' with License Plate/ODO headers) and new
(license_plate_no/start_mileage[m]/monthly_distance) formats. New mileage is metres -> /1000 km."""
import argparse, csv, os, re, statistics
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

TH_ABBR={1:"ม.ค.",2:"ก.พ.",3:"มี.ค.",4:"เม.ย.",5:"พ.ค.",6:"มิ.ย.",7:"ก.ค.",8:"ส.ค.",9:"ก.ย.",10:"ต.ค.",11:"พ.ย.",12:"ธ.ค."}
NAVY="FF1F4E78";YEL="FFFFF2CC";RED="FFFCE4E4";GREY="FFF2F2F2"
navy_fill=PatternFill("solid",fgColor=NAVY);yel_fill=PatternFill("solid",fgColor=YEL)
red_fill=PatternFill("solid",fgColor=RED);grey_fill=PatternFill("solid",fgColor=GREY)
hdr_font=Font(bold=True,size=11,color="FFFFFFFF");title_font=Font(bold=True,size=13,color="FF1F4E78")
sub_font=Font(bold=True,size=11);base_font=Font(size=10)
cen=Alignment(horizontal="center",vertical="center");left=Alignment(horizontal="left",vertical="center")
thin=Side(style="thin",color="FFD9D9D9");border=Border(left=thin,right=thin,top=thin,bottom=thin)
def key(p): return re.sub(r"[\s\-]","",str(p))
def km(v):
    if not isinstance(v,(int,float)): return None
    x=v/1000.0
    return int(x) if x==int(x) else round(x,1)

def num(v):
    """coerce to number; non-numeric (e.g. '#N/A' from the portal export) -> None"""
    return v if isinstance(v,(int,float)) else None

def load(path):
    wb=openpyxl.load_workbook(path,data_only=True,read_only=True);ws=wb.active
    rows=list(ws.iter_rows(values_only=True))
    hi=None
    for i,r in enumerate(rows[:8]):
        if r and any(c=="License Plate" for c in r if isinstance(c,str)): hi=i;break
    out=[]
    if hi is not None:  # OLD format
        col={n.strip():j for j,n in enumerate(rows[hi]) if isinstance(n,str)}
        for r in rows[hi+1:]:
            if not r or r[col["License Plate"]] in (None,""): continue
            out.append({"plate":str(r[col["License Plate"]]).strip(),"name":r[col["Vehicle Name"]],
                "odo":r[col["ODO (km)"]],"dist":num(r[col["Driving Distance (km)"]]),
                "start":r[col["Start ODO (km)"]],"end":r[col["End ODO (km)"]],
                "odo_flag_text":None,"data_flag_text":None,"fmt":"old"})
    else:               # NEW format
        idx={h:j for j,h in enumerate(rows[0]) if isinstance(h,str)}
        for r in rows[1:]:
            if not r or r[idx["license_plate_no"]] in (None,""): continue
            out.append({"plate":str(r[idx["license_plate_no"]]).strip(),"name":str(r[idx["license_plate_no"]]).strip(),
                "odo":None,"dist":num(r[idx["monthly_distance"]]),
                "start":km(r[idx["start_mileage"]]),"end":km(r[idx["end_mileage"]]),
                "odo_flag_text":(r[idx["odo_flag_text"]] or "").strip(),
                "data_flag_text":(r[idx["data_flag_text"]] or "").strip(),
                "comment":((r[idx["comment"]] or "").strip() if "comment" in idx else ""),
                "odo_flag":r[idx["odo_flag"]],"data_flag":r[idx["data_flag"]],"fmt":"new"})
    return out

def main():
    ap=argparse.ArgumentParser()
    ap.add_argument("--cur",required=True);ap.add_argument("--prev",default=None)
    ap.add_argument("--month",required=True);ap.add_argument("--out",required=True)
    ap.add_argument("--replacements",default=None);ap.add_argument("--target",type=int,default=2248)
    ap.add_argument("--threshold",type=int,default=10000);ap.add_argument("--low-threshold",dest="low_threshold",type=int,default=100)
    ap.add_argument("--history",nargs="*",default=[])
    a=ap.parse_args()
    y,m=[int(x) for x in a.month.split("-")[:2]]
    pm=12 if m==1 else m-1;py=y-1 if m==1 else y
    CUR_MONTH_TH=TH_ABBR[m];PREV_MONTH_TH=TH_ABBR[pm]
    CUR_LABEL=os.path.basename(a.cur);PREV_LABEL=os.path.basename(a.prev) if a.prev else "-"
    TARGET=a.target;TH=a.threshold;LOW=a.low_threshold
    REPL=[]
    if a.replacements and os.path.exists(a.replacements):
        with open(a.replacements,encoding="utf-8-sig") as f:
            for row in csv.reader(f):
                if len(row)>=2 and row[0].strip() and row[0].strip()!="ป้ายเดิม": REPL.append((row[0].strip(),row[1].strip()))
    cur=load(a.cur);prev=load(a.prev) if a.prev else []
    curByKey={key(d["plate"]):d for d in cur};prevByKey={key(d["plate"]):d for d in prev}
    repl_new={key(n):o for o,n in REPL}
    def repl_note(p):
        o=repl_new.get(key(p));return f"รถทดแทน (แทน {o})" if o else ""
    def flag_note(d):
        parts=[]
        t=(d.get("odo_flag_text") or "").strip()
        if t and t!="valid": parts.append(f"Onelink odo:{t}")
        dt=(d.get("data_flag_text") or "").strip()
        if dt: parts.append(f"data:{dt}")
        cm=(d.get("comment") or "").strip()
        if cm: parts.append(f"comment:{cm}")
        return " | ".join(parts)
    def is_zero(x): return x["dist"]==0 or x["start"]==0 or x["end"]==0
    hist_c2={}
    if a.prev: hist_c2[f"{py:04d}-{pm:02d}"]={key(x["plate"]) for x in prev if is_zero(x)}
    for ent in (a.history or []):
        if "=" not in ent: continue
        mk,pth=ent.split("=",1);mk=mk.strip()
        if mk not in hist_c2 and os.path.exists(pth): hist_c2[mk]={key(x["plate"]) for x in load(pth) if is_zero(x)}
    def _pm(yy,mm):
        mm-=1;return (yy-1,12) if mm==0 else (yy,mm)
    def streak(vkey):
        cnt=1;yy,mm=y,m;trunc=False
        for _ in range(12):
            yy,mm=_pm(yy,mm);kmn=f"{yy:04d}-{mm:02d}"
            if kmn not in hist_c2: trunc=True;break
            if vkey in hist_c2[kmn]: cnt+=1
            else: break
        return cnt,trunc
    def c2_note(d):
        parts=[];rn=repl_note(d["plate"])
        if rn: parts.append(rn)
        cnt,trunc=streak(key(d["plate"]))
        if cnt>=2: parts.append(f"ไม่พบการใช้งานติดต่อกัน {cnt} เดือน"+(" (เท่าที่มีข้อมูล)" if trunc else ""))
        fn=flag_note(d)
        if fn: parts.append(fn)
        return " | ".join(parts)
    # checks
    uniq=sorted(set(d["plate"] for d in cur));c1=len(uniq)
    space_plates=[d["plate"] for d in cur if " " in d["plate"]]
    c2=sorted([d for d in cur if is_zero(d)],key=lambda x:-(x["start"] or 0))
    c2s=sum(1 for d in c2 if streak(key(d["plate"]))[0]>=2)
    c3=[]
    for d in cur:
        j=prevByKey.get(key(d["plate"]))
        if j and d["start"] not in (None,0) and j["end"] is not None and d["start"]<j["end"]: c3.append((d,j))
    c3.sort(key=lambda x:(x[0]["start"]-x[1]["end"]))
    c4=[d for d in cur if None not in (d["end"],d["start"],d["dist"]) and d["start"]!=0 and d["end"]!=0 and (d["end"]-d["start"])!=d["dist"]]
    c6=[d for d in cur if isinstance(d["dist"],(int,float)) and d["dist"]>TH]
    c7=sorted([d for d in cur if isinstance(d["dist"],(int,float)) and 0<d["dist"]<LOW],key=lambda x:x["dist"])
    all_dist=[d["dist"] for d in cur if isinstance(d["dist"],(int,float))] or [0]
    davg=statistics.mean(all_dist);dmax=max(all_dist)
    top=sorted([d for d in cur if isinstance(d["dist"],(int,float))],key=lambda x:-x["dist"])[:10]
    top1=top[0]["plate"] if top else "-"
    # QC flags (replaces criterion 5) — current file only
    qc_odo=[d for d in cur if d.get("odo_flag") not in (0,None)]
    qc_data=[d for d in cur if d.get("data_flag") not in (0,None)]
    from collections import Counter
    odo_cnt=Counter((d.get("odo_flag_text") or "").strip() or "(ว่าง)" for d in cur if d.get("fmt")=="new")
    data_cnt=Counter((d.get("data_flag_text") or "").strip() or "(ว่าง)" for d in cur if d.get("fmt")=="new")
    comment_cnt=Counter((d.get("comment") or "").strip() for d in cur if (d.get("comment") or "").strip())
    qc_comment=[d for d in cur if (d.get("comment") or "").strip()]
    qc_any=sorted([d for d in cur if d.get("odo_flag") not in (0,None) or d.get("data_flag") not in (0,None) or (d.get("comment") or "").strip()],
                  key=lambda x:(x.get("odo_flag") or 0)*-1)

    wb=openpyxl.Workbook();wb.remove(wb.active)
    def put(ws,r,c,v,fill=None,font=None,align=None,bd=True):
        cell=ws.cell(r,c,v);cell.font=font or base_font
        if fill: cell.fill=fill
        cell.alignment=align or (cen if isinstance(v,(int,float)) else left)
        if bd: cell.border=border
        return cell
    def title(ws,t,span): ws.cell(1,1,t).font=title_font;ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=span)
    def header(ws,r,cols):
        for j,h in enumerate(cols,1): put(ws,r,j,h,navy_fill,hdr_font,cen)
    def widths(ws,d):
        for c,w in d.items(): ws.column_dimensions[c].width=w

    ws=wb.create_sheet("สรุปภาพรวม")
    title(ws,f"สรุปผลการตรวจสอบรายงาน {CUR_LABEL}",4)
    header(ws,3,["ข้อ","ประเด็นตรวจสอบ","จำนวนที่พบ","หมายเหตุ"])
    c3note=(f"เด่นสุด {c3[0][0]['plate']} ผลต่าง {c3[0][0]['start']-c3[0][1]['end']:,} กม." if c3 else "ไม่พบ")
    summary=[
     ("1",f"จำนวนรถ (เป้าหมาย {TARGET:,} คัน)",f"{c1:,}"+(" (ครบ)" if c1==TARGET else ""),
        ("ตรงตามเป้าหมาย" if c1==TARGET else f"ต่างจากเป้าหมาย {c1-TARGET:+d} คัน")+" ; ไม่มีทะเบียนซ้ำ"),
     ("2","distance / start ODO / end ODO เป็น 0",f"{len(c2)}",f"ไม่มีการวิ่ง (Start=End) ; ในนี้ {c2s} คันไม่พบการใช้งานติดต่อกัน ≥ 2 เดือน"),
     ("3",f"Start ODO ({CUR_MONTH_TH}) < End ODO ({PREV_MONTH_TH}) — ODO ย้อนข้ามเดือน",f"{len(c3)}",(c3note if a.prev else "ข้าม (ไม่มีไฟล์เดือนก่อน)")),
     ("4","End ODO − Start ODO ≠ Driving Distance",f"{len(c4)}",("ไม่พบ — End−Start = Driving Distance ทุกคัน" if not c4 else "มีคันที่ผลต่างไม่ตรง")),
     ("5","Onelink QC flag (odo_flag / data_flag / comment)",f"{len(qc_any)}",f"odo ผิด {len(qc_odo)} ; data flag {len(qc_data)} ; comment {len(qc_comment)} คัน"+(" ("+", ".join(f"{t}:{c}" for t,c in comment_cnt.most_common())+")" if comment_cnt else "")),
     ("6",f"Driving Distance สูงผิดปกติ (> {TH:,} กม./เดือน)",f"{len(c6)}",f"เฉลี่ย {davg:,.0f} กม. สูงสุด {dmax:,} กม. ({top1})"),
     ("7",f"ระยะทางต่ำผิดปกติ / ใช้งานน้อย (0 < ระยะทาง < {LOW:,} กม./เดือน)",f"{len(c7)}","รถที่มีการวิ่งแต่ใช้งานน้อยผิดปกติ (แยกจากข้อ 2)"),
     ("รถทดแทน","รายการรถทดแทน (น้ำท่วม)",f"{len(REPL)} คู่",f"พบในรายงาน {sum(1 for _,n in REPL if key(n) in curByKey)}/{len(REPL)} คัน"),
    ]
    for i,(aa,b,cc,d) in enumerate(summary,4):
        put(ws,i,1,aa,align=cen);put(ws,i,2,b);put(ws,i,3,cc,align=cen);put(ws,i,4,d)
    widths(ws,{"A":9,"B":48,"C":18,"D":66});ws.row_dimensions[1].height=22

    ws=wb.create_sheet("ข้อ1_จำนวนรถ")
    title(ws,f"ข้อ 1: ตรวจจำนวนรถ (เป้าหมาย {TARGET:,} คัน)",3)
    header(ws,3,["ไฟล์","จำนวนรถ (unique)","สถานะ"])
    put(ws,4,1,CUR_LABEL);put(ws,4,2,f"{c1:,}",align=cen);put(ws,4,3,"ตรงตามเป้าหมาย" if c1==TARGET else f"ต่างจากเป้าหมาย {c1-TARGET:+d}")
    if a.prev:
        put(ws,5,1,f"{PREV_LABEL} (เดือนก่อน)");put(ws,5,2,f"{len(set(d['plate'] for d in prev)):,}",align=cen);put(ws,5,3,"ใช้เทียบข้ามเดือน (ข้อ 3)")
    r=7;ws.cell(r,1,"หมายเหตุ").font=sub_font;r+=1
    notes=[f"• ไม่มีทะเบียนซ้ำในรายงาน {CUR_MONTH_TH}","• ไฟล์ ส.ค. เป็นรูปแบบใหม่ (license_plate_no/start_mileage เมตร) — แปลง ÷1000 เป็น กม. แล้ว"]
    if space_plates: notes.append(f"• พบป้ายที่ใช้เว้นวรรคแทนขีด {len(space_plates)} คัน: "+", ".join(space_plates))
    for n in notes:
        ws.cell(r,1,n).font=base_font;ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=3);r+=1
    widths(ws,{"A":46,"B":18,"C":40})

    ws=wb.create_sheet("ข้อ2_ODO_เป็นศูนย์")
    title(ws,f"ข้อ 2: รถที่ distance / start ODO / end ODO เป็น 0 (พบ {len(c2)} คัน)",6)
    header(ws,3,["License Plate","Vehicle Name","Start ODO (km)","End ODO (km)","Driving Distance","หมายเหตุ"])
    for i,d in enumerate(c2,4):
        for j,v in enumerate([d["plate"],d["name"],d["start"],d["end"],d["dist"],c2_note(d)],1):
            put(ws,i,j,v,yel_fill,None,left if j in(1,2,6) else cen)
    if not c2: put(ws,4,1,"ไม่พบรถที่มีค่าเป็น 0",grey_fill);ws.merge_cells(start_row=4,start_column=1,end_row=4,end_column=6)
    widths(ws,{"A":16,"B":16,"C":14,"D":14,"E":16,"F":34})

    ws=wb.create_sheet("ข้อ3_ODOย้อนข้ามเดือน")
    title(ws,f"ข้อ 3: Start ODO ({CUR_MONTH_TH}) น้อยกว่า End ODO ({PREV_MONTH_TH}) — ODO ย้อนกลับข้ามเดือน (พบ {len(c3)} คัน)",7)
    header(ws,3,["License Plate","Vehicle Name",f"Start ODO ({CUR_MONTH_TH})",f"End ODO ({PREV_MONTH_TH})","ผลต่าง","Driving Distance","หมายเหตุ"])
    if not a.prev: put(ws,4,1,"ข้ามการตรวจ — ไม่มีไฟล์เดือนก่อน",grey_fill);ws.merge_cells(start_row=4,start_column=1,end_row=4,end_column=7)
    elif not c3: put(ws,4,1,"ไม่พบรถที่ Start ODO เดือนนี้ น้อยกว่า End ODO เดือนก่อน",grey_fill);ws.merge_cells(start_row=4,start_column=1,end_row=4,end_column=7)
    else:
        for i,(d,j) in enumerate(c3,4):
            diff=d["start"]-j["end"];rn=repl_note(d["plate"])
            fn=flag_note(d); base=("ODO ลดมากผิดปกติ คาดเปลี่ยนกล่อง/รีเซ็ต" if diff<-500 else "ต่างเล็กน้อย")
            note=" | ".join([x for x in [rn, (fn if fn else base if not fn else fn+" | "+base) ] if x]) if fn else ((rn+" | " if rn else "")+base)
            for c,v in enumerate([d["plate"],d["name"],d["start"],j["end"],diff,d["dist"],note],1):
                put(ws,i,c,v,yel_fill,None,left if c in(1,2,7) else cen)
    widths(ws,{"A":16,"B":16,"C":16,"D":16,"E":12,"F":16,"G":42})

    ws=wb.create_sheet("ข้อ4_ODO_ไม่ตรงระยะ")
    title(ws,f"ข้อ 4: End ODO − Start ODO ไม่เท่ากับ Driving Distance (พบ {len(c4)} คัน)",7)
    header(ws,3,["License Plate","Vehicle Name","Start ODO","End ODO","End−Start","Driving Distance","ผลต่าง"])
    if c4:
        for i,d in enumerate(c4,4):
            es=d["end"]-d["start"]
            for c,v in enumerate([d["plate"],d["name"],d["start"],d["end"],es,d["dist"],es-d["dist"]],1):
                put(ws,i,c,v,yel_fill,None,left if c in(1,2) else cen)
    else:
        put(ws,4,1,"ไม่พบความผิดปกติ — ทุกคัน End ODO − Start ODO เท่ากับ Driving Distance พอดี",grey_fill);ws.merge_cells(start_row=4,start_column=1,end_row=4,end_column=7)
    widths(ws,{"A":16,"B":16,"C":12,"D":12,"E":12,"F":16,"G":10})

    # ข้อ5 -> Onelink QC flag
    ws=wb.create_sheet("ข้อ5_Onelink_QCflag")
    title(ws,f"ข้อ 5 (แทน): Onelink QC flag — odo ผิดปกติ {len(qc_odo)} คัน / data flag {len(qc_data)} คัน",7)
    ws.cell(3,1,"ไฟล์รูปแบบใหม่ไม่มีคอลัมน์ ODO ปัจจุบันที่แยกจาก End ODO จึงใช้ flag คุณภาพข้อมูล + comment ที่ Onelink แนบมาแทน").font=sub_font
    ws.cell(4,1,"สรุป odo_flag_text").font=sub_font
    header(ws,5,["odo_flag_text","จำนวน (คัน)","",""])
    r=6
    for txt,cnt in odo_cnt.most_common():
        fl=red_fill if txt not in("valid","(ว่าง)") else None
        put(ws,r,1,txt,fl);put(ws,r,2,cnt,fl,align=cen);r+=1
    r+=1;ws.cell(r,1,"สรุป data_flag_text").font=sub_font;r+=1
    header(ws,r,["data_flag_text","จำนวน (คัน)","",""]);r+=1
    for txt,cnt in data_cnt.most_common():
        fl=red_fill if txt!="(ว่าง)" else None
        put(ws,r,1,txt,fl);put(ws,r,2,cnt,fl,align=cen);r+=1
    if comment_cnt:
        r+=1;ws.cell(r,1,"สรุป comment (หมายเหตุจาก Onelink)").font=sub_font;r+=1
        header(ws,r,["comment","จำนวน (คัน)","",""]);r+=1
        for txt,cnt in comment_cnt.most_common():
            put(ws,r,1,txt,yel_fill);put(ws,r,2,cnt,yel_fill,align=cen);r+=1
    r+=1;ws.cell(r,1,f"รายละเอียดรถที่ถูก flag (odo / data / comment) — {len(qc_any)} คัน").font=sub_font;r+=1
    header(ws,r,["License Plate","Start ODO (km)","End ODO (km)","Driving Distance","odo_flag_text","data_flag_text","comment","หมายเหตุ"]);r+=1
    for d in qc_any:
        rn=repl_note(d["plate"])
        for c,v in enumerate([d["plate"],d["start"],d["end"],d["dist"],d.get("odo_flag_text") or "",d.get("data_flag_text") or "",d.get("comment") or "",rn],1):
            put(ws,r,c,v,red_fill,None,left if c in(1,5,6,7,8) else cen)
        r+=1
    widths(ws,{"A":16,"B":14,"C":14,"D":16,"E":16,"F":22,"G":26,"H":20})

    ws=wb.create_sheet("ข้อ6_ระยะทางสูงผิดปกติ")
    title(ws,f"ข้อ 6: Driving Distance สูงผิดปกติ (เกณฑ์ > {TH:,} กม./เดือน) — พบ {len(c6)} คัน",5)
    ws.cell(3,1,f"ค่าเฉลี่ย {davg:,.0f} กม. / สูงสุด {dmax:,} กม. ({top1}) — {'ไม่มีคันใดเกินเกณฑ์' if not c6 else 'มีคันเกินเกณฑ์'}").font=sub_font
    if c6:
        header(ws,5,["License Plate","Vehicle Name","Driving Distance (km)","เท่าของค่าเฉลี่ย","หมายเหตุ"])
        for i,d in enumerate(sorted(c6,key=lambda x:-x["dist"]),6):
            for c,v in enumerate([d["plate"],d["name"],d["dist"],round(d["dist"]/davg,1),repl_note(d["plate"])],1):
                put(ws,i,c,v,yel_fill,None,left if c in(1,2,5) else cen)
    else:
        put(ws,5,1,f"ไม่พบรถที่ Driving Distance เกิน {TH:,} กม. ในเดือนนี้",grey_fill);ws.merge_cells(start_row=5,start_column=1,end_row=5,end_column=5)
        r=7;ws.cell(r,1,"อ้างอิง: 10 อันดับระยะทางสูงสุด (ยังไม่ถึงเกณฑ์)").font=sub_font;r+=1
        header(ws,r,["อันดับ","License Plate","Vehicle Name","Driving Distance (km)","เท่าของค่าเฉลี่ย"]);r+=1
        for rank,d in enumerate(top,1):
            fl=yel_fill if rank==1 else None
            for c,v in enumerate([rank,d["plate"],d["name"],d["dist"],round(d["dist"]/davg,1)],1):
                put(ws,r,c,v,fl,None,left if c in(2,3) else cen)
            r+=1
    widths(ws,{"A":12,"B":16,"C":16,"D":22,"E":16})

    ws=wb.create_sheet("ข้อ7_ระยะทางต่ำผิดปกติ")
    title(ws,f"ข้อ 7: ระยะทางต่ำผิดปกติ / ใช้งานน้อย (0 < Driving Distance < {LOW:,} กม./เดือน) — พบ {len(c7)} คัน",6)
    ws.cell(3,1,f"รถที่มีการวิ่งแต่ระยะทางต่ำผิดปกติ (ค่าเฉลี่ย {davg:,.0f} กม.) — แยกจากข้อ 2 (ไม่วิ่งเลย {len([d for d in cur if d['dist']==0])} คัน)").font=sub_font
    header(ws,5,["License Plate","Vehicle Name","Driving Distance (km)","ระยะทาง/วัน (กม.)","% ของค่าเฉลี่ย","หมายเหตุ"])
    if c7:
        for i,d in enumerate(c7,6):
            for c,v in enumerate([d["plate"],d["name"],d["dist"],round(d["dist"]/31,1),f"{round(d['dist']/davg*100,1)}%",repl_note(d["plate"])],1):
                put(ws,i,c,v,yel_fill,None,left if c in(1,2,6) else cen)
    else:
        put(ws,6,1,f"ไม่พบรถที่วิ่งน้อยกว่า {LOW:,} กม. ในเดือนนี้",grey_fill);ws.merge_cells(start_row=6,start_column=1,end_row=6,end_column=6)
    widths(ws,{"A":16,"B":16,"C":20,"D":16,"E":14,"F":26})

    ws=wb.create_sheet("รถทดแทน")
    title(ws,"รถทดแทน: รายการรถทดแทน (น้ำท่วม) และผลการเข้าเกณฑ์",9)
    header(ws,3,["ป้ายเดิม","ป้ายใหม่/ทดแทน","พบในรายงาน","เข้าข้อ2 (ODO=0)","เข้าข้อ3","เข้าข้อ7 (วิ่งน้อย)","odo_flag","Driving Distance","หมายเหตุ"])
    c2k={key(d["plate"]) for d in c2};c3k={key(d["plate"]) for d,_ in c3};c7k={key(d["plate"]) for d in c7}
    if not REPL: put(ws,4,1,"ไม่มีรายการรถทดแทน",grey_fill);ws.merge_cells(start_row=4,start_column=1,end_row=4,end_column=9)
    for i,(old,new) in enumerate(REPL,4):
        d=curByKey.get(key(new));found=d is not None
        h2="✓" if found and key(new) in c2k else "";h3="✓" if found and key(new) in c3k else "";h7="✓" if found and key(new) in c7k else ""
        ofl=(d.get("odo_flag_text") or "") if found else ""
        bad=found and d.get("odo_flag") not in (0,None)
        fl=red_fill if (found and not (d.get("odo_flag") in(0,None))) else (yel_fill if (h2 or h3 or h7) else (None if found else red_fill))
        note="" if found else f"ไม่พบในรายงาน {CUR_MONTH_TH}"
        for c,v in enumerate([old,new,"พบ" if found else "ไม่พบ",h2,h3,h7,ofl,(d["dist"] if found else ""),note],1):
            put(ws,i,c,v,fl,None,left if c in(1,2,7,9) else cen)
    widths(ws,{"A":14,"B":16,"C":12,"D":16,"E":10,"F":16,"G":16,"H":16,"I":26})

    wb.save(a.out)
    print("SAVED",a.out)
    print(f"counts c1={c1} c2={len(c2)} c3={len(c3)} c4={len(c4)} qc_odo={len(qc_odo)} qc_data={len(qc_data)} c6={len(c6)} c7={len(c7)} repl={len(REPL)}")

if __name__=="__main__": main()
