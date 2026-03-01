import os, io, base64, json, warnings, traceback
warnings.filterwarnings("ignore")
from flask import Flask, request, jsonify, render_template, send_from_directory
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from openpyxl import load_workbook
from matplotlib.patches import Rectangle

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 20 * 1024 * 1024  # 20MB max upload

# ════════════════════════════════════════════
# DATA READING
# ════════════════════════════════════════════
def find_header_row(ws):
    for r in range(1, min(ws.max_row, 200) + 1):
        b = str(ws.cell(row=r, column=2).value or "")
        c = str(ws.cell(row=r, column=3).value or "")
        d = str(ws.cell(row=r, column=4).value or "")
        txt = f"{b} {c} {d}".lower()
        if all(k in txt for k in ("from", "to", "total")):
            return r
    raise ValueError("Header row not found. Expected columns B=From, C=To, D=Total Length.")

def _to_pct(x):
    if x is None: return np.nan
    if isinstance(x, str):
        s = x.strip().replace(",", "")
        if s.upper() in ("#N/A","NA","N/A",""): return np.nan
        if s.endswith("%"):
            try: return float(s[:-1])
            except: return np.nan
        try: return float(s)
        except: return np.nan
    if isinstance(x, (int, float)):
        v = float(x)
        if np.isnan(v): return np.nan
        if 0 <= v <= 1.0 + 1e-6: return v * 100.0
        return v
    return np.nan

def _to_f(x):
    if x is None: return np.nan
    if isinstance(x, str):
        s = x.strip()
        if s.upper() in ("#N/A","NA","N/A",""): return np.nan
        try: return float(s)
        except: return np.nan
    try: return float(x)
    except: return np.nan

def read_borehole(path):
    wb = load_workbook(path, data_only=True)
    ws = wb.active
    hr = find_header_row(ws)
    rows = []
    r = hr + 1
    while r <= ws.max_row:
        vf = ws.cell(r, 2).value
        vt = ws.cell(r, 3).value
        if vf is None and vt is None: break
        f, t = _to_f(vf), _to_f(vt)
        if np.isnan(f) or np.isnan(t) or t <= f: r += 1; continue
        rows.append([f, t, t-f,
            _to_pct(ws.cell(r,6).value),   # TCR
            _to_pct(ws.cell(r,8).value),   # RQD
            str(ws.cell(r,10).value or "NA").strip(),  # Lith  J
            str(ws.cell(r,14).value or "NA").strip(),  # Weath N
            str(ws.cell(r,18).value or "NA").strip(),  # IRS   R
            str(ws.cell(r,20).value or "NA").strip(),  # Zone  T
            _to_f(ws.cell(r,36).value),    # Q    AJ
            _to_f(ws.cell(r,37).value),    # RMR  AK
            _to_f(ws.cell(r,38).value),    # GSI  AL
        ])
        r += 1
    cols = ["From_m","To_m","Length_m","TCR_pct","RQD_pct",
            "Lith","Weathering","IRS","ZoneType","Q","RMR","GSI"]
    df = pd.DataFrame(rows, columns=cols)
    try:
        hole_id = str(ws["C4"].value).strip()
        if not hole_id or hole_id == "None": hole_id = "Borehole"
    except: hole_id = "Borehole"
    return df, float(df["To_m"].max()), hole_id

# ════════════════════════════════════════════
# COLOR TABLES
# ════════════════════════════════════════════
def rqd_col(v):
    if np.isnan(v): return "white"
    if v < 25:  return "#ff0000"
    if v < 50:  return "#ff7f00"
    if v < 75:  return "#ffd700"
    if v < 90:  return "#008000"
    return "#0000ff"

WEATH_C = {"W1":"#0b3d91","W2":"#2ca02c","W3":"#ffd700","W4":"#ff8c00","W5":"#ff0000","W6":"#8b0000","NA":"white"}
WEATH_D = {"W1":"Fresh","W2":"Slightly weathered","W3":"Moderately weathered","W4":"Highly weathered","W5":"Completely weathered","W6":"Soil"}
IRS_C   = {"R0":"#8b0000","R1":"#ff0000","R2":"#ff8c00","R3":"#ffd700","R4":"#2ca02c","R5":"#1e90ff","R6":"#00008b","NA":"white"}
IRS_D   = {"R0":"<1 MPa","R1":"1-5 MPa","R2":"5-25 MPa","R3":"25-50 MPa","R4":"50-100 MPa","R5":"100-250 MPa","R6":">250 MPa"}
ZONE_C  = {"JNT":"#1f77b4","MAS":"#7f7f7f","FLT":"#d62728","BRK":"#ff7f0e","LOST":"#2b2b2b","NA":"white"}
ZONE_D  = {"JNT":"Jointed rock","MAS":"Massive","FLT":"Fault","BRK":"Broken core","LOST":"Lost core"}
LITH_C  = {"OVB":"#d8c8a8","SOIL":"#a67c52","SL":"#e0e0e0","GRT":"#f2b6b6","GDI":"#f0c8c8","TNT":"#d9d9d9","DIO":"#7f8f7a","DY_DIO":"#5f6f5b","GRT_BRX":"#b06b5a","MTS":"#9a7bbd","NA":"white"}
LITH_D  = {"DIO":"Diorite","DY_DIO":"Dyke/Diorite","GRT":"Granite","GRT_BRX":"Granitic Breccia","GDI":"Granodiorite","MTS":"Metasomatites","OVB":"Overburden","SOIL":"Soil","TNT":"Tonalite","SL":"Sample Loss","NA":"Non-Available"}
Q_CLS   = [("Exc. poor",0.001,0.01,"#b22222"),("Ext. poor",0.01,0.1,"#ff0000"),("Very poor",0.1,1.0,"#ff7f00"),("Poor",1.0,4.0,"#ffd700"),("Fair",4.0,10.0,"#9acd32"),("Good",10.0,40.0,"#008000"),("Very good",40.0,100.0,"#1e90ff"),("Ext. good",100.0,400.0,"#0000ff"),("Exc. good",400.0,1000.0,"#00008b")]
Q_TICKS = [0.001,0.01,0.1,1,4,10,40,100,400,1000]
RMR_B   = [("Very poor",0,20,"#b22222"),("Poor",20,40,"#ff0000"),("Fair",40,60,"#ffd700"),("Good",60,80,"#008000"),("Very good",80,100,"#0000ff")]
GSI_B   = RMR_B[:]

def lc(c): return LITH_C.get((c or "NA").strip().upper(),"#eeeeee")
def zc(c): return ZONE_C.get((c or "NA").strip().upper(),"#eeeeee")
def zn(x):
    if x is None: return "NA"
    s = str(x).strip().upper()
    if s in ("","#N/A","N/A","NA"): return "NA"
    return "JNT" if s=="VN" else s
def nc(x):
    if x is None: return "NA"
    s = str(x).strip().upper()
    if s in ("","#N/A","N/A","NA"): return "NA"
    return s[:2] if len(s)>=2 and s[0] in ("W","R") and s[1].isdigit() else s
def qbin(q):
    if np.isnan(q): return np.nan
    q = max(min(q,1000.),0.001)
    for i in range(len(Q_TICKS)-1):
        if Q_TICKS[i]<=q<Q_TICKS[i+1]:
            lo,hi=Q_TICKS[i],Q_TICKS[i+1]
            return i+(q-lo)/(hi-lo)
    return len(Q_TICKS)-1
def qcol(q):
    if np.isnan(q): return "white"
    for _,lo,hi,col in Q_CLS:
        if lo<=q<hi: return col
    return Q_CLS[-1][3] if q>=Q_CLS[-1][2] else Q_CLS[0][3]
def bcol(v,bands):
    if np.isnan(v): return "white"
    for _,lo,hi,col in bands:
        if lo<=v<hi: return col
    return bands[-1][3] if v>=bands[-1][2] else bands[0][3]

# ════════════════════════════════════════════
# PLOT GENERATION
# ════════════════════════════════════════════
def fig_b64(fig):
    buf=io.BytesIO(); fig.savefig(buf,format="png",dpi=180,bbox_inches="tight"); buf.seek(0)
    return base64.b64encode(buf.read()).decode()

def make_plots(df, final_depth, hole_id):
    df=df.copy()
    df["Weathering"]=df["Weathering"].apply(nc)
    df["IRS"]=df["IRS"].apply(nc)
    df["Lith"]=df["Lith"].apply(lambda x: str(x).strip().upper() if x else "NA")
    df["ZoneType"]=df["ZoneType"].apply(zn)
    df["Q_bin"]=df["Q"].apply(qbin)

    PL=100.; n_pages=int(np.ceil(final_depth/PL))
    results=[]

    def ttv(ax,ticks,labels):
        ax.set_xticks(ticks); ax.set_xticklabels(labels,rotation=90,va="bottom")
        ax.xaxis.tick_top(); ax.tick_params(axis="x",pad=2)

    for p in range(n_pages):
        ps=p*PL; pl=ps+PL; pe=min(pl,final_depth)
        dfp=df[(df["To_m"]>ps)&(df["From_m"]<pe)].copy()
        if dfp.empty: continue
        dfp["DF"]=dfp["From_m"].clip(lower=ps,upper=pe)
        dfp["DT"]=dfp["To_m"].clip(lower=ps,upper=pe)
        dfp["DL"]=dfp["DT"]-dfp["DF"]

        fig=plt.figure(figsize=(16,18),constrained_layout=False)
        gs=fig.add_gridspec(2,9,height_ratios=[20,6],
            left=0.06,right=0.985,top=0.90,bottom=0.06,hspace=0.05,wspace=0.15)
        axes=[fig.add_subplot(gs[0,i]) for i in range(9)]
        al=fig.add_subplot(gs[1,:]); al.axis("off")
        fig.suptitle(f"{hole_id} - Borehole Visualization | {int(ps)}-{int(pe)} m | Page {p+1}/{n_pages}",
                     fontsize=14,fontweight="bold",y=0.965)

        yt=np.arange(ps,pe+0.001,5.)
        for ax in axes: ax.set_ylim(pl,ps); ax.grid(True,axis="y",linewidth=0.3,alpha=0.35)
        axes[0].set_yticks(yt); axes[0].set_ylabel("Depth (m)")
        for ax in axes[1:]: ax.set_yticks(yt); ax.set_yticklabels([])

        def bar(ax,df,col,color_fn,xlim,ticks,tlabels,title):
            ax.set_title(title,fontsize=10,pad=10); ax.set_xlim(0,xlim); ttv(ax,ticks,tlabels)
            for _,r in df.iterrows():
                v=r[col]
                if not (isinstance(v,float) and np.isnan(v)):
                    ax.barh(y=r["DF"],width=v,height=r["DL"],left=0,align="edge",
                            color=color_fn(v),edgecolor="black",linewidth=0.25)

        def cat_bar(ax,df,col,cmap,order,xlim,ticks,tlabels,title):
            ax.set_title(title,fontsize=10,pad=10); ax.set_xlim(0,xlim); ttv(ax,ticks,tlabels)
            to_x={v:i+1 for i,v in enumerate(order)}
            for _,r in df.iterrows():
                v=r[col]
                if v not in to_x: continue
                ax.barh(y=r["DF"],width=to_x[v],height=r["DL"],left=0,align="edge",
                        color=cmap.get(v,"white"),edgecolor="black",linewidth=0.25)

        # 1 Lith
        ax=axes[0]; ax.set_title("Lithology",fontsize=10,pad=10); ax.set_xlim(0,1); ax.set_xticks([])
        for _,r in dfp.iterrows(): ax.add_patch(Rectangle((0,r["DF"]),1,r["DL"],facecolor=lc(r["Lith"]),edgecolor="black",linewidth=0.25))
        # 2 Zone
        ax=axes[1]; ax.set_title("Zone Type",fontsize=10,pad=10); ax.set_xlim(0,1); ax.set_xticks([])
        for _,r in dfp.iterrows(): ax.add_patch(Rectangle((0,r["DF"]),1,r["DL"],facecolor=zc(r["ZoneType"]),edgecolor="black",linewidth=0.25))
        # 3 TCR
        bar(axes[2],dfp,"TCR_pct",rqd_col,100,[0,25,50,75,90,100],["0","25","50","75","90","100"],"TCR %")
        # 4 RQD
        bar(axes[3],dfp,"RQD_pct",rqd_col,100,[0,25,50,75,90,100],["0","25","50","75","90","100"],"RQD %")
        # 5 Weathering
        cat_bar(axes[4],dfp,"Weathering",WEATH_C,["W1","W2","W3","W4","W5","W6"],6,[1,2,3,4,5,6],["W1","W2","W3","W4","W5","W6"],"Weathering")
        # 6 IRS
        io_=["R0","R1","R2","R3","R4","R5","R6"]; itx={rr:i for i,rr in enumerate(io_)}
        ax=axes[5]; ax.set_title("IRS",fontsize=10,pad=10); ax.set_xlim(0,6); ttv(ax,[0,1,2,3,4,5,6],io_)
        for _,r in dfp.iterrows():
            s=r["IRS"]
            if s in itx: ax.barh(y=r["DF"],width=itx[s],height=r["DL"],left=0,align="edge",color=IRS_C.get(s,"white"),edgecolor="black",linewidth=0.25)
        # 7 Q
        ax=axes[6]; ax.set_title("Q'",fontsize=10,pad=10); ax.set_xlim(0,len(Q_TICKS)-1); ttv(ax,list(range(len(Q_TICKS))),[str(t) for t in Q_TICKS])
        for _,r in dfp.iterrows():
            xb=r["Q_bin"]
            if not np.isnan(xb): ax.barh(y=r["DF"],width=xb,height=r["DL"],left=0,align="edge",color=qcol(r["Q"]),edgecolor="black",linewidth=0.25)
        # 8 RMR
        bar(axes[7],dfp,"RMR",lambda v: bcol(v,RMR_B),100,[0,20,40,60,80,100],["0","20","40","60","80","100"],"RMR'89")
        # 9 GSI
        bar(axes[8],dfp,"GSI",lambda v: bcol(v,GSI_B),100,[0,20,40,60,80,100],["0","20","40","60","80","100"],"GSI")

        # ── LEGEND ──
        al.cla(); al.axis("off")
        al.add_patch(Rectangle((0,0),1,1,fill=False,linewidth=1))
        rs=0.52; al.plot([0,1],[rs,rs],color="black",linewidth=1)
        r1=[0,.25,.50,.75,1.]; r2=[0,.50,.75,1.]
        for x in r1[1:-1]: al.plot([x,x],[rs,1],color="black",linewidth=1)
        for x in r2[1:-1]: al.plot([x,x],[0,rs],color="black",linewidth=1)

        def ct(x0,x1,y1,t): al.text((x0+x1)/2,y1-.05,t,ha="center",va="top",fontsize=10,fontweight="bold")
        def di(x0,x1,y0,y1,items,fs=9,bw=0.03):
            lx=x0+.02; top=y1-.14; bot=y0+.06
            if not items: al.text((x0+x1)/2,(y0+y1)/2,"—",ha="center",va="center",fontsize=fs); return
            n=len(items); step=max((top-bot)/max(n-1,1),.04); y=top
            for col,lbl in items:
                al.add_patch(Rectangle((lx,y-.018),bw,.030,facecolor=col,edgecolor="black",linewidth=0.8))
                al.text(lx+bw+.02,y-.004,lbl,ha="left",va="center",fontsize=fs); y-=step
        def di2(x0,x1,y0,y1,items,fs=8.2,bw=.025,cg=.04):
            if not items: al.text((x0+x1)/2,(y0+y1)/2,"—",ha="center",va="center",fontsize=fs); return
            il=x0+.02; ir=x1-.02; it=y1-.14; ib=y0+.06; w=ir-il; cw=(w-cg)/2
            n=len(items); nl=(n+1)//2
            def dc(cx,ci):
                nc_=len(ci); st=max((it-ib)/max(nc_-1,1),.045); y=it
                for col,lbl in ci:
                    al.add_patch(Rectangle((cx,y-.018),bw,.030,facecolor=col,edgecolor="black",linewidth=0.8))
                    al.text(cx+bw+.018,y-.004,lbl,ha="left",va="center",fontsize=fs); y-=st
            if items[:nl]: dc(il,items[:nl])
            if items[nl:]: dc(il+cw+cg,items[nl:])

        pl_raw=[str(x).strip().upper() for x in df["Lith"].dropna().unique()]
        li=[]
        if "NA" in pl_raw: li.append((lc("NA"),"Non-Available"))
        for c in sorted([x for x in pl_raw if x!="NA"]): li.append((lc(c),LITH_D.get(c,c)))
        pz=[str(z).strip().upper() for z in df["ZoneType"].dropna().unique() if str(z).strip().upper() not in ("","NA")]
        zi=[(zc(z),ZONE_D.get(z,z)) for z in ["MAS","JNT","FLT","BRK","LOST"] if z in set(pz)]
        wi=[(WEATH_C[k],f"{k} - {WEATH_D[k]}") for k in ["W1","W2","W3","W4","W5","W6"]]
        ii=[(IRS_C[k],f"{k} - {IRS_D[k]}") for k in ["R0","R1","R2","R3","R4","R5","R6"]]
        qi=[(col,f"{n} ({lo:g}-{hi:g})") for n,lo,hi,col in Q_CLS]
        ri=[(col,f"{n} ({lo}-{hi})") for n,lo,hi,col in RMR_B]
        gi=[(col,f"{n} ({lo}-{hi})") for n,lo,hi,col in GSI_B]

        ct(r1[0],r1[1],1,"Lithology"); di(r1[0],r1[1],rs,1,li)
        ct(r1[1],r1[2],1,"Zone Type"); di(r1[1],r1[2],rs,1,zi)
        ct(r1[2],r1[3],1,"Weathering"); di(r1[2],r1[3],rs,1,wi,fs=8.5)
        ct(r1[3],r1[4],1,"IRS (Intact Rock Strength)"); di(r1[3],r1[4],rs,1,ii,fs=8.5)
        ct(r2[0],r2[1],rs,"Q' Classes"); di2(r2[0],r2[1],0,rs,qi)
        ct(r2[1],r2[2],rs,"RMR'89"); di(r2[1],r2[2],0,rs,ri,fs=8.5,bw=.025)
        ct(r2[2],r2[3],rs,"GSI"); di(r2[2],r2[3],0,rs,gi,fs=8.5,bw=.025)

        b64=fig_b64(fig); plt.close(fig)
        results.append({"page":p+1,"start":int(ps),"end":int(pe),"b64":b64})
    return results

# ════════════════════════════════════════════
# ROUTES
# ════════════════════════════════════════════
@app.route("/")
def index():
    return render_template("index.html")

@app.route("/generate", methods=["POST"])
def generate():
    if "file" not in request.files:
        return jsonify({"error": "No file uploaded"}), 400
    f = request.files["file"]
    if not f.filename.endswith((".xlsx",".xls")):
        return jsonify({"error": "Please upload an Excel file (.xlsx or .xls)"}), 400
    tmp = "/tmp/upload_logicore.xlsx"
    f.save(tmp)
    try:
        df, final_depth, hole_id = read_borehole(tmp)
        if df.empty:
            return jsonify({"error": "No valid interval data found in the file"}), 400
        pages = make_plots(df, final_depth, hole_id)
        avg_rqd  = float(np.nansum(df["RQD_pct"]*df["Length_m"])/np.nansum(df.loc[df["RQD_pct"].notna(),"Length_m"])) if df["RQD_pct"].notna().any() else None
        avg_core = float(np.nansum(df["TCR_pct"]*df["Length_m"])/np.nansum(df.loc[df["TCR_pct"].notna(),"Length_m"])) if df["TCR_pct"].notna().any() else None
        return jsonify({
            "hole_id": hole_id,
            "final_depth": round(float(final_depth), 2),
            "n_intervals": int(len(df)),
            "n_pages": len(pages),
            "avg_rqd":  round(avg_rqd, 2)  if avg_rqd  else None,
            "avg_core": round(avg_core, 2) if avg_core else None,
            "pages": pages
        })
    except Exception as e:
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=False)
