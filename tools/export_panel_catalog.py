import sys,json
sys.path.insert(0,'.')
import app
from curriculum import curriculum_key
out={}
for prog,opts in app.CURRICULUM_OPTIONS.items():
    for co in opts:
        try: wb=app.load_program_workbook(prog,co)
        except Exception as e: print('ERR',prog,co,e); continue
        key=curriculum_key(prog,co)
        mk=wb["Master_MK"].fillna(""); cp=wb["Master_CPMK"].fillna(""); rps=wb["RPS_Pertemuan"].fillna("")
        courses=[]
        for _,m in mk.iterrows():
            c=cp[(cp.kode_mk.astype(str)==str(m.kode_mk))&(cp.get("id_penawaran","").astype(str)==str(m.get("id_penawaran","")))] if "id_penawaran" in cp else cp[cp.kode_mk.astype(str)==str(m.kode_mk)]
            r=rps[(rps.kode_mk.astype(str)==str(m.kode_mk))&(rps.get("id_penawaran","").astype(str)==str(m.get("id_penawaran","")))] if "id_penawaran" in rps else rps[rps.kode_mk.astype(str)==str(m.kode_mk)]
            wk=r.assign(b=r.bobot.map(app.as_float)).groupby("kode_cpmk").b.sum().to_dict() if len(r) else {}
            lst=[]
            for _,x in c.iterrows():
                code=str(x.kode_cpmk)
                b=x.get("bobot_cpmk_mk_persen",None)
                b=float(b) if b not in (None,"") and b==b else wk.get(code,0)
                lst.append({"k":code,"t":str(x.get("deskripsi_cpmk","")),"ik":str(x.get("kode_ik","")),"cpl":str(x.get("kode_cpl","")),"b":round(float(b),2)})
            courses.append({"kode":str(m.kode_mk),"nama":str(m.nama_mk),"smt":int(app.as_int(m.semester)),"sks":int(app.as_int(m.get("total_sks"),app.as_int(m.sks_teori)+app.as_int(m.sks_praktek))),"cpmk":lst})
        out[key]=courses
        print(key,len(courses),sum(len(c["cpmk"]) for c in courses), sum(1 for c in courses if abs(sum(x["b"] for x in c["cpmk"])-100)>1))
json.dump(out,open('/tmp/claude-0/s/436321098217/scratchpad/mk.json','w'),ensure_ascii=False,separators=(',',':'))
