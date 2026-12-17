import hashlib
import re
import streamlit as st
from core import export, owner, package, read_report

st.set_page_config(page_title="Follow-ups | C.R. England", page_icon=":material/assignment_turned_in:", layout="wide")
st.html("""
<style>
.block-container{max-width:1020px;padding-top:4.5rem;padding-bottom:2rem}
[data-testid="stHeader"]{background:transparent}
[data-testid="stVerticalBlockBorderWrapper"],[data-testid="stLayoutWrapper"] > [data-testid="stVerticalBlock"][style*="border:"]{background:white}
[data-testid="stFileUploaderDropzone"]{padding:1.55rem;border:1px dashed #90aac5;background:#f7faff}
.eyebrow{font-size:12px;font-weight:750;letter-spacing:2px;color:#345478;display:flex;align-items:center;gap:12px}
.mark{display:inline-block;width:29px;height:14px;transform:skew(-27deg);background:repeating-linear-gradient(90deg,#b62337 0 7px,transparent 7px 10px)}
.headline{font-size:clamp(27px,4vw,38px);font-weight:750;letter-spacing:-1.2px;line-height:1.3;margin:12px 0 5px}
.sub{color:#506883;font-size:15px;margin-bottom:12px}
.numbers{display:grid;grid-template-columns:repeat(3,1fr);background:white;border:1px solid #dde5ef;border-radius:12px;padding:14px 0}
.numbers div{padding:0 6%;border-left:1px solid #e3eaf3}
.numbers div:first-child{border:none}
.numbers span{font-size:12px;font-weight:600;color:#506883}
.numbers strong{display:block;font-size:27px}
</style>
<div class="eyebrow"><i class="mark"></i>C.R. ENGLAND &nbsp; / &nbsp; ROAD SERVICE</div>
<div class="headline">Reporte de follow-ups</div>
<div class="sub">Sube la exportación de Orders Followup Hist Detail para preparar el Excel del equipo.</div>
""")
uploaded=st.file_uploader("Reporte original",type=["xlsx"],label_visibility="collapsed")
if not uploaded:
    st.session_state.pop("report",None)
    st.caption("El archivo se procesa al cargarlo. Después puedes descargar todas las órdenes o elegir responsables.")
    st.stop()

raw=uploaded.getvalue()
key=hashlib.sha256(raw).hexdigest()
if st.session_state.get("report",(None,))[0]!=key:
    st.session_state.pop("report",None)
    try:
        _,items=read_report(raw)
    except ValueError as exc:
        st.error(str(exc))
        st.stop()
    except Exception:
        st.error("No pude leer este libro. Sube el .xlsx original sin contraseña.")
        st.stop()
    st.session_state.report=(key,items)
rows=st.session_state.report[1]
users=sorted({owner(v) for _,v in rows},key=str.casefold)
with st.container(border=True):
    chosen=st.multiselect("Responsables · CREATED BY",users,key="users_"+key,
                          placeholder="Todo el equipo · escribe para buscar")
    filtered=[r for r in rows if not chosen or owner(r[1]) in chosen]
    invalid=sum(k=="INVALID" for k,_ in filtered)
    st.html(f"""<div class="numbers">
    <div><span>Órdenes</span><strong>{len(filtered)}</strong></div>
    <div><span>INVALID</span><strong style="color:#b32436">{invalid}</strong></div>
    <div><span>VALID</span><strong style="color:#08745b">{len(filtered)-invalid}</strong></div></div>""")
    label="Descargar Excel filtrado" if chosen else "Descargar Excel completo"
    suffix="_"+re.sub(r'[^\w.-]','_',chosen[0]) if len(chosen)==1 else "_seleccion" if chosen else ""
    first,second=st.columns(2) if len(chosen)!=1 else (st,None)
    first.download_button(label,export(filtered),"fups"+suffix+".xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",icon=":material/download:",width="stretch",on_click="ignore")
    if second:
        second.download_button("ZIP individual por responsable",package(filtered,chosen or users,"fups",True),
            "fups_individuales.zip",mime="application/zip",icon=":material/folder_zip:",width="stretch",on_click="ignore")
    st.caption("El Excel incluye las órdenes visibles en la selección. Borra el filtro para volver al equipo completo.")
with st.expander("Desglose por responsable"):
    summary=[]
    for user in chosen or users:
        group=[k for k,v in rows if owner(v)==user]
        summary.append({"CREATED BY":user,"INVALID":group.count("INVALID"),"VALID":group.count("VALID"),"Total":len(group)})
    st.dataframe(summary,hide_index=True,width="stretch")
