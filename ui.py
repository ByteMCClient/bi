import streamlit as st

CSS = """<style>
.stApp{background:radial-gradient(1200px 500px at 85% -10%,#1d3f8f 0%,transparent 60%),#07122e}
header[data-testid="stHeader"]{background:transparent}
.hero{position:relative;overflow:hidden;border-radius:22px;padding:34px 28px;margin-bottom:18px;
 background:linear-gradient(120deg,#0b2262,#123a9c,#0b2262);background-size:220% 220%;animation:flow 8s ease infinite;border:1px solid #ffffff22}
.hero h1{margin:0;padding:0;font-size:clamp(2rem,5vw,3.4rem);font-weight:800;color:#fff;animation:rise .8s ease both}
.hero h1 span{background:linear-gradient(90deg,#ff7a1a,#ffc08a,#ff7a1a);background-size:200% auto;-webkit-background-clip:text;background-clip:text;color:transparent;animation:shine 3s linear infinite}
.hero p{color:#dbe5ff;margin:10px 0 0;animation:rise 1.1s ease both}
.orb{position:absolute;right:-40px;top:-50px;width:190px;height:190px;border-radius:50%;background:#ff7a1a55;filter:blur(8px);animation:float 6s ease-in-out infinite}
.dev{display:flex;flex-wrap:wrap;gap:14px;align-items:center;background:#fff;color:#0b2262;border-radius:16px;padding:14px 18px;border-left:7px solid #ff7a1a;margin-bottom:18px;animation:rise 1.2s ease both}
.dev .av{width:50px;height:50px;border-radius:50%;background:#ff7a1a;color:#fff;display:grid;place-items:center;font-size:1.5rem;font-weight:800}
.dev b{display:block;font-size:1.1rem}.dev small{color:#53618a}
.chip{background:#eef2ff;border-radius:30px;padding:6px 13px;color:#0b2262!important;text-decoration:none!important;font-size:.9rem}
.steps{display:grid;grid-template-columns:repeat(auto-fit,minmax(180px,1fr));gap:12px;margin-bottom:16px}
.step{border:1px solid #ffffff26;background:#ffffff0d;border-radius:14px;padding:13px;color:#fff;transition:.3s}
.step:hover{transform:translateY(-4px);border-color:#ff7a1a}.step i{color:#ff7a1a;font-style:normal;font-weight:800;margin-right:8px}
[data-testid="stFileUploaderDropzone"]{background:#0f2158;border:2px dashed #ff7a1a;border-radius:16px;transition:.3s}
[data-testid="stFileUploaderDropzone"]:hover{background:#16307c;transform:scale(1.015);box-shadow:0 0 22px #ff7a1a55}
.stButton button,.stDownloadButton button,[data-testid="stFileUploaderDropzone"] button{background:linear-gradient(90deg,#ff7a1a,#ff9b3d);color:#fff;border:0;border-radius:30px;font-weight:700;transition:.25s}
.stButton button:hover,.stDownloadButton button:hover{transform:translateY(-3px);box-shadow:0 8px 24px #ff7a1a80;color:#fff}
.stButton button{width:100%;padding:.8rem}
.stButton button:disabled{background:#33436f;color:#aab4d4}
@keyframes flow{0%,100%{background-position:0 50%}50%{background-position:100% 50%}}
@keyframes rise{from{opacity:0;transform:translateY(18px)}to{opacity:1;transform:none}}
@keyframes shine{to{background-position:200% center}}
@keyframes float{50%{transform:translate(-30px,35px) scale(1.15)}}
@media (prefers-reduced-motion:reduce){*{animation:none!important;transition:none!important}}
</style>"""

HEAD = """<div class="hero"><div class="orb"></div><h1>Bajaj Life <span>BI Helper</span></h1>
<p>Upload two Benefit Illustrations. Get a formula-based Excel comparison.</p></div>
<div class="dev"><div class="av">M</div><div><small>Developed by</small><b>Manish</b><small>Emp code: 450221</small></div>
<a class="chip" href="mailto:manish.269@bajajlife.com">✉️ manish.269@bajajlife.com</a>
<a class="chip" href="tel:8882227764">📞 8882227764</a></div>
<div class="steps"><div class="step"><i>1</i>Upload the BIs</div><div class="step"><i>2</i>Create comparison</div><div class="step"><i>3</i>Check and download</div></div>"""

def header():
    st.markdown(CSS + HEAD, unsafe_allow_html=True)
