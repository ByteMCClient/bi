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

EXTRA = '<style>\n.stApp{background:#050d24}\n.bg{position:fixed;inset:0;overflow:hidden;pointer-events:none;z-index:0}\n[data-testid="stMainBlockContainer"]{position:relative;z-index:1}\n.bg .grid{position:absolute;inset:-60px;background-image:linear-gradient(#4f7cff1c 1px,transparent 1px),linear-gradient(90deg,#4f7cff1c 1px,transparent 1px);background-size:60px 60px;animation:grid 5s linear infinite}\n.chart{position:absolute;bottom:0;left:0;display:flex;align-items:flex-end;gap:18px;height:55vh;width:max-content;animation:scroll 40s linear infinite;opacity:.33}\n.c{width:12px;border-radius:3px;background:#ff7a1a;position:relative;transform-origin:bottom;animation:candle 2.6s ease-in-out infinite alternate}\n.c:nth-child(3n){background:#fff}.c:nth-child(4n){background:#3b82f6}\n.c:before{content:"";position:absolute;left:5px;top:-18px;bottom:-12px;width:2px;background:inherit}\n.fl{position:absolute;bottom:-60px;font-style:normal;animation:up linear infinite;opacity:.5;color:#ffb066;font-weight:800}\n.tape{overflow:hidden;white-space:nowrap;border-radius:30px;background:#ff7a1a;color:#fff;font-weight:700;padding:7px 0;margin-bottom:14px}\n.tape div{display:inline-block;animation:scroll 22s linear infinite}\n.hero{box-shadow:0 0 30px #3b82f655}\n.dev{animation:rise 1s ease both,bob 4s 1s ease-in-out infinite}\n.dev .av{animation:ring 2s infinite}\n.chip{display:inline-block;animation:bob 3s ease-in-out infinite;transition:.3s}\n.chip:hover{background:#ff7a1a;color:#fff!important;transform:scale(1.1) rotate(-2deg)}\n.step{animation:bob 4s ease-in-out infinite;backdrop-filter:blur(6px)}\n.step:nth-child(2){animation-delay:.5s}.step:nth-child(3){animation-delay:1s}\n.step i{display:inline-block;animation:flip 3s infinite}\n[data-testid="stFileUploaderDropzone"]{animation:border 2.5s linear infinite}\n[data-testid="stFileUploader"] label p{animation:glow 2s ease-in-out infinite alternate}\n.stButton button:not(:disabled),.stDownloadButton button,[data-testid="stFileUploaderDropzone"] button{background-size:250% auto;background-image:linear-gradient(90deg,#ff7a1a,#ffb347,#ff5e00,#ff7a1a);animation:shine 2.5s linear infinite,ring 2s infinite}\nbutton:active{transform:scale(.93)!important}\n[data-baseweb="input"]{transition:.3s}[data-baseweb="input"]:focus-within{box-shadow:0 0 20px #ff7a1a;transform:scale(1.01)}\n[data-baseweb="tab"]{transition:.25s}[data-baseweb="tab"]:hover{transform:translateY(-3px);color:#ff7a1a}\n[data-testid="stAlert"],[data-testid="stDataFrame"],h3{animation:rise .7s ease both}\n@keyframes grid{to{transform:translate(60px,60px)}}\n@keyframes scroll{to{transform:translateX(-50%)}}\n@keyframes candle{from{transform:scaleY(.55)}to{transform:scaleY(1.1)}}\n@keyframes up{to{transform:translateY(-115vh) rotate(360deg)}}\n@keyframes bob{50%{translate:0 -6px}}\n@keyframes ring{0%{box-shadow:0 0 0 0 #ff7a1aaa}100%{box-shadow:0 0 0 14px #ff7a1a00}}\n@keyframes flip{50%{transform:rotateY(360deg)}}\n@keyframes border{33%{border-color:#fff}66%{border-color:#3b82f6}}\n@keyframes glow{to{text-shadow:0 0 14px #ff7a1a}}\n@media (prefers-reduced-motion:reduce){*{animation:none!important;transition:none!important}}\n</style>'

def header():
    import random
    r = random.Random(7)
    candles = "".join(f'<div class="c" style="height:{r.randint(12, 45) + i % 30}%;animation-delay:-{i % 9 * .3:.1f}s"></div>' for i in range(60))
    icons = ["₹", "🛡️", "📈", "☂️", "🪙", "💰", "❤️", "🏠", "₹", "📊", "🛡️", "🪙", "📈", "₹"]
    floats = "".join(f'<i class="fl" style="left:{i * 7 + 1}%;font-size:{r.randint(20, 40)}px;animation-duration:{r.randint(11, 24)}s;animation-delay:-{r.randint(0, 20)}s">{x}</i>' for i, x in enumerate(icons))
    words = "🛡️ Life Cover • 📈 Guaranteed Income • 💰 Maturity Benefit • 📊 IRR Comparison • ☂️ Protection • "
    st.markdown(CSS + EXTRA + f'<div class="bg"><div class="grid"></div><div class="chart">{candles * 2}</div>{floats}</div>'
                + f'<div class="tape"><div>{words * 8}</div></div>' + HEAD, unsafe_allow_html=True)
