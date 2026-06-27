"""
Big Dutchman Weekly Report Generator — Render deployment
"""
import base64, json, os, re, shutil, subprocess, sys, tempfile
from pathlib import Path
from flask import Flask, request, send_file, Response, jsonify

app = Flask(__name__)

BASE_DIR    = os.path.dirname(os.path.abspath(__file__))
TEMPLATE    = os.path.join(BASE_DIR, "template.pptx")
SCRIPTS     = os.path.join(BASE_DIR, "pptx_scripts")

def run(cmd):
    return subprocess.run(cmd, shell=True, capture_output=True, text=True)

def do_generate(data, image_files, output_path):
    work = tempfile.mkdtemp(prefix="bd_")
    unp  = f"{work}/unpacked"
    out  = f"{work}/output.pptx"
    py   = sys.executable

    try:
        shutil.copy(TEMPLATE, f"{work}/template.pptx")
        run(f'PYTHONPATH="{SCRIPTS}/office" "{py}" "{SCRIPTS}/office/unpack.py" "{work}/template.pptx" "{unp}/"')

        week_no      = data.get("week_no", "")
        report_date  = data.get("report_date", "")
        oc_no        = data.get("oc_no", "")
        progress_pct = float(data.get("progress_pct", 0))
        not_pct      = round(100 - progress_pct, 1)
        bullets      = data.get("bullets", [])

        # Slide 1
        s1 = open(f"{unp}/ppt/slides/slide1.xml").read()
        s1 = re.sub(r"Report weekly \d+ update on [^<]+",
                    f"Report weekly {week_no} update on {report_date}", s1)
        s1 = re.sub(r"OC No\. : [^<]*", f"OC No. : {oc_no}", s1)
        open(f"{unp}/ppt/slides/slide1.xml","w").write(s1)

        # Photos
        media = f"{unp}/ppt/media"
        user_imgs = []
        for i, (img_bytes, img_name) in enumerate(image_files[:10]):
            ext  = Path(img_name).suffix.lower() or ".jpg"
            dest = f"user_{i+1}{ext}"
            open(f"{media}/{dest}", "wb").write(img_bytes)
            user_imgs.append(dest)

        orig = ["image15.jpg","image16.jpg","image17.jpg","image18.jpg","image19.jpg"]
        for i in range(5):
            rp = f"{unp}/ppt/slides/_rels/slide{i+2}.xml.rels"
            if i < len(user_imgs):
                rc = open(rp).read().replace(f"../media/{orig[i]}", f"../media/{user_imgs[i]}")
                open(rp,"w").write(rc)

        if len(user_imgs) > 5:
            new_rids = []
            for i in range(min(len(user_imgs)-5, 5)):
                r = run(f'"{py}" "{SCRIPTS}/add_slide.py" "{unp}/" slide2.xml')
                rid = next((l.strip() for l in r.stdout.split("\n") if "<p:sldId" in l), "")
                new_rids.append(rid)
                slides = sorted([f for f in os.listdir(f"{unp}/ppt/slides")
                                 if re.match(r"slide\d+\.xml$", f)],
                                key=lambda f: int(re.search(r"\d+", f).group()))
                nr = f"{unp}/ppt/slides/_rels/{slides[-1]}.rels"
                if os.path.exists(nr):
                    rc = open(nr).read()
                    rc = re.sub(r"\.\./media/image15\.jpg", f"../media/{user_imgs[5+i]}", rc)
                    open(nr,"w").write(rc)
            if new_rids:
                pres = open(f"{unp}/ppt/presentation.xml").read()
                anchor = '<p:sldId id="631" r:id="rId7"/>'
                pres = pres.replace(anchor, anchor+"\n    "+"\n    ".join(new_rids), 1)
                open(f"{unp}/ppt/presentation.xml","w").write(pres)

        # Charts
        c2 = open(f"{unp}/ppt/charts/chart2.xml").read()
        c2 = re.sub(r'(<c:pt idx="0">\n\s*<c:v>)0(</c:v>)', f'\\g<1>{progress_pct}\\2', c2)
        open(f"{unp}/ppt/charts/chart2.xml","w").write(c2)

        s7 = open(f"{unp}/ppt/slides/slide7.xml").read()
        s7 = re.sub(r"PROGRESS \(\d+(?:\.\d+)?%\)", f"PROGRESS ({progress_pct}%)", s7)
        open(f"{unp}/ppt/slides/slide7.xml","w").write(s7)

        c3 = open(f"{unp}/ppt/charts/chart3.xml").read()
        c3 = re.sub(
            r'(<c:numCache>.*?<c:pt idx="0">\n\s*<c:v>)0(</c:v>.*?<c:pt idx="1">\n\s*<c:v>)100(</c:v>)',
            lambda m: m.group(0).replace(">0<",f">{progress_pct}<").replace(">100<",f">{not_pct}<"),
            c3, flags=re.DOTALL)
        open(f"{unp}/ppt/charts/chart3.xml","w").write(c3)

        s8 = open(f"{unp}/ppt/slides/slide8.xml").read()
        s8 = s8.replace(">0 %<", f">{progress_pct} %<", 1)
        s8 = s8.replace(">100 %<", f">{not_pct} %<", 1)
        open(f"{unp}/ppt/slides/slide8.xml","w").write(s8)

        # Summarize
        if bullets:
            s9 = open(f"{unp}/ppt/slides/slide9.xml").read()
            o1 = "A discussion was held with the customer regarding the materials and equipment required for the electrical system installation."
            o2 = "The electrical installation contractor is scheduled to commence work on Sunday, 21 June 2026."
            s9 = s9.replace(o1, bullets[0])
            s9 = s9.replace(o2, bullets[1] if len(bullets)>1 else "")
            open(f"{unp}/ppt/slides/slide9.xml","w").write(s9)

        run(f'cd "{SCRIPTS}" && "{py}" clean.py "{unp}/"')
        r = run(f'cd "{SCRIPTS}/office" && "{py}" pack.py "{unp}/" "{out}" --original "{work}/template.pptx" --validate false')
        if r.returncode != 0:
            return False, r.stderr
        shutil.copy(out, output_path)
        return True, None
    finally:
        shutil.rmtree(work, ignore_errors=True)


@app.route("/")
def index():
    return Response(open(os.path.join(BASE_DIR,"index.html")).read(), mimetype="text/html")

@app.route("/generate", methods=["POST"])
def generate():
    try:
        form = request.form
        data = {
            "week_no":      form.get("week_no",""),
            "report_date":  form.get("report_date",""),
            "oc_no":        form.get("oc_no",""),
            "farm_name":    form.get("farm_name",""),
            "engineer":     form.get("engineer",""),
            "progress_pct": form.get("progress_pct","0"),
            "bullets":      json.loads(form.get("bullets","[]")),
        }
        imgs = []
        for key in sorted(request.files.keys()):
            f = request.files[key]
            if f and f.filename:
                imgs.append((f.read(), f.filename))

        out = f"/tmp/report_{os.getpid()}.pptx"
        ok, err = do_generate(data, imgs, out)
        if not ok:
            return jsonify({"error": err}), 500

        week = data["week_no"]
        farm = data["farm_name"].replace(" ","_")
        return send_file(out, as_attachment=True,
                         download_name=f"Weekly_Report_W{week}_{farm}.pptx",
                         mimetype="application/vnd.openxmlformats-officedocument.presentationml.presentation")
    except Exception as e:
        import traceback
        return jsonify({"error": str(e), "trace": traceback.format_exc()}), 500
        
@app.route("/health")
def health():
    return "OK", 200

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 7860))
    app.run(host="0.0.0.0", port=port)
