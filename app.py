"""
Big Dutchman Weekly Report Generator
Uses pure zipfile approach - no external scripts needed
"""
import base64, io, json, os, re, sys, zipfile
from pathlib import Path
from flask import Flask, Response, jsonify, request, send_file

app = Flask(__name__)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TEMPLATE  = os.path.join(BASE_DIR, "template.pptx")

# Pre-load template at startup
with open(TEMPLATE, 'rb') as f:
    TEMPLATE_BYTES = f.read()
print(f"Template loaded: {len(TEMPLATE_BYTES)//1024}KB")

# Slide map: photo index (0-based) -> media filename in zip
PHOTO_SLIDE_MEDIA = [
    ('ppt/slides/_rels/slide2.xml.rels', 'ppt/media/image15.jpg'),
    ('ppt/slides/_rels/slide3.xml.rels', 'ppt/media/image16.jpg'),
    ('ppt/slides/_rels/slide4.xml.rels', 'ppt/media/image17.jpg'),
    ('ppt/slides/_rels/slide5.xml.rels', 'ppt/media/image18.jpg'),
    ('ppt/slides/_rels/slide6.xml.rels', 'ppt/media/image19.jpg'),
]

# For extra slides (6-10), we duplicate slide2 structure
# by cloning slide2.xml and its rels with new image references


def generate_pptx(data, image_files):
    week_no      = data.get("week_no", "")
    report_date  = data.get("report_date", "")
    oc_no        = data.get("oc_no", "")
    progress_pct = float(data.get("progress_pct", 0))
    not_pct      = round(100 - progress_pct, 1)
    bullets      = data.get("bullets", [])
    num_images   = len(image_files)

    in_buf  = io.BytesIO(TEMPLATE_BYTES)
    out_buf = io.BytesIO()

    with zipfile.ZipFile(in_buf, 'r') as zin:
        # Read all files into memory
        files = {}
        for item in zin.infolist():
            files[item.filename] = zin.read(item.filename)

    # ── Slide 1: Cover ──────────────────────────────────────────────────────
    s1 = files['ppt/slides/slide1.xml'].decode('utf-8')
    s1 = re.sub(r'Report weekly \d+ update on [^<]+',
                f'Report weekly {week_no} update on {report_date}', s1)
    s1 = re.sub(r'OC No\. : [^<]*', f'OC No. : {oc_no}', s1)
    files['ppt/slides/slide1.xml'] = s1.encode('utf-8')

    # ── Photos: replace image bytes directly ─────────────────────────────────
    for i, (img_bytes, img_name) in enumerate(image_files[:5]):
        _, media_path = PHOTO_SLIDE_MEDIA[i]
        files[media_path] = img_bytes

    # ── Extra photos 6-10: add new slides ────────────────────────────────────
    extra_images = image_files[5:10]
    new_slide_entries = []

    if extra_images:
        # Read presentation.xml to find max slide id and rId
        pres_xml = files['ppt/presentation.xml'].decode('utf-8')
        
        # Find max slide id
        ids = [int(x) for x in re.findall(r'<p:sldId id="(\d+)"', pres_xml)]
        max_id = max(ids) if ids else 300

        # Get slide2.xml as template for new slides
        slide2_xml  = files['ppt/slides/slide2.xml'].decode('utf-8')
        slide2_rels = files['ppt/slides/_rels/slide2.xml.rels'].decode('utf-8')

        # Find max existing slide number
        slide_nums = [int(re.search(r'\d+', f).group()) 
                      for f in files if re.match(r'ppt/slides/slide\d+\.xml$', f)]
        next_slide_num = max(slide_nums) + 1

        # Find max rId in presentation.xml
        rids = [int(x) for x in re.findall(r'r:id="rId(\d+)"', pres_xml)]
        next_rid = max(rids) + 1 if rids else 20

        for i, (img_bytes, img_name) in enumerate(extra_images):
            new_num    = next_slide_num + i
            new_rid    = next_rid + i
            new_img    = f'ppt/media/user_extra_{i+1}.jpg'
            new_slide  = f'ppt/slides/slide{new_num}.xml'
            new_rels   = f'ppt/slides/_rels/slide{new_num}.xml.rels'
            new_id     = max_id + i + 1

            # Add image
            files[new_img] = img_bytes

            # Clone slide2.xml
            files[new_slide] = slide2_xml.encode('utf-8')

            # Clone rels with new image path
            new_rels_xml = re.sub(r'ppt/media/image15\.jpg', 
                                  f'../{new_img}', slide2_rels)
            # Fix relative path
            new_rels_xml = new_rels_xml.replace('../ppt/media/', '../media/')
            files[new_rels] = new_rels_xml.encode('utf-8')

            # Track for presentation.xml insertion
            new_slide_entries.append((new_id, new_rid, new_slide, new_rels))

            # Add to [Content_Types].xml
            ct = files['[Content_Types].xml'].decode('utf-8')
            ct_entry = f'<Override PartName="/ppt/slides/slide{new_num}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
            ct = ct.replace('</Types>', ct_entry + '</Types>')
            files['[Content_Types].xml'] = ct.encode('utf-8')

            # Add to ppt/_rels/presentation.xml.rels
            pr_rels = files['ppt/_rels/presentation.xml.rels'].decode('utf-8')
            pr_entry = f'<Relationship Id="rId{new_rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{new_num}.xml"/>'
            pr_rels = pr_rels.replace('</Relationships>', pr_entry + '</Relationships>')
            files['ppt/_rels/presentation.xml.rels'] = pr_rels.encode('utf-8')

        # Insert new slide IDs after slide6 in presentation.xml
        if new_slide_entries:
            anchor = '<p:sldId id="631" r:id="rId7"/>'
            inserts = '\n    '.join([f'<p:sldId id="{sid}" r:id="rId{rid}"/>' 
                                     for sid, rid, _, _ in new_slide_entries])
            pres_xml = pres_xml.replace(anchor, anchor + '\n    ' + inserts)
            files['ppt/presentation.xml'] = pres_xml.encode('utf-8')

    # ── Chart 2: bar chart ───────────────────────────────────────────────────
    c2 = files['ppt/charts/chart2.xml'].decode('utf-8')
    c2 = re.sub(r'(<c:pt idx="0">\s*<c:v>)0(</c:v>)',
                f'\\g<1>{progress_pct}\\2', c2)
    files['ppt/charts/chart2.xml'] = c2.encode('utf-8')

    s7 = files['ppt/slides/slide7.xml'].decode('utf-8')
    s7 = re.sub(r'PROGRESS \(\d+(?:\.\d+)?%\)', f'PROGRESS ({progress_pct}%)', s7)
    files['ppt/slides/slide7.xml'] = s7.encode('utf-8')

    # ── Chart 3: pie chart ───────────────────────────────────────────────────
    c3 = files['ppt/charts/chart3.xml'].decode('utf-8')
    c3 = re.sub(
        r'(<c:numCache>.*?<c:pt idx="0">\s*<c:v>)0(</c:v>.*?<c:pt idx="1">\s*<c:v>)100(</c:v>)',
        lambda m: m.group(0).replace('>0<', f'>{progress_pct}<').replace('>100<', f'>{not_pct}<'),
        c3, flags=re.DOTALL)
    files['ppt/charts/chart3.xml'] = c3.encode('utf-8')

    s8 = files['ppt/slides/slide8.xml'].decode('utf-8')
    s8 = s8.replace('>0 %<', f'>{progress_pct} %<', 1)
    s8 = s8.replace('>100 %<', f'>{not_pct} %<', 1)
    files['ppt/slides/slide8.xml'] = s8.encode('utf-8')

    # ── Slide 9: Summarize ───────────────────────────────────────────────────
    if bullets:
        s9 = files['ppt/slides/slide9.xml'].decode('utf-8')
        o1 = 'A discussion was held with the customer regarding the materials and equipment required for the electrical system installation.'
        o2 = 'The electrical installation contractor is scheduled to commence work on Sunday, 21 June 2026.'
        s9 = s9.replace(o1, bullets[0] if bullets else o1)
        s9 = s9.replace(o2, bullets[1] if len(bullets) > 1 else '')
        files['ppt/slides/slide9.xml'] = s9.encode('utf-8')

    # ── Write output zip ─────────────────────────────────────────────────────
    with zipfile.ZipFile(in_buf, 'r') as zin:
        orig_infos = {item.filename: item for item in zin.infolist()}

    with zipfile.ZipFile(out_buf, 'w', zipfile.ZIP_DEFLATED) as zout:
        for fname, data in files.items():
            if fname in orig_infos:
                zout.writestr(orig_infos[fname], data)
            else:
                zout.writestr(fname, data)

    return out_buf.getvalue()


@app.route("/")
def index():
    return Response(open(os.path.join(BASE_DIR, "index.html")).read(), mimetype="text/html")


@app.route("/generate", methods=["POST"])
def generate():
    try:
        form = request.form
        data = {
            "week_no":      form.get("week_no", ""),
            "report_date":  form.get("report_date", ""),
            "oc_no":        form.get("oc_no", ""),
            "farm_name":    form.get("farm_name", ""),
            "engineer":     form.get("engineer", ""),
            "progress_pct": form.get("progress_pct", "0"),
            "bullets":      json.loads(form.get("bullets", "[]")),
        }
        imgs = []
        for key in sorted(request.files.keys()):
            f = request.files[key]
            if f and f.filename:
                imgs.append((f.read(), f.filename))

        pptx_bytes = generate_pptx(data, imgs)

        week = data["week_no"]
        farm = data["farm_name"].replace(" ", "_")
        buf  = io.BytesIO(pptx_bytes)
        buf.seek(0)
        return send_file(buf, as_attachment=True,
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
