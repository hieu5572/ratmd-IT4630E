"""Regenerate slides/ratmd-slides-v2.pptx from the original deck with final numbers.

The source deck is ratmd-slides.pptx (the group's edited version); this script
never touches it - it writes ratmd-slides-v2.pptx.  All numbers below come from
the final sweep + grouped 3-fold CV + retraining + holdout evaluation.
"""

from __future__ import annotations

import os
import shutil
from copy import deepcopy

from pptx import Presentation
from pptx.text.text import _Paragraph
from pptx.util import Pt

BASE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(BASE)
SRC = os.path.join(BASE, "ratmd-slides.pptx")
DST = os.path.join(BASE, "ratmd-slides-v2.pptx")
FIGS = os.path.join(ROOT, "figs")
OLD_FIGS = os.path.join(ROOT, "old-version", "figs")

# ---- final numbers (sweep N_TPS, retrained model, holdout) ----
N = 5
SWEEP_CANDIDATES = "3, 4, 5, 8, 10, 15, 20"
CV_ACC = "71.7%"
CV_PREC = "68.5%"
CV_REC = "87.1%"
CV_F1 = "0.767"
TRAIN_ACC = "100.0%"
TP = 115
FN = 17
FP = 53
TN = 62
TRAIN_SAMPLES = 1235
N_SESSIONS = 247
BEN_SESSIONS = 115
MAL_SESSIONS = 132
MAL_CAPTURES = 32
HO_CAPTURES = 21
HO_ACC = "71.1%"
HO_FP_TEXT = "only 1 false positive (wrongdissector.pcapng)"
THRESHOLD = "0.40"
SINGLE_TRAIN_MIN = "7"

# nonzero-cell counts printed by demo/export_figures.py
FIG_NONZERO = {
    "matrix_benign_http.png": "5.823",
    "matrix_benign_download.png": "896",
    "matrix_rat_netsupport.png": "346",
    "matrix_rat_exercise.png": "6.519",
}


def set_par_text(p, text):
    """Replace a paragraph's text, keeping the first run's formatting."""
    if not p.runs:
        p.add_run().text = text
        return
    p.runs[0].text = text
    for r in p.runs[1:]:
        r._r.getparent().remove(r._r)


def set_shape_text(shape, text):
    tf = shape.text_frame
    set_par_text(tf.paragraphs[0], text)
    for extra in list(tf.paragraphs[1:]):
        extra._p.getparent().remove(extra._p)


def set_cell(cell, text):
    set_par_text(cell.text_frame.paragraphs[0], text)


def main():
    shutil.copyfile(SRC, DST)
    pres = Presentation(DST)
    slides = list(pres.slides)

    # ---- slide 1: course name on the title slide ----
    for sh in slides[0].shapes:
        if sh.has_text_frame and "Group 6" in sh.text_frame.text:
            tf = sh.text_frame
            lect = [p for p in tf.paragraphs if p.text.strip() == "Lecturer"]
            if lect and not any("Course" in p.text for p in tf.paragraphs):
                p = lect[0]
                new_p = deepcopy(p._p)
                p._p.addprevious(new_p)
                np = _Paragraph(new_p, tf)
                set_par_text(np, "Course: Malware Analysis")
            break

    # ---- slides 2-4: the cut used by this project is the N = 5-th TPS ----
    for si in (1, 2, 3):
        for sh in slides[si].shapes:
            if not sh.has_text_frame:
                continue
            for p in sh.text_frame.paragraphs:
                if "3rd TPS" in p.text:
                    set_par_text(p, p.text.replace("3rd TPS", "5th TPS"))

    # ---- slide 5: worked example and the sweep that chose N = 5 ----
    s5 = slides[4]
    for sh in s5.shapes:
        if not sh.has_text_frame:
            continue
        if sh.text_frame.text.strip() == "Step 1 - Cut at the 3rd TPS":
            set_shape_text(sh, "Step 1 - Cut at the 5th TPS")
        elif sh.text_frame.text.strip() == "Why is n = 3?":
            set_shape_text(sh, "Why is n = 5?")
        elif "Tested on 61 RATs" in sh.text_frame.text:
            bps = sh.text_frame.paragraphs
            new_bullets = [
                "•  Paper: 61 RATs, most send ≤ 2 TPS in setup → paper chose n = 3",
                "•  Our sweep (training data only): N = 3, 4, 5, 8, 10, 15, 20; 2-fold CV, 10 epochs",
                "•  N = 5: best F1 0.748 and accuracy 70.3%; keeps 53 captures / 247 sessions",
                "•  N = 8: accuracy 74.2% but F1 0.733; only 45 captures / 189 sessions",
            ]
            for p, text in zip(bps, new_bullets):
                set_par_text(p, text)
                for r in p.runs:
                    r.font.size = Pt(11)
            sh.top = int(1.72 * 914400)
            sh.height = int(1.68 * 914400)

    # packet example table: show the cut at TPS #5 instead of TPS #3
    pkt_table = [sh for sh in s5.shapes if sh.has_table][0]
    tbl = pkt_table.table
    trs = list(tbl._tbl.tr_lst)
    new_last = deepcopy(trs[8])          # keep the bold "CUT HERE" row style
    trs[6].addprevious(new_last)
    for tr in trs[6:9]:
        tbl._tbl.remove(tr)
    pkt_rows = list(tbl.rows)
    pkt_data = [
        ("3", "client → server", "210 B", "service", "client’s request"),
        ("4", "server → client", "96 B", "TPS #1", "greeting"),
        ("6", "server → client", "120 B", "TPS #2", "after 12 B request"),
        ("8", "server → client", "88 B", "TPS #3", "after 8 B request"),
        ("10", "server → client", "140 B", "TPS #4", "after 8 B request"),
        ("12", "server → client", "110 B", "TPS #5", "► CUT HERE"),
    ]
    for ri, vals in enumerate(pkt_data, start=1):
        for ci, val in enumerate(vals):
            set_cell(pkt_rows[ri].cells[ci], val)
    for row in pkt_rows:
        row.height = int(0.38 * 914400)

    # sweep table (replaces the paper-only n table on this slide)
    sw_sh = [sh for sh in s5.shapes if sh.has_table][1]
    sw_tbl = sw_sh.table
    last_tr = sw_tbl._tbl.tr_lst[-1]
    for _ in range(4):
        sw_tbl._tbl.append(deepcopy(last_tr))
    sw_rows = list(sw_tbl.rows)
    sweep_vals = [
        ("N", "Accuracy", "F1"),
        ("3", "58.6%", "0.659"),
        ("4", "67.7%", "0.723"),
        ("5", "70.3%", "0.748"),
        ("8", "74.2%", "0.733"),
        ("10", "62.7%", "0.629"),
        ("15", "63.2%", "0.631"),
        ("20", "51.2%", "0.593"),
    ]
    for ri, vals in enumerate(sweep_vals):
        for ci, val in enumerate(vals):
            cell = sw_rows[ri].cells[ci]
            set_cell(cell, val)
            for p in cell.text_frame.paragraphs:
                for r in p.runs:
                    r.font.size = Pt(9)
                    if ri == 0 or ri == 3:      # header and chosen N = 5
                        r.font.bold = True
        sw_rows[ri].height = int(0.225 * 914400)
    sw_sh.top = int(3.52 * 914400)

    note = [sh for sh in s5.shapes
            if sh.has_text_frame and sh.text_frame.text.strip() == "(numbers from the paper)"][0]
    set_shape_text(note,
                   "Sweep on training data only (holdout untouched): 2-fold CV, 10 epochs per candidate. "
                   "Chosen N = %d; final model: 3-fold CV, 30 epochs; inference averages p over cuts 1..5." % N)
    note.top = int(5.34 * 914400)
    note.height = int(0.5 * 914400)

    # ---- slide 7: CPU training time ----
    for sh in slides[6].shapes:
        if not sh.has_text_frame:
            continue
        for p in sh.text_frame.paragraphs:
            if "trains in ~3 minutes" in p.text:
                set_par_text(p, p.text.replace("trains in ~3 minutes",
                                               "trains in ~%s min per model" % SINGLE_TRAIN_MIN))

    # ---- slide 8: figure captions ----
    captions = {
        "http_espn": ("matrix_benign_http.png", "http_espn"),
        "download-slow": ("matrix_benign_download.png", "download-slow"),
        "NetSupport RAT": ("matrix_rat_netsupport.png", "NetSupport RAT"),
        "ratinfected": ("matrix_rat_exercise.png", "2015-06-30 exercise"),
    }
    for sh in slides[7].shapes:
        if not sh.has_text_frame:
            continue
        t = sh.text_frame.text
        for prefix, (fname, label) in captions.items():
            if t.startswith(prefix) and "non-zero cells" in t:
                set_shape_text(sh, "%s · %s non-zero cells" % (label, FIG_NONZERO[fname]))

    # ---- slide 9: dataset ----
    s9 = slides[8]
    for sh in s9.shapes:
        if not sh.has_text_frame:
            continue
        t = sh.text_frame.text
        if t.startswith("Demo Data:"):
            set_shape_text(sh, "Demo Data: 94 Training Pcaps, 14 RAT Families (2018-2025)")
        elif t.startswith("Compared to the paper:"):
            set_shape_text(sh, "Compared to the paper: 61 RATs, 58 applications, 5175 sessions → here 14 RAT "
                               "families and %d C2 sessions" % MAL_SESSIONS)
    tables9 = [sh for sh in s9.shapes if sh.has_table]
    t_src, t_cnt = tables9[0].table, tables9[1].table
    set_cell(t_src.cell(2, 0), "malware-traffic-analysis.net (2016-2025)")
    set_cell(t_src.cell(2, 1), "NetSupport, Remcos, Quasar, AsyncRAT, NanoCore, Flawed Ammyy + 8 more")
    set_cell(t_cnt.cell(1, 1), "94")
    set_cell(t_cnt.cell(2, 1), str(BEN_SESSIONS))
    set_cell(t_cnt.cell(3, 1), "%d (from %d captures)" % (MAL_SESSIONS, MAL_CAPTURES))
    set_cell(t_cnt.cell(4, 1), str(TRAIN_SAMPLES))

    # ---- slide 11: results ----
    s11 = slides[10]
    for sh in s11.shapes:
        if not sh.has_text_frame:
            continue
        for p in sh.text_frame.paragraphs:
            if p.text.strip() == "Cross-validation 5 fold, split by capture":
                set_par_text(p, "Cross-validation 3 fold, split by capture")
    tables11 = [sh for sh in s11.shapes if sh.has_table]
    tm, tc = tables11[0].table, tables11[1].table
    for r, val in [(1, CV_ACC), (2, CV_PREC), (3, CV_REC), (4, CV_F1)]:
        set_cell(tm.cell(r, 1), val)
    set_cell(tc.cell(1, 1), "%d (TP)" % TP)
    set_cell(tc.cell(1, 2), "%d (FN)" % FN)
    set_cell(tc.cell(2, 1), "%d (FP)" % FP)
    set_cell(tc.cell(2, 2), "%d (TN)" % TN)
    for sh in s11.shapes:
        if sh.has_text_frame and sh.text_frame.text.startswith("Confusion Matrix"):
            set_shape_text(sh, "Confusion Matrix (%d sessions)" % N_SESSIONS)

    bullets_shape = [sh for sh in s11.shapes
                     if sh.has_text_frame and sh.text_frame.text.startswith("•  Training accuracy")][0]
    tf = bullets_shape.text_frame
    ps = tf.paragraphs
    set_par_text(ps[0], "•  Training accuracy %s → drops to %s on unseen captures" % (TRAIN_ACC, CV_ACC))
    set_par_text(ps[1], "•  On %d captures never used in training: %s accuracy and %s" %
                        (HO_CAPTURES, HO_ACC, HO_FP_TEXT))
    set_par_text(ps[2], "•  Data is still the bottleneck: 14 RAT families against 61 in the paper")
    new_p = deepcopy(ps[2]._p)
    ps[2]._p.addnext(new_p)
    p4 = _Paragraph(new_p, tf)
    set_par_text(p4, "•  Cut N = %d; inference averages p over cuts 1→5 (threshold %s tuned on CV)" %
                     (N, THRESHOLD))
    for sh in s11.shapes:
        if sh.has_text_frame and sh.text_frame.text.startswith("Conclusion:"):
            sh.top = int(4.78 * 914400)
    bullets_shape.height = int(1.82 * 914400)

    # ---- slide 12: limitations + future work ----
    s12 = slides[11]
    for sh in s12.shapes:
        if sh.has_text_frame:
            for p in sh.text_frame.paragraphs:
                pt = p.text
                if pt.startswith("Requires ≥3 data packets from the server"):
                    set_par_text(p, pt.replace("Requires ≥3 data packets from the server",
                                               "Requires ≥%d data packets from the server" % N))
                elif pt.startswith("Our corpus is still small: 24 C2 sessions"):
                    set_par_text(p, "Our corpus is still small: %d C2 sessions but only %d benign sessions → "
                                   "%s instead of 95.5%% " % (MAL_SESSIONS, BEN_SESSIONS, CV_ACC))
        if sh.has_table:
            for row in sh.table.rows:
                for cell in row.cells:
                    for p in cell.text_frame.paragraphs:
                        if "Combine multiple cut-off points" in p.text:
                            set_par_text(p, "Multi-cut averaging (implemented: average p over cuts 1…%d) " % N)
                        elif "Utilizes fewer packets" in p.text:
                            set_par_text(p, "Uses earlier packets and stabilizes predictions")

    # ---- embedded matrix images (old bytes -> new bytes) ----
    old_figs = {f: open(os.path.join(OLD_FIGS, f), "rb").read() for f in os.listdir(OLD_FIGS)
                if f.endswith(".png")}
    new_figs = {f: open(os.path.join(FIGS, f), "rb").read() for f in os.listdir(FIGS)
                if f.endswith(".png")}
    old_to_new = {old_figs[k]: new_figs[k] for k in old_figs if k in new_figs}
    if "matrix_rat_ratinfected.png" in old_figs and "matrix_rat_exercise.png" in new_figs:
        old_to_new[old_figs["matrix_rat_ratinfected.png"]] = new_figs["matrix_rat_exercise.png"]
    replaced = 0
    for slide in slides:
        for sh in slide.shapes:
            if sh.shape_type == 13:  # picture
                rid = sh._element.blipFill.blip.rEmbed
                part = sh.part.related_part(rid)
                if part.blob in old_to_new:
                    part._blob = old_to_new[part.blob]
                    replaced += 1
    print("pictures replaced:", replaced)

    # the group removed the "Paper Results (for comparison)" slide (old slide 10)
    slide_ids = pres.slides._sldIdLst
    if len(pres.slides) == 13:
        rId = slide_ids[9].rId
        pres.part.drop_rel(rId)
        del slide_ids[9]

    pres.save(DST)
    print("saved", DST)


if __name__ == "__main__":
    main()
