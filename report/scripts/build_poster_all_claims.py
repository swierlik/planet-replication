"""All-claims version of the poster: Claim 1 as in build_poster.py, plus Claims 2, 3 and 4.

    python report/scripts/poster_figures_claims.py     # poster/fig_planner.png, poster/fig_claim2.png
    python report/scripts/build_poster_all_claims.py   # poster/poster_all_claims.pptx

Builds the Claim 1 poster with build_poster.build() into memory, then rearranges it: the reward-prediction figure is
dropped, Claim 1 moves to the left and middle columns, and Claims 2, 3 and 4 get a panel each, with a figure. The
original poster/poster.pptx is not touched.
"""
import copy
import io
import tempfile
from pathlib import Path

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

import build_poster as bp
from common import REPORT

POSTER = REPORT / "poster"
C1, C2, C3, W = 1.14, 11.66, 22.22, 9.76  # column x positions and width, inches (from the template)


def place(shape_, x, y, w, h):
    shape_.left, shape_.top, shape_.width, shape_.height = (Inches(v) for v in (x, y, w, h))


def clone(slide, source, shape_id, x, y, w, h):
    element = copy.deepcopy(source._element)
    for ext in element.findall(".//" + qn("a:extLst")):
        ext.getparent().remove(ext)
    slide.shapes._spTree.append(element)
    c_nv_pr = element.find(".//" + qn("p:cNvPr"))
    c_nv_pr.set("id", str(shape_id))
    c_nv_pr.set("name", f"Textfeld {shape_id}")
    new = slide.shapes[-1]
    place(new, x, y, w, h)
    return new


def panel(slide, box_proto, para_protos, shape_id, x, y, w, h, spec):
    """A text box in the authors box's frame, with paragraphs styled like a section placeholder:
    spec items are (0 heading | 1 subheading | 2 body, text)."""
    new = clone(slide, box_proto, shape_id, x, y, w, h)
    body = new.text_frame._txBody
    for p in body.findall(qn("a:p")):
        body.remove(p)
    for p in para_protos:
        body.append(copy.deepcopy(p))
    bp.fill_text(new, spec)
    return new


def remove(slide, shape_):
    blip = shape_._element.find(".//" + qn("a:blip"))
    if blip is not None:
        slide.part.drop_rel(blip.get(qn("r:embed")))
    shape_._element.getparent().remove(shape_._element)


def picture(slide, path, x, y, w, alt):
    pic = slide.shapes.add_picture(str(path), Inches(x), Inches(y), width=Inches(w))
    pic._element.find(".//" + qn("p:cNvPr")).set("descr", alt)
    return pic


def collection_chart(slide, template_chart, x, y, w, h):
    data = CategoryChartData()
    data.categories = ["Seed 0", "Seed 1", "Seed 2", "Mean"]
    data.add_series("Planned collection (PlaNet)", (853, 736, 842, 810))
    data.add_series("Random collection", (416, 409, 447, 424))
    frame = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(x), Inches(y), Inches(w), Inches(h), data)
    chart = frame.chart
    # Same colours as the tuning chart: its second series is the dark one, its first the light one.
    template_series = template_chart._chartSpace.findall(".//" + qn("c:ser"))
    for ser, source in zip(chart._chartSpace.findall(".//" + qn("c:ser")), (template_series[1], template_series[0])):
        sp_pr = source.find(qn("c:spPr"))
        if sp_pr is not None:
            old = ser.find(qn("c:spPr"))
            if old is not None:
                ser.remove(old)
            ser.find(qn("c:tx")).addnext(copy.deepcopy(sp_pr))
    plot = chart.plots[0]
    plot.gap_width = 60
    plot.overlap = -5
    plot.has_data_labels = True
    plot.data_labels.show_value = True
    plot.data_labels.font.size = Pt(20)
    plot.data_labels.font.bold = True
    plot.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
    chart.font.size = Pt(22)
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.TOP
    chart.legend.include_in_layout = False
    chart.legend.font.size = Pt(22)
    axis = chart.value_axis
    axis.maximum_scale, axis.minimum_scale, axis.major_unit = 1000, 0, 200
    axis.has_major_gridlines = False
    axis.tick_labels.font.size = Pt(20)
    chart.category_axis.tick_labels.font.size = Pt(22)
    return frame


def build(out):
    with tempfile.TemporaryDirectory() as tmp:
        base = Path(tmp) / "claim1.pptx"
        bp.build(REPORT / "uzh-scientific-poster-a0-en.potx", base)
        prs = Presentation(io.BytesIO(base.read_bytes()))
    slide = prs.slides[0]
    s = lambda i: bp.shape(slide, i)  # noqa: E731

    # Prototypes, taken before anything is changed.
    section_paras = [copy.deepcopy(p) for p in s(47).text_frame._txBody.findall(qn("a:p"))]  # heading, sub, body
    box_proto = copy.deepcopy(s(50))  # a plain text box with the template's text styles
    caption_proto = s(58)

    # Title and lead.
    title = s(16).text_frame.paragraphs[0]._p
    runs = title.findall(qn("a:r"))
    runs[0].find(qn("a:t")).text = "What does PlaNet"
    runs[1].find(qn("a:t")).text = "really need?"
    bp.fill_text(s(18), [
        (0, "PlaNet (Hafner et al., 2019) plans with a learned world model. We reimplemented it in PyTorch and "
            "tested four of the paper’s claims on cartpole swingup and cheetah run."),
        (1, ""),
        (2, "Three claims hold. Planner settings found with the true simulator transfer only on cartpole."),
    ])
    bp.fill_text(s(25), [(0, "Fig.1 (Claim 1): Test return during training, mean of 3 seeds (band: lowest to "
                             "highest seed). Diamonds: the paper’s Fig. 4.")])

    # Authors move up, right of the title.
    bp.fill_text(s(50), [
        (1, "Igor Swierlikowski, Andreas Binder, Beatrice Boccolari, Cheng Cheng"),
        (2, "University of Zurich"),
        (5, "github.com/swierlik/planet-replication"),
    ])
    place(s(50), 19.4, 5.6, 12.6, 3.2)

    # Left column: the claims, the method, Claim 1's result and table.
    bp.fill_text(s(45), [
        (0, "Four claims"),
        (2, "PlaNet’s world model (RSSM) has a deterministic memory path and a stochastic path. We test:"),
        (3, ""),
        (7, [("1  ", True), ("Both paths are needed. Does this survive equal tuning of every model?", False)]),
        (7, [("2  ", True), ("The memory matters most when vision drops out (our test of the paper’s argument).",
                             False)]),
        (7, [("3  ", True), ("Planner settings found with the true simulator suit the learned model.", False)]),
        (7, [("4  ", True), ("Collecting training data by planning, not at random, is necessary.", False)]),
    ])
    place(s(45), C1, 22.48, W, 7.0)
    bp.fill_text(s(46), [
        (0, "What we did"),
        (4, [("Port: ", True), ("official TensorFlow 1 code to PyTorch", False)]),
        (5, [("Models: ", True), ("RSSM, SSM (stochastic only), deterministic (RSSM without sampling)", False)]),
        (7, [("Tuning: ", True), ("ReLU/ELU × lr 10⁻³/3·10⁻⁴, every model", False)]),
        (8, [("Tasks: ", True), ("cartpole swingup, cheetah run", False)]),
        (9, [("Runs: ", True), ("3 seeds × 500 episodes (Claim 3: 1,000)", False)]),
        (10, [("Compute: ", True), ("about 270 GPU-hours", False)]),
    ])
    place(s(46), C1, 29.6, W, 4.6)
    bp.fill_text(s(48), [
        (0, "Claim 1 holds"),
        (1, "RSSM > SSM > deterministic for every seed, on both tasks, with and without tuning. The deterministic "
            "model never beats a random policy."),
    ])
    place(s(48), C1, 34.75, W, 3.6)
    place(s(49), C1 + 0.02, 38.6, s(49).width / 914400, s(49).height / 914400)

    # Middle column: Claim 1's tuning chart and diagnostic, then Claim 2.
    dx = C2 - C3
    for i in (47, 57, 58, 60):
        s(i).left = s(i).left + Inches(dx)
    remove(slide, s(13))
    remove(slide, s(59))
    panel(slide, box_proto, section_paras, 200, C2, 35.95, W, 4.4, [
        (0, "Claim 2 holds on average"),
        (1, "History helps most when vision drops out"),
        (2, "We keep a trained RSSM’s state or rebuild it from its last 5 frames. Over the next 20 steps, keeping "
            "it adds 0.76 return points with normal vision, but 6.96 when vision is cut for 10 steps. It also "
            "predicts reward 10 steps ahead better in 29 of 30 cases (cartpole)."),
    ])
    picture(slide, POSTER / "fig_claim2.png", C2, 40.45, W,
            "Claim 2: history benefit under normal vision and blackout for three RSSM checkpoints.")
    cap = clone(slide, caption_proto, 201, C2, 44.45, W, 1.0)
    bp.fill_text(cap, [(0, "Fig.3 (Claim 2): Left: full minus short history, 20-step return, per "
                                           "checkpoint. Right: extra benefit under blackout per matched start; "
                                           "diamonds are checkpoint means.")])

    # Right column: Claim 3, Claim 4, references.
    panel(slide, box_proto, section_paras, 202, C3, 22.48, W, 5.1, [
        (0, "Claim 3 holds partly"),
        (1, "Do simulator-tuned planner settings suit the learned model?"),
        (2, "One CEM planner, 12 settings, scored in the true simulator or with the learned model. Rankings agree "
            "on cartpole (ρ = 0.94) but not on cheetah (0.41): the simulator’s best horizon, 8, loses 19% with the "
            "learned model. The paper’s own setting (H = 12) is best with the learned model on both tasks."),
    ])
    picture(slide, POSTER / "fig_planner.png", C3, 27.65, W,
            "Claim 3: return by planning horizon with the true simulator and the learned model.")
    cap = clone(slide, caption_proto, 203, C3, 33.3, W, 0.7)
    bp.fill_text(cap, [(0, "Fig.4 (Claim 3): Return by planning horizon H and candidate count J; "
                                           "learned model: mean of 3 models (band: lowest to highest, J = 1000).")])
    panel(slide, box_proto, section_paras, 204, C3, 34.3, W, 3.3, [
        (0, "Claim 4 holds"),
        (1, "Collecting data by planning is necessary"),
        (2, "With random actions instead of the planner, return at episode 500 falls from 810 to 424 (cartpole). "
            "Every random seed scores below every planned seed."),
    ])
    collection_chart(slide, s(57).chart, C3, 37.7, W, 3.9)
    cap = clone(slide, caption_proto, 205, C3, 41.65, W, 0.7)
    bp.fill_text(cap, [(0, "Fig.5 (Claim 4): Test return at episode 500 (10 episodes per seed) "
                                           "with planned and random data collection.")])
    place(s(51), C3, 42.65, s(51).width / 914400, s(51).height / 914400)

    prs.save(out)
    print("wrote", out)


if __name__ == "__main__":
    build(POSTER / "poster_all_claims.pptx")
