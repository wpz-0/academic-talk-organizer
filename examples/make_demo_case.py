#!/usr/bin/env python3
"""Build a tiny demo case (one fake paper PDF + one template deck).

    python3 make_demo_case.py --out demo_case

The paper is synthetic: it exists only to show the input contract and to let
the pipeline run end to end offline. Nothing in it is a real scientific result.
"""
import argparse
import os
import sys


def make_paper(path):
    import pymupdf

    doc = pymupdf.open()
    # one raster "figure" so figure extraction has something to find
    pix = pymupdf.Pixmap(pymupdf.csRGB, pymupdf.IRect(0, 0, 560, 320), False)
    pix.clear_with(255)
    for x in range(0, 560):
        y = int(160 + 120 * abs((x / 560.0) - 0.5) ** 0.5 * (1 if x > 280 else -1))
        pix.set_pixel(x, min(319, max(0, y)), (30, 90, 200))
    img = os.path.join(os.path.dirname(path), "demo_fig.png")
    pix.save(img)

    pages = [
        ("1 Introduction",
         "Sleep quality estimation from wearables is an open problem. Prior work reports 78% accuracy on "
         "laboratory polysomnography but only 61% on free-living data. We ask whether stage transitions, "
         "rather than absolute stage labels, are a more stable prediction target."),
        ("2 Methods",
         "We train a temporal convolutional network on 4,218 nights from three cohorts. The model predicts "
         "transition probabilities between sleep stages at 30-second resolution. We compare against a "
         "random forest baseline with 12 hand-crafted features. Hyperparameters were selected on a held-out "
         "validation split of 512 nights."),
        ("3 Results",
         "The transition model reaches 71.4% balanced accuracy on the free-living test set (n = 1,046 nights), "
         "against 61.0% for the baseline. The gain is largest on stage N2 to N3 transitions. Figure 1 shows the "
         "per-cohort breakdown; cohort C improves by only 1.2 points."),
        ("3.1 Ablation",
         "Removing the cohort embedding lowers accuracy to 68.9%. Table 1 reports the full ablation. We note "
         "that cohort C contributes 23% of the training nights, so the small gain there is expected."),
        ("4 Limitations",
         "Our labels come from a single wearable brand, and the model has not been tested on clinical "
         "populations. The 30-second resolution may miss short arousals. We do not claim clinical utility."),
        ("5 Conclusion",
         "Predicting transitions rather than stages improves free-living sleep staging by 10.4 points at "
         "equal labelled data. The approach is limited to the sensor family studied here."),
    ]
    for i, (head, body) in enumerate(pages, start=1):
        page = doc.new_page()
        page.insert_text((72, 90), head, fontsize=16)
        rect = pymupdf.Rect(72, 120, 540, 420)
        page.insert_textbox(rect, body, fontsize=11, lineheight=1.4)
        if i == 3:
            page.insert_image(pymupdf.Rect(72, 440, 540, 700), filename=img)
            page.insert_text((72, 720), "Figure 1: per-cohort balanced accuracy. Cohort C improves by 1.2 points.",
                             fontsize=9)
    doc.save(path)
    doc.close()
    return img


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default="demo_case")
    args = ap.parse_args()
    os.makedirs(args.out, exist_ok=True)
    pdf = os.path.join(args.out, "paper.pdf")
    make_paper(pdf)
    print("wrote %s (synthetic demo paper, 6 pages)" % pdf)
    return 0


if __name__ == "__main__":
    sys.exit(main())
