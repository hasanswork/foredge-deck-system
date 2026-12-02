"""Foredge universal deck template: one slide per pattern, filled with instructions instead of content.
Run:  python examples/template.py Foredge_Deck_Template.pptx
Copy a pattern call, replace the instruction text with real content, and pass real images.
"""
import os, sys
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
from foredge_patterns import *
OUT = sys.argv[1] if len(sys.argv) > 1 else "Foredge_Deck_Template.pptx"

cover(["Deck title,", "up to three", "short lines"], ["Tagline in one short line", "Second line: the promise"],
      tiles=[(None, "Product line 1"), (None, "Product line 2"), (None, "Product line 3"), (None, "Product line 4")],
      notes="cover(): 44 pt title, tagline, up to 4 slanted tiles with product images and labels.")

agenda([("Who we are", "Company, history and credentials"), ("Market positioning", "Where we play and win"),
        ("Portfolio", "Product families at a glance"), ("Why Foredge", "The reasons customers choose us"),
        ("Products", "One spotlight per product"), ("Solutions", "Use cases by customer segment"),
        ("Specifications", "Side-by-side comparison"), ("Next steps", "Quote, partner or ODM")],
       notes="agenda(): up to 8 numbered items in two columns.")

section(1, "Section title in one or two lines", "One line saying what this section covers",
        notes="section(): divider between parts of a long deck.")

timeline("Who we are", "One-line company description",
         "Two short sentences about the company: what it makes, how it delivers and where its products are used.",
         [("Year", "Milestone", False), ("Year", "Milestone", False), ("Year", "Key milestone", True), ("Year", "Milestone", False),
          ("Year", "Milestone", False), ("Year", "Milestone", False), ("Year", "Milestone", False), ("Year", "Milestone", False), ("Year", "Key milestone", True)],
         band=[("Figure label", "00+"), ("Figure label", "00+"), ("Figure label", "00+")],
         strip_image=CERTS, strip_label="Certifications",
         notes="timeline(): intro, a band of 3 headline figures, up to 9 milestones (highlight 1-2), optional strip image.")

positioning("Positioning: where this line wins", "One sentence positioning statement",
            [("Enterprise & DC", False), ("SMB commercial", False), ("Small commercial", True), ("SOHO", True)],
            {"upper": ("Covered by other product lines", ["Product line or offer", "Product line or offer"]),
             2: ("Value for this segment", ["Benefit one", "Benefit two"]), 3: ("Value for this segment", ["Benefit one", "Benefit two"])},
            {2: ["Name", "Name", "Name", "Name", "Name", "Name"], 3: ["Name", "Name", "Name", "Name", "Name", "Name"]},
            [("factory", "Differentiator"), ("award", "Differentiator"), ("globe", "Differentiator"), ("handshake", "Differentiator")],
            overview_note="Short note on the tiers this deck does not focus on and who covers them.",
            notes="positioning(): highlight the tiers this deck targets; grey the others.")

features("Six reasons customers choose Foredge", "Subtitle: one line framing the list",
         [("factory", "Reason heading", "One line that proves it with a fact."), ("award", "Reason heading", "One line that proves it with a fact."),
          ("network", "Reason heading", "One line that proves it with a fact."), ("shield-check", "Reason heading", "One line that proves it with a fact."),
          ("globe", "Reason heading", "One line that proves it with a fact."), ("leaf", "Reason heading", "One line that proves it with a fact.")],
         notes="features(): 3 or 6 icon items. Icons in assets/icons; add more with add_icon.py.")

stats("Headline that states the number's meaning", "Subtitle: where the numbers come from",
      [("blue", "LABEL", "000", "unit"), ("black", "LABEL", "000", "unit"), ("navy", "LABEL", "000", "unit"), ("green", "LABEL", "+00%", "unit")],
      ["Supporting point one, one line", "Supporting point two, one line", "Supporting point three, one line", "Supporting point four, one line"],
      image=None, image_label="Product or diagram image",
      notes="stats(): up to 4 cards (blue, black, navy; green only for a gain), 3-5 points, one image.")

spotlight("Product or solution name", "MODEL-CODE  ·  One-line hook that sells it", [None, None],
          "MODEL-CODE  ·  Series name", ["Key spec line one", "Key spec line two", "Key spec line three"],
          [("blue", "LABEL", "000", "unit"), ("black", "LABEL", "000", "unit"), ("navy", "LABEL", "000", "unit")],
          ["Benefit one, one line", "Benefit two, one line", "Benefit three, one line", "Benefit four, one line"],
          "Who it is for, one line",
          notes="spotlight(): one product, solution or service. images: main + 1-2 alternate views.")

columns("Use cases or segments", "Subtitle: match the customer to the right offer",
        [dict(icon="house", tag="Segment", quote="“Customer need in their own words.”", heading="Recommended offer", bullets=["Reason one", "Reason two", "Reason three"]),
         dict(icon="building-2", tag="Segment", quote="“Customer need in their own words.”", heading="Recommended offer", bullets=["Reason one", "Reason two", "Reason three"]),
         dict(icon="briefcase", tag="Segment", quote="“Customer need in their own words.”", heading="Recommended offer", bullets=["Reason one", "Reason two", "Reason three"]),
         dict(icon="store", tag="Segment", quote="“Customer need in their own words.”", heading="Recommended offer", bullets=["Reason one", "Reason two", "Reason three"])],
        notes="columns(): 3 or 4 columns for use cases, segments or bundles.")

bar_chart("Chart headline that states the finding", "Metric and unit",
          ["Item A", "Item B", "Item C", "Item D", "Item E"], [30, 55, 55, 80, 100],
          cards=[("grey", "BASELINE", "00", "unit"), ("blue", "NEW", "00", "unit"), ("green", "GAIN", "+00%", "unit")],
          notes="bar_chart(): native, editable chart; largest values highlighted; up to 3 cards.")

table("Specifications at a glance", "Subtitle: what is compared", ["Model", "Category", "Spec", "Spec", "Spec", "Spec"],
      [["MODEL-A", "Type", "Value", "Value", "Value", "Value"], ["MODEL-B", "Type", "Value", "Value", "Value", "Value"],
       ["MODEL-C", "Type", "Value", "Value", "Value", "Value"], ["MODEL-D", "Type", "Value", "Value", "Value", "Value"]],
      best={(0, 2), (1, 3)}, widths=[2, 1.6, 1.4, 1.4, 1.4, 1.4], tag="Quick Reference",
      notes="table(): up to 8 columns and 7 rows; green marks the best value in a column.")

selector("Customer says, you recommend", "Listen for the need, recommend one offer",
         [("“Customer need.”", "Recommended offer", "Why it wins, one line", None)] * 5,
         notes="selector(): sales playbook rows; optional small image per row.")

process("Process in five steps", "Subtitle: what the customer gets at the end",
        [("Step one", "What happens"), ("Step two", "What happens"), ("Step three", "What happens"), ("Step four", "What happens"), ("Step five", "What happens")],
        [("shield-check", "Assurance", "One or two lines of proof."), ("award", "Assurance", "One or two lines of proof."), ("factory", "Assurance", "One or two lines of proof.")],
        tag="Tag", notes="process(): only for real sequences (ODM program, onboarding, deployment).")

proof("Proof: factory, case study or rollout", "Subtitle: the claim this slide proves",
      [("radio-tower", "Point heading", "One line"), ("store", "Point heading", "One line"), ("briefcase", "Point heading", "One line")],
      [("blue", "LABEL", "000", "unit"), ("black", "LABEL", "000", "unit"), ("navy", "LABEL", "000", "unit")],
      [("smt-placement", "Caption"), ("production-line", "Caption"), ("assembly-testing-atp", "Caption"), ("quality-testing", "Caption")],
      tag="Tag", notes="proof(): 3 points, 3 cards, 4 photos with captions.")

closing("Closing headline: the one thing to remember", "Subtitle: who it is for",
        [("Offer one", "One line", ["Item", "Item", "Item"]), ("Offer two", "One line", ["Item", "Item", "Item"]), ("Offer three", "One line", ["Item", "Item", "Item"])],
        ["Business impact one", "Business impact two", "Business impact three"],
        ctas=[("file-text", "Request a quote"), ("handshake", "Find a partner"), ("factory", "Start an ODM enquiry")],
        notes="closing(): 3 offers (first highlighted), 3 impacts, up to 3 call-to-action buttons.")

save(OUT, "Foredge deck template")
