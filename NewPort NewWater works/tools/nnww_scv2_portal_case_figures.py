# -*- coding: utf-8 -*-
"""Figures for the portal contract request design (three paths, review flow by system, request status).

Drawn at print size (7.0 inch wide), so font sizes are real. Uses the canvas of uc_application_architecture_figures:
text that does not fit its box raises an error.
"""
import os, sys
from uc_application_architecture_figures import Canvas, C, GREY, LINE
from matplotlib.patches import Rectangle

C.update({"p1": ("#1B8A4C", "#E3F3E9"), "p2": ("#C77700", "#FFF1D9"), "p3": ("#B03A2E", "#FBE9E7"), "lane": ("#B8C4BD", "#F6F9F7")})


def rect(c, x, y, w, h, fill, z):
    """Plain rectangle; the PowerPoint canvas brings its own method."""
    if hasattr(c, "rect"):
        return c.rect(x, y, w, h, C["lane"][0], fill)
    c.ax.add_patch(Rectangle((x, y), w, h, lw=.8, ec=C["lane"][0], fc=fill, zorder=z))


def paths(path, c=None):
    c = c or Canvas(7.0, 4.3)
    c.box(0, 17, 12.5, 10.5, "Portal", ["SEW or other", "Customer sends", "a request"], "ext")
    c.box(16, 17, 13.5, 10.5, "Integration Suite", ["Checks login and", "format, stops", "duplicates"], "hub", tfs=8)
    c.box(33, 17, 13.5, 10.5, "S/4HANA check", ["Dry run with the", "same rules as for", "agents (D1)"], "sap")
    c.link(12.5, 22.2, 16, 22.2); c.link(29.5, 22.2, 33, 22.2)
    for y, k, t, l in ((31.3, "p1", "Path 1: automatic", ["All rules pass", "S/4HANA creates the contract", "No case"]),
                       (17, "p2", "Path 2: review first", ["A person must check or approve", "Case opens, nothing is changed", "yet in S/4HANA (G15)"]),
                       (2.7, "p3", "Path 3: failed", ["Check passed, S/4HANA then failed", "Case opens with the error (D4)"])):
        c.box(50.5, y, 20.2, 10.5, t, l, k, fs=6.9)
    c.elbow([(46.5, 22.2), (48.5, 22.2), (48.5, 36.5), (50.5, 36.5)]); c.link(46.5, 22.2, 50.5, 22.2, "-|>"); c.elbow([(48.5, 22.2), (48.5, 8), (50.5, 8)])
    c.elbow([(50.5, 39.6), (6.2, 39.6), (6.2, 27.5)]); c.text(7, 38.9, "Answer: done (path 1), received for review (2), problem (3)", 6.8, col=GREY)
    c.box(24, 2.7, 20, 8, "Agent in Service Cloud V2", ["Solves the case and starts the", "move or rate change in S/4HANA"], "new", fs=6.9, tfs=8)
    c.elbow([(60, 17), (60, 14.6), (46.3, 14.6), (46.3, 8.9), (44, 8.9)]); c.link(50.5, 4.6, 44, 4.6, "-|>")
    c.link(37, 10.7, 37, 17, "-|>")
    c.save(path)


def swim(path, c=None):
    W, H = 7.0, 4.2
    c = c or Canvas(W, H)
    lanes = ["Customer\nand portal", "Integration\nSuite", "S/4HANA", "Service Cloud\nV2"]
    lh = 9.9
    Y = [H * 10 - 1 - lh * (i + 1) for i in range(4)]
    for y, n in zip(Y, lanes):
        rect(c, -0.6, y, 71.2, lh, C["lane"][1], 0); rect(c, -0.6, y, 8.6, lh, "#DCEBE1", 1)
        c.text(3.7, y + lh / 2, n, 7.2, True, ha="center", va="center", box=(-0.6, y, 8.6, lh))
    X = [9.2, 21.7, 34.2, 46.7, 59.2]; w, h = 11, 6.8

    def b(col, lane, n, t, l, k="ext"):
        x, y = X[col], Y[lane] + (lh - h) / 2
        c.box(x, y, w, h, f"{n}  {t}", l, k, fs=6.4, tfs=7.2)
        return x, y

    b(0, 0, 1, "Request", ["Data, date and", "documents"])
    b(0, 1, 2, "Receive", ["Format and", "duplicate check"], "hub")
    b(0, 2, 3, "Dry run", ["Result: review", "needed, reason"], "sap")
    b(1, 1, 4, "Create case", ["Type, category,", "documents"], "hub")
    b(1, 0, 5, "Confirmation", ["Request number,", "\"In review\""])
    b(1, 3, 6, "Route", ["Team and", "service level"], "new")
    b(2, 3, 7, "Check", ["Agent follows", "the steps"], "new")
    b(2, 0, 8, "Add missing", ["Only if asked:", "document, reply"])
    b(3, 3, 9, "Approve", ["Only if needed:", "supervisor"], "new")
    b(4, 3, 10, "Execute", ["Start move or", "rate change"], "new")
    b(4, 2, 11, "Update", ["Contract created", "or changed"], "sap")
    b(4, 1, 12, "Status", ["Read from the", "case on request"], "hub")
    b(4, 0, 13, "Result", ["\"Completed\" and", "e-mail"])
    mid = lambda i: X[i] + w / 2
    bot = lambda l: Y[l] + (lh - h) / 2
    top = lambda l: bot(l) + h
    cy = lambda l: Y[l] + lh / 2
    c.link(mid(0), bot(0), mid(0), top(1), "-|>"); c.link(mid(0), bot(1), mid(0), top(2), "-|>")
    c.elbow([(X[0] + w, cy(2)), (mid(1) - 2, cy(2)), (mid(1) - 2, bot(1))])
    c.link(mid(1), top(1), mid(1), bot(0), "-|>"); c.link(mid(1) + 2, bot(1), mid(1) + 2, top(3), "-|>")
    for i in (1, 2, 3):
        c.link(X[i] + w, cy(3), X[i + 1], cy(3), "-|>")
    c.link(mid(2), top(3), mid(2), bot(0))
    for a, d in ((3, 2), (2, 1), (1, 0)):
        c.link(mid(4), top(a), mid(4), bot(d), "-|>")
    c.save(path)


def status(path, c=None):
    c = c or Canvas(7.0, 1.75)
    top = [(0, "Received", "01 Open", "ext"), (18.8, "In review", "02, Z1, Z2, Z3", "sap"), (37.6, "Completed", "05, result Approved", "p1"), (56.4, "Not approved", "05, result Declined", "p3")]
    for x, t, l, k in top:
        c.box(x, 10.6, 14.2, 5.6, t, [l], k, fs=6.9)
    c.box(18.8, 1, 14.2, 5.6, "We need something", ["from you:  04"], "p2", fs=6.9, tfs=7.4)
    c.box(37.6, 1, 14.2, 5.6, "Cancelled", ["05 or Z8, withdrawn"], "ext", fs=6.9)
    c.link(14.2, 13.4, 18.8, 13.4, "-|>"); c.link(33, 13.4, 37.6, 13.4, "-|>"); c.link(25.9, 10.6, 25.9, 6.6)
    c.elbow([(33, 15), (35.3, 15), (35.3, 17), (63.5, 17), (63.5, 16.2)]); c.elbow([(33, 11.6), (35.3, 11.6), (35.3, 3.8), (37.6, 3.8)])
    c.save(path)


def build(out):
    os.makedirs(out, exist_ok=True)
    r = {}
    for n, f in (("paths", paths), ("flow", swim), ("status", status)):
        r[n] = os.path.join(out, f"portal_case_{n}.png"); f(r[n])
    return r


if __name__ == "__main__":
    print(build(sys.argv[1]))
