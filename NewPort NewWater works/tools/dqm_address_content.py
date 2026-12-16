# -*- coding: utf-8 -*-
"""Shared content for the DQM setup guide and the G10 design v1.2: estimate, tests, sources and the flow figure."""
import os, tempfile

PKG = "SAP Sales Cloud and SAP Service Cloud Version 2 Integration with SAP DQM"
FLOW_CLEANSE = "Cleanse Address in SAP DQM"
FLOW_REGION = "Replicate Value Mapping for Region from SAP DQM"
TEMPLATE = "Integrate Address with SAP DQM"
SCHEDULE = "Schedule Replication of Value Mapping for Region from SAP DQM"
GROUP = "Integration with SAP DQM"
MESSAGE = "regionCodeValueMappingDQMReplicationMessageIn"

# (work, low, high) person-days, option B
EFFORT = [
    ("Activate DQM in SAP BTP", 0.5, 1.0),
    ("Copy, configure and deploy the two integration flows", 1.0, 1.5),
    ("Communication system and configuration in Service Cloud V2", 0.5, 1.0),
    ("Region mapping and check of all US states", 0.5, 0.5),
    ("Tests, including the move-in", 1.5, 1.5),
    ("Repeat the setup in QA and production", 1.0, 1.5),
]
LOW, HIGH = sum(e[1] for e in EFFORT), sum(e[2] for e in EFFORT)
assert (LOW, HIGH) == (5.0, 7.0)

# (id, test, expected)
TESTS = [
    ("T01", "Correct service-area address, Validate Address on an individual customer", "Address accepted"),
    ("T02", "Same test on an account", "Address accepted"),
    ("T03", "Misspelled street", "Correct street returned"),
    ("T04", "Wrong ZIP code", "Correct ZIP code returned"),
    ("T05", "Address that does not exist", "Error message. Write down whether the agent can still save"),
    ("T06", "Apartment or unit number", "Unit stays in the right field"),
    ("T07", "PO box", "Write down the result. SAP does not describe it"),
    ("T08", "Select a suggestion while typing", "The suggestion replaces the typed address"),
    ("T09", "Addresses in Virginia, three other states, and a military address (AE or AP)", "State is filled every time"),
    ("T10", "Move-in step 3, new mailing address, select Next", "The validation screen opens by itself. There is no button in this step"),
    ("T11", "Move-out, forwarding address", "Write down the result. SAP does not describe it"),
    ("T12", "New-construction address that DQM does not know", "The agreed exception rule works"),
    ("T13", "Integration flow stopped", "Clear error. Write down whether the agent can still save"),
    ("T14", "Customer created through an interface", "No DQM call"),
    ("T15", "Validated address in S/4HANA after replication", "Same address in both systems. No rejection"),
]

H = "https://help.sap.com/docs/"
D = H + "SAP_Data_Quality_Management_microservices_for_location_data/d95546360fea44988eb614718ff7e959/"
K = "https://userapps.support.sap.com/sap/support/knowledge/en/"
SOURCES = [
    ("SAP integration guide, Service Cloud V2 with DQM", H + "CX_NG_SALES_SVC/8e9efa051062451b885c10c97351e9e4/97978488711846f7b621026ff63f6d06.html"),
    ("SAP, Enabling DQM Microservices", D + "687506470c6f4becbd64334d1965b476.html"),
    ("SAP, DQM service plans", D + "a7352caca1a64474b9d98725421b86bf.html"),
    ("SAP, DQM plan update", D + "fdc7ec86033b452398e2f9fa989927db.html"),
    ("SAP, DQM billing", D + "f2e5574c6dbc40c8ab1fa2ca12a02672.html"),
    ("SAP, DQM country coverage", D + "1d9c9b02a6b1434c89f2929e3636e431.html"),
    ("SAP, Create Communication Configurations", H + "CX_NG_SVC/56436b4e8fa84dc8b4408c7795a012c4/de5c489ab7fe46348269984b840569e1.html"),
    ("SAP, Configure Spatial Services", H + "CX_NG_SALES/348d3cace0eb4146a4af6e018cbbb88c/4a0215e77a3e497ebd74ee382968fc51.html"),
    ("SAP Note 3730680, DQM usage rules", K + "3730680"),
    ("SAP Note 3748654, validation of the new mailing address in move-in", K + "3748654"),
    ("SAP Note 3745754, Validate Address is greyed out (preview only)", K + "3745754"),
    ("SAP Business Accelerator Hub, integration package 1.0.2", "https://api.sap.com/package/SAPSalesCloudandSAPServiceCloudVersion2IntegrationwithSAPDQM/overview"),
]


def figure():
    """Draw the flow and return the path of the picture."""
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.patches import FancyBboxPatch
    plt.rcParams["font.family"] = "Segoe UI"
    fig, ax = plt.subplots(figsize=(10, 3.9), dpi=200)
    ax.set_xlim(0, 100); ax.set_ylim(0, 39); ax.axis("off")

    def box(x, y, w, h, head, text, fill, ink="white"):
        ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0,rounding_size=1.2", fc=fill, ec="#0F5132", lw=1.2))
        ax.text(x + w / 2, y + h - 2.6, head, ha="center", va="center", fontsize=11, fontweight="bold", color=ink)
        ax.text(x + w / 2, y + (h - 4) / 2, text, ha="center", va="center", fontsize=8.8, color=ink, linespacing=1.35)

    def arrow(a, b, label=None, at=None):
        ax.annotate("", xy=b, xytext=a, arrowprops=dict(arrowstyle="-|>", color="#0F5132", lw=1.6, mutation_scale=14))
        if label:
            ax.text(*at, label, ha="center", va="center", fontsize=8.6, color="black", linespacing=1.3)

    box(1, 22, 24, 15, "SAP Service Cloud V2", "Agent checks an address\nor selects Next in move-in", "#1B8A4C")
    box(38, 22, 24, 15, "Cloud Integration", "Flow: Cleanse Address\nin SAP DQM", "#0F5132")
    box(75, 22, 24, 15, "SAP DQM on SAP BTP", "Checks and corrects\nthe address", "#1B8A4C")
    box(1, 1, 24, 12, "SAP S/4HANA", "Business partner address", "#EEF6F0", "black")
    arrow((25.4, 32), (37.6, 32), "1  Address", (31.5, 34)); arrow((62.4, 32), (74.6, 32), "2  Address", (68.5, 34))
    arrow((74.6, 26.5), (62.4, 26.5), "3  Result", (68.5, 24.4)); arrow((37.6, 26.5), (25.4, 26.5), "4  Result", (31.5, 24.4))
    arrow((13, 21.6), (13, 13.4))
    ax.text(15, 17.5, "5  Saved address is replicated", ha="left", va="center", fontsize=8.6, color="black")
    ax.text(38, 7, "Addresses from the portal, other interfaces and the migration\ndo not pass through DQM.", ha="left", va="center", fontsize=9.2, color="black", linespacing=1.4)
    p = os.path.join(tempfile.gettempdir(), "dqm_flow.png")
    fig.savefig(p, bbox_inches="tight", pad_inches=0.05); plt.close(fig)
    return p
