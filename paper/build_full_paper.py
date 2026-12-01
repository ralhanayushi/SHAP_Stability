# -*- coding: utf-8 -*-
"""
Script to generate the complete IEEE Research Paper:
1. IEEE_Research_Paper_SHAP_Stability.docx (Full Word Document with embedded tables & figures)
2. IEEE_Research_Paper_SHAP_Stability.tex (Full IEEEtran LaTeX Document)
3. references.bib (BibTeX Bibliography)
"""

import os
import sys
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

paper_dir = r"c:\Users\bhumi w\OneDrive\Desktop\shap\shap_churn_stability\paper"
results_dir = r"c:\Users\bhumi w\OneDrive\Desktop\shap\shap_churn_stability\results"
os.makedirs(paper_dir, exist_ok=True)

print("Starting generation of IEEE Research Paper...")

# -------------------------------------------------------------
# 1. GENERATE BIBTEX FILE
# -------------------------------------------------------------
bib_content = r"""@inproceedings{lundberg2017unified,
  author    = {Scott M. Lundberg and Su-In Lee},
  title     = {A Unified Approach to Interpreting Model Predictions},
  booktitle = {Advances in Neural Information Processing Systems 30 (NeurIPS 2017)},
  pages     = {4765--4774},
  year      = {2017}
}

@article{lundberg2020nature,
  author    = {Scott M. Lundberg and Gabriel G. Erion and Hugh Chen and Alex DeGrave and Jacob M. Prutkin and Bala Nair and Ronit Katz and Jonathan Himmelfarb and Nisha Bansal and Su-In Lee},
  title     = {From local explanations to global understanding with explainable {AI} for trees},
  journal   = {Nature Machine Intelligence},
  volume    = {2},
  number    = {1},
  pages     = {56--67},
  year      = {2020},
  doi       = {10.1038/s42256-019-0138-9}
}

@article{breiman2001two,
  author    = {Leo Breiman},
  title     = {Statistical Modeling: The Two Cultures (with comments and a rejoinder by the author)},
  journal   = {Statistical Science},
  volume    = {16},
  number    = {3},
  pages     = {199--231},
  year      = {2001}
}

@article{breiman2001rf,
  author    = {Leo Breiman},
  title     = {Random Forests},
  journal   = {Machine Learning},
  volume    = {45},
  number    = {1},
  pages     = {5--32},
  year      = {2001}
}

@inproceedings{chen2016xgboost,
  author    = {Tianqi Chen and Carlos Guestrin},
  title     = {{XGBoost}: A Scalable Tree Boosting System},
  booktitle = {Proceedings of the 22nd ACM SIGKDD International Conference on Knowledge Discovery and Data Mining},
  pages     = {785--794},
  year      = {2016},
  doi       = {10.1145/2939672.2939785}
}

@inproceedings{prokhorenkova2018catboost,
  author    = {Liudmila Prokhorenkova and Gleb Gusev and Aleksandr Vorobev and Anna Veronika Dorogush and Andrey Gulin},
  title     = {{CatBoost}: unbiased boosting with categorical features},
  booktitle = {Advances in Neural Information Processing Systems 31 (NeurIPS 2018)},
  pages     = {6638--6648},
  year      = {2018}
}

@article{krishna2024disagreement,
  author    = {Satyapriya Krishna and Tessa Han and Alex Gu and Steven Wu and Shahin Jabbari and Himabindu Lakkaraju},
  title     = {The Disagreement Problem in Explainable Machine Learning: A Practitioner's Perspective},
  journal   = {Transactions on Machine Learning Research},
  year      = {2024}
}

@inproceedings{kumar2020problems,
  author    = {I. Elizabeth Kumar and Suresh Venkatasubramanian and Carlos Scheidegger and Sorelle Friedler},
  title     = {Problems with Shapley-value-based explanations as feature importance measures},
  booktitle = {Proceedings of the 37th International Conference on Machine Learning (ICML 2020)},
  volume    = {119},
  pages     = {5491--5500},
  year      = {2020}
}

@article{joy2024bigdata,
  author    = {Uzzal Ghosh Joy and Kazi Ehsanul Hoque and Mohammad Nur Uddin and Lalon Chowdhury and Seong-Bae Park},
  title     = {A Big Data-Driven Hybrid Model for Enhancing Streaming Service Customer Retention Through Churn Prediction Integrated With Explainable {AI}},
  journal   = {IEEE Access},
  volume    = {12},
  pages     = {69130--69150},
  year      = {2024},
  doi       = {10.1109/ACCESS.2024.3401247}
}

@inproceedings{parmaksiz2024feature,
  author    = {Hakan Parmaks{\i}z and {\"O}zlem {\"O}zt{\"u}rk},
  title     = {Feature Selection Strategies: A Comparative Analysis of {SHAP-XAI} and Importance-Based Methods in Customer Churn Data},
  booktitle = {Proceedings of the International Conference on Applied Economics and Finance (ICOAEF XII)},
  pages     = {316--342},
  year      = {2024}
}

@article{peng2023research,
  author    = {Ke Peng and Yan Peng and Wenguang Li},
  title     = {Research on customer churn prediction and model interpretability analysis},
  journal   = {PLOS ONE},
  volume    = {18},
  number    = {7},
  pages     = {e0289724},
  year      = {2023},
  doi       = {10.1371/journal.pone.0289724}
}

@article{oprea2025customer,
  author    = {Simona-Vasilica Oprea and Adela B{\^a}ra},
  title     = {Customer-Centric Decision-Making with {XAI} and Counterfactual Explanations for Churn Mitigation},
  journal   = {Journal of Theoretical and Applied Electronic Commerce Research},
  volume    = {20},
  number    = {2},
  pages     = {129--152},
  year      = {2025},
  doi       = {10.3390/jtaer200200129}
}

@misc{gregory2018wsdm,
  author    = {Brian Gregory},
  title     = {Predicting Customer Churn: Extreme Gradient Boosting with Temporal Data},
  year      = {2018},
  howpublished = {arXiv:1802.03396}
}

@misc{kkbox2018challenge,
  author    = {{WSDM and KKBox}},
  title     = {{WSDM - KKBox's Churn Prediction Challenge}},
  year      = {2018},
  howpublished = {\url{https://www.kaggle.com/c/kkbox-churn-prediction-challenge}}
}
"""

with open(os.path.join(paper_dir, "references.bib"), "w", encoding="utf-8") as f:
    f.write(bib_content)
print("Saved references.bib")

# -------------------------------------------------------------
# 2. GENERATE IEEE WORD DOCUMENT (.DOCX)
# -------------------------------------------------------------
doc = docx.Document()

# Page Margins (0.75 in for standard paper formatting)
for section in doc.sections:
    section.top_margin = Inches(0.75)
    section.bottom_margin = Inches(0.75)
    section.left_margin = Inches(0.75)
    section.right_margin = Inches(0.75)

# Styling Helper Functions
def add_title(text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.space_before = Pt(0)
    run = p.add_run(text)
    run.font.name = "Times New Roman"
    run.font.size = Pt(18)
    run.font.bold = True
    return p

def add_authors():
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(4)
    run = p.add_run("Bhumi Wadhwani (EN23CS301265) and Ayushi Ralhan (EN23CS301251)")
    run.font.name = "Times New Roman"
    run.font.size = Pt(11)
    run.font.bold = True

    p2 = doc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p2.paragraph_format.space_after = Pt(4)
    run2 = p2.add_run("Department of Computer Science & Engineering, Faculty of Engineering\nMedi-Caps University, Indore, Madhya Pradesh, India")
    run2.font.name = "Times New Roman"
    run2.font.size = Pt(10)
    run2.font.italic = True

    p3 = doc.add_paragraph()
    p3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p3.paragraph_format.space_after = Pt(14)
    run3 = p3.add_run("Guided by: Prof. Ajaj Khan, Dr. Margi Chhabra, Prof. Tithirupa Tapaswini")
    run3.font.name = "Times New Roman"
    run3.font.size = Pt(10)

def add_heading_1(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    run = p.add_run(text)
    run.font.name = "Times New Roman"
    run.font.size = Pt(11)
    run.font.bold = True
    return p

def add_heading_2(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(2)
    run = p.add_run(text)
    run.font.name = "Times New Roman"
    run.font.size = Pt(10.5)
    run.font.italic = True
    run.font.bold = True
    return p

def add_heading_3(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    run = p.add_run(text)
    run.font.name = "Times New Roman"
    run.font.size = Pt(10)
    run.font.italic = True
    return p

def add_p(text, bold_prefix=None):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.05
    if bold_prefix:
        r_b = p.add_run(bold_prefix)
        r_b.font.name = "Times New Roman"
        r_b.font.size = Pt(10)
        r_b.font.bold = True
    run = p.add_run(text)
    run.font.name = "Times New Roman"
    run.font.size = Pt(10)
    return p

def set_cell_shading(cell, color_hex="F2F2F2"):
    shading_xml = f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>'
    cell._tc.get_or_add_tcPr().append(parse_xml(shading_xml))

def set_cell_margins(cell, top=100, bottom=100, left=150, right=150):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = parse_xml(f'<w:tcMar {nsdecls("w")}><w:top w:w="{top}" w:type="dxa"/><w:bottom w:w="{bottom}" w:type="dxa"/><w:left w:w="{left}" w:type="dxa"/><w:right w:w="{right}" w:type="dxa"/></w:tcMar>')
    tcPr.append(tcMar)

def format_table(table, col_widths, headers, data):
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    # Header row
    hdr_cells = table.rows[0].cells
    for i, h in enumerate(headers):
        hdr_cells[i].text = h
        hdr_cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = hdr_cells[i].paragraphs[0].runs[0]
        run.font.name = "Times New Roman"
        run.font.size = Pt(9)
        run.font.bold = True
        set_cell_shading(hdr_cells[i], "D9E1F2")
        set_cell_margins(hdr_cells[i], top=120, bottom=120, left=100, right=100)
    
    # Data rows
    for row_idx, row_data in enumerate(data):
        row_cells = table.add_row().cells
        for col_idx, val in enumerate(row_data):
            row_cells[col_idx].text = str(val)
            p = row_cells[col_idx].paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if col_idx > 0 else WD_ALIGN_PARAGRAPH.LEFT
            if len(p.runs) > 0:
                p.runs[0].font.name = "Times New Roman"
                p.runs[0].font.size = Pt(8.5)
            set_cell_margins(row_cells[col_idx], top=80, bottom=80, left=100, right=100)
            if row_idx % 2 == 1:
                set_cell_shading(row_cells[col_idx], "F9FBFD")

    # Set widths
    for row in table.rows:
        for idx, width in enumerate(col_widths):
            row.cells[idx].width = width

print("Adding paper content to docx...")

# TITLE & AUTHORS
add_title("Evaluating the Stability of SHAP Explanations Across Machine Learning Models for Music-Streaming Customer Churn Prediction")
add_authors()

# ABSTRACT & KEYWORDS
add_p(
    "Customer churn prediction is vital for subscriber retention in the digital streaming economy. "
    "While Explainable Artificial Intelligence (XAI) frameworks, especially SHAP (SHapley Additive exPlanations), "
    "are extensively deployed to interpret complex ensemble classifiers, standard practice routinely assumes that an explanation "
    "extracted from a single accurate model represents an algorithm-agnostic ground truth. However, distinct model architectures "
    "can achieve comparable classification performance while relying on fundamentally different internal decision mechanisms (the Rashomon effect). "
    "This paper presents a rigorous empirical investigation into the cross-model stability of Tree-SHAP explanations using the large-scale "
    "Kaggle WSDM KKBOX Churn Prediction Challenge dataset. To ensure empirical validity, we institute strict temporal cutoff controls "
    "(T_early = 2017-01-31 and T_late = 2017-02-28) with a 60-day historical lookback window, entirely eliminating look-ahead target leakage. "
    "We train and tune three distinct tree ensembles—Random Forest, XGBoost, and CatBoost—incorporating validation-based F1 threshold optimization. "
    "On the strictly isolated out-of-time test cohort (N = 25,000), the models achieve robust predictive performance (ROC-AUC: 0.7784–0.7984; "
    "PR-AUC: 0.3217–0.3587; Accuracy: 87.38%–89.96%) with a high three-model prediction consensus rate of 93.58%. "
    "We evaluate explanation stability at both global cohort and localized per-customer levels. Globally, gradient-boosted trees exhibit high concordance "
    "(XGBoost vs. CatBoost: Spearman rank correlation rho = 0.9601; Top-5 Jaccard similarity = 1.0000 with 5/5 identical features), whereas bagging-based "
    "Random Forest demonstrates substantial attribution divergence (Top-5 Jaccard = 0.4286 with only 3/5 overlap). "
    "Locally across a 100-customer stratified cohort, XGBoost and CatBoost maintain high per-customer SHAP vector correlation (r = 0.9417) "
    "and sign agreement (83.56%), while Random Forest exhibits weaker concordance (r = 0.7913). Interestingly, in cases of model prediction disagreement, "
    "directional vector correlation remains remarkably strong (r = 0.9704 for XGBoost vs. CatBoost), indicating that threshold boundary shifts rather than "
    "inverted feature physics drive prediction differences. "
    "Finally, we map SHAP churn attributions to four actionable retention policies (renewal support, plan/price communication, engagement campaigns, "
    "and general review). While overall multi-model policy concordance is 74.0% (94.0% between XGBoost and CatBoost), Random Forest disproportionately prescribes "
    "pricing adjustments (38.0%) compared to gradient boosters (27.0%–28.0%), which favor expiration support (55.0%–57.0%). "
    "These findings confirm that Tree-SHAP explanations reflect model-internal associative mechanisms rather than causal customer churn drivers, "
    "underscoring the necessity of multi-model explanation audits before deploying operational XAI retention interventions.",
    bold_prefix="Abstract— "
)

add_p(
    "Customer churn prediction, Explainable AI (XAI), SHapley Additive exPlanations (SHAP), TreeExplainer, explanation stability, "
    "Rashomon effect, retention decision concordance, KKBOX dataset, temporal data leakage, Random Forest, XGBoost, CatBoost.",
    bold_prefix="Keywords— "
)

# SECTION I: INTRODUCTION
add_heading_1("I. INTRODUCTION")
add_p(
    "Customer churn—the phenomenon whereby subscribers discontinue paid services—represents a primary determinant of long-term viability "
    "in subscription-based business models [1]. In on-demand music streaming platforms such as Spotify, Apple Music, and KKBOX, acquiring new users "
    "typically incurs marketing acquisition costs substantially higher than the expenditure required to retain active subscribers. Consequently, deploying "
    "predictive machine learning (ML) models to identify high-risk subscribers before service lapse is standard industrial practice [5], [6]."
)
add_p(
    "While high classification accuracy is necessary, modern operational environments require actionable interpretability. Enterprise stakeholders, "
    "retention managers, and regulatory frameworks (e.g., European GDPR provisions regarding automated decision-making) demand transparent justifications "
    "for automated interventions [8], [9]. To bridge this gap, Explainable Artificial Intelligence (XAI) techniques have become ubiquitous. "
    "Among these, SHapley Additive exPlanations (SHAP), grounded in cooperative game theory [1], has emerged as the premier attribution framework, "
    "particularly following the development of the computationally efficient TreeExplainer algorithm for decision tree ensembles [2]."
)
add_p(
    "In typical data science workflows, practitioners train an ensemble model, confirm its validation metrics, compute SHAP attributions, and interpret "
    "the highest-ranking features as the underlying commercial drivers of customer attrition. This standard paradigm rests upon an unstated and potentially "
    "perilous assumption: that explanations derived from a high-performing model reflect an algorithm-agnostic ground truth [8]. "
    "However, foundational statistical theory highlights the 'Rashomon effect' [3]—the existence of multiple distinct predictive models that achieve "
    "virtually identical empirical accuracy over the same dataset while relying on conflicting combinations of internal features. "
    "If different machine learning algorithms explain the churn risk of the exact same subscriber using divergent feature attributions, which explanation "
    "should guide commercial retention budgets?"
)
add_p(
    "This research addresses this vulnerability through an empirical, multi-tiered stability evaluation system. Rather than treating churn classification "
    "as the primary research objective, we leverage out-of-time prediction performance as an experimental baseline to rigorously evaluate whether SHAP "
    "explanations are stable across model families, subscriber subgroups, and operational decision mappings. Specifically, our paper delivers five core contributions:"
)
add_p("1. Strict Temporal Leakage Elimination: We formulate an end-to-end temporal data engineering architecture using the Kaggle WSDM KKBOX Churn Prediction Challenge dataset [4]. By defining non-overlapping historical cutoff dates (T_early = 2017-01-31 and T_late = 2017-02-28) and lookback windows, we guarantee zero target leakage across 25,000 customer cohorts.")
add_p("2. Out-of-Time Ensemble Benchmarking: We train, tune, and evaluate three prominent tree-based architectures—Random Forest (bagging) [10], XGBoost [11], and CatBoost [12]—incorporating validation threshold optimization to address severe 1:10 class imbalance.")
add_p("3. Global Explanation Stability Auditing: We quantify macro-level explanation concordance using Spearman rank correlation (rho) of complete feature hierarchies and Jaccard similarity across Top-K feature sets (K in {5, 10, 15}).")
add_p("4. Local Per-Customer Explanation Consistency: Across a stratified 100-customer test cohort, we examine per-customer SHAP attribution vector correlations, sign agreements, and feature overlaps across diverse behavioral subgroups (All Agreement, Model Disagreement, Churners, and Non-Churners).")
add_p("5. Operational Retention Concordance Framework: We establish a transparent, rule-based retention decision engine that translates dominant positive churn drivers into commercial interventions, empirically demonstrating how explanation divergence alters business spending.")

# SECTION II: RELATED WORK
add_heading_1("II. RELATED WORK")
add_heading_2("A. Churn Prediction in Subscription and Streaming Services")
add_p(
    "Predictive modeling of customer attrition has evolved from classical statistical survival analysis to sophisticated gradient-boosted ensembles "
    "and deep architectures. In the benchmark WSDM KKBOX Churn Prediction Challenge [4], Gregory [5] achieved first place among 575 international teams "
    "utilizing XGBoost, demonstrating that rigorous temporal feature aggregation over longitudinal listening logs and transaction histories is critical. "
    "Joy et al. [6] proposed a hybrid deep learning and tree-ensemble framework on streaming data, integrating post-hoc XAI to identify user engagement "
    "decline. Similarly, Peng et al. [11] investigated customer churn in financial institutions, highlighting how demographic versus transactional attributes "
    "influence retention. Oprea and Bara [12] introduced counterfactual XAI explanations for churn mitigation, emphasizing that retention teams require "
    "prescriptive guidance rather than static risk scores."
)
add_heading_2("B. Game-Theoretic Interpretability and Tree-SHAP")
add_p(
    "Lundberg and Lee [1] introduced SHAP as a unified framework combining previous additive feature attribution methods (including LIME, DeepLIFT, "
    "and Shapley regression). Grounded in cooperative game theory, SHAP uniquely satisfies desirable axiomatic properties: Local Accuracy, Missingness, "
    "and Consistency. In subsequent work, Lundberg et al. [2] developed TreeExplainer, reducing the exponential computational complexity of exact Shapley "
    "values from O(TL2^M) to low polynomial time O(TLD^2), where T is tree count, L is leaf count, and D is maximum tree depth. "
    "This breakthrough enabled widespread industrial adoption of SHAP in tree-ensemble pipelines [7]."
)
add_heading_2("C. The Disagreement Problem and Theoretical Limits of Explanations")
add_p(
    "Despite widespread deployment, post-hoc explanation methods face significant theoretical and practical challenges. Krishna et al. [8] formalized "
    "'The Disagreement Problem in Explainable Machine Learning', demonstrating through large-scale empirical studies and practitioner interviews "
    "that different explanation methods (e.g., LIME, SHAP, Integrated Gradients) routinely provide conflicting explanations for identical model predictions. "
    "They noted that industry practitioners frequently rely on ad-hoc heuristics to resolve such discrepancies. "
    "Furthermore, Kumar et al. [9] exposed mathematical and conceptual problems in applying Shapley values as feature importance measures, "
    "specifically noting that off-manifold feature evaluations and correlated feature credit sharing can obscure true model mechanics. "
    "Breiman's seminal treatise [3] underscored that disparate statistical models often fit complex empirical data equally well while embodying "
    "conflicting structural relationships."
)
add_heading_2("D. Research Gap")
add_p(
    "Existing literature predominantly compares different explanation algorithms applied to a single model [8], or reports single-model SHAP bar charts "
    "as unchallenged ground truth [6], [7]. Very few empirical studies have systematically audited whether the same explanation technique (Tree-SHAP) "
    "remains stable across distinct ensemble learning paradigms (bagging vs. gradient boosting) trained on identical, leakage-safe temporal data, "
    "and how such stability impacts downstream operational decision-making. This paper directly addresses this gap."
)

# SECTION III: PROBLEM FORMULATION AND MATHEMATICAL FRAMEWORK
add_heading_1("III. PROBLEM FORMULATION AND MATHEMATICAL FRAMEWORK")
add_heading_2("A. Temporal Churn Formulation")
add_p(
    "Let U denote the universe of subscription customers. For any customer u in U and prediction cutoff date T_cutoff, the subscriber's historical interaction "
    "is observed strictly within the observation window [T_cutoff - W, T_cutoff], where W is the lookback horizon (fixed to 60 days). "
    "The target label Y_u in {0, 1} indicates whether customer u churns (fails to renew membership within a 30-day grace period following expiration). "
    "The classifier f_m: R^M -> [0, 1] maps an engineered feature vector x_u = [x_{u,1}, ..., x_{u,M}]^T in R^M to a predicted churn probability p_u = f_m(x_u)."
)
add_heading_2("B. Local Attribution via Shapley Values")
add_p(
    "Under cooperative game theory, the marginal contribution of feature j to the prediction f(x) over baseline expectation E[f(x)] is uniquely defined by: "
    "phi_j(x) = sum_{S subseteq F \ {j}} [|S|!(|F| - |S| - 1)! / |F|!] * [f_x(S union {j}) - f_x(S)], "
    "where F is the complete set of M features and S is a subset excluding feature j. "
    "Tree-SHAP guarantees local efficiency (additivity): f(x) = phi_0 + sum_{j=1}^M phi_j(x), where phi_0 = E[f(x)]."
)
add_heading_2("C. Global Feature Importance")
add_p(
    "The global importance I_j of feature j across an evaluation cohort of N customers is defined as the mean absolute SHAP value: "
    "I_j = (1 / N) * sum_{i=1}^N |phi_{i,j}|. "
    "Sorting features in descending order of I_j establishes the model-specific global importance ranking R_m."
)
add_heading_2("D. Explanation Stability Metrics")
add_p(
    "To measure cross-model explanation concordance, we define three mathematical stability metrics:",
    bold_prefix="Stability Metrics: "
)
add_p("1. Top-K Jaccard Similarity: For two models A and B with top-K feature sets S_A^K and S_B^K, J(S_A^K, S_B^K) = |S_A^K intersect S_B^K| / |S_A^K union S_B^K| in [0, 1]. A score of 1.0 represents complete set agreement.")
add_p("2. Spearman Rank Correlation (rho): Measures monotonic alignment between full feature rankings R_A and R_B: rho = 1 - [6 * sum_{j=1}^M d_j^2] / [M(M^2 - 1)], where d_j is the rank difference of feature j.")
add_p("3. Local Vector Correlation and Sign Agreement: For customer u, let phi_u^(A) and phi_u^(B) be M-dimensional SHAP attribution vectors. The Pearson correlation r_u = corr(phi_u^(A), phi_u^(B)) measures directional similarity. Contribution sign agreement is A_sign(u) = (1 / M) * sum_{j=1}^M I(sgn(phi_{u,j}^(A)) == sgn(phi_{u,j}^(B))), measuring whether models agree on whether a feature increases or decreases churn risk.")

# SECTION IV: DATASET AND TEMPORAL LEAKAGE PREVENTION
add_heading_1("IV. KKBOX DATASET AND TEMPORAL LEAKAGE PREVENTION")
add_heading_2("A. Dataset Architecture")
add_p(
    "The evaluation utilizes the Kaggle WSDM KKBOX Churn Prediction Challenge dataset [4], comprising five relational tables: "
    "train.csv and train_v2.csv (ground-truth binary churn labels), members_v3.csv (demographic attributes), "
    "transactions.csv and transactions_v2.csv (subscription payment logs), and user_logs.csv and user_logs_v2.csv (daily listening activity). "
    "In total, the raw logs encompass over 2.8 million users, 21.5 million transaction records, and nearly 400 million daily listening sessions."
)

# Table 1: Dataset Cohort Audit
p_tbl1 = doc.add_paragraph()
p_tbl1.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p_tbl1.add_run("TABLE I. TEMPORAL DATASET COHORT PARTITIONING AND COVERAGE AUDIT")
r.font.name = "Times New Roman"
r.font.size = Pt(9)
r.font.bold = True

t1 = doc.add_table(rows=1, cols=7)
headers1 = ["Cohort Partition", "Cutoff Date", "Customer Count", "Churn Rate", "Tx Coverage", "Log Coverage", "Demog Coverage"]
data1 = [
    ["Development Cohort", "2017-01-31", "24,388", "6.48%", "88.62%", "51.23%", "88.59%"],
    ["Out-of-Time Test Cohort", "2017-02-28", "25,000", "8.88%", "89.24%", "50.62%", "88.82%"]
]
format_table(t1, [Inches(1.5), Inches(1.0), Inches(1.0), Inches(0.8), Inches(0.9), Inches(0.9), Inches(0.9)], headers1, data1)

add_p("")
add_heading_2("B. Leakage Prevention Protocol")
add_p(
    "In customer analytics, look-ahead leakage is an acute risk. If transactions or playback logs recorded after T_cutoff are utilized "
    "to compute features, models learn trivial proxies for renewal (e.g., observing a payment executed in the target evaluation month). "
    "To ensure zero leakage: (i) all raw records with timestamps > T_cutoff are strictly masked prior to aggregation; "
    "(ii) historical lookback is bounded by [T_cutoff - 60, T_cutoff]; and (iii) preprocessing imputation statistics (feature medians and modes) "
    "are computed exclusively on the development training split and transformed forward onto validation and out-of-time test sets."
)
add_heading_2("C. Feature Engineering")
add_p(
    "We extract 88 engineered feature dimensions spanning three primary behavioral domains: "
    "(1) Subscription Dynamics: Transaction frequency (tx_count), total spend (tx_total_paid), mean daily expenditure, auto-renewal rates "
    "(tx_auto_renew_rate), cancellation frequency, days elapsed since last billing (tx_days_since_last), and days remaining until expiration (tx_days_until_expiry); "
    "(2) Listening Engagement: Active streaming days, total playback duration in seconds (log_total_secs), unique track diversity (log_total_unq), "
    "completion ratio (songs played to 100%), and skip ratio (songs terminated before 25% duration); and "
    "(3) Demographics: Cleaned subscriber age (filtered to plausible range [10, 100]), account tenure days, one-hot encoded city codes, "
    "registration mechanisms, and payment method channels."
)

# SECTION V: EXPERIMENTAL METHODOLOGY
add_heading_1("V. EXPERIMENTAL METHODOLOGY")
add_heading_2("A. System Architecture")
add_p(
    "The end-to-end experimental evaluation pipeline comprises six reproducible, modular stages: "
    "(1) Chunked, streaming ingestion and temporal boundary masking; (2) Leakage-safe aggregation and train-only median imputation; "
    "(3) Tree ensemble model training with class-weight rebalancing; (4) Out-of-time validation threshold tuning; "
    "(5) Tree-SHAP computation and stability matrix calculation; and (6) Actionable retention recommendation concordance mapping."
)
add_heading_2("B. Model Configurations and Tuning")
add_p(
    "We investigate three diverse tree ensemble architectures, each trained with fixed random seed 42 and class-weighting to counter 1:10 imbalance: "
    "(1) Random Forest: 100 trees, max_depth = 10, min_samples_leaf = 5, class_weight = 'balanced_subsample'; "
    "(2) XGBoost: 200 estimators, max_depth = 4, learning_rate = 0.05, subsample = 0.8, colsample_bytree = 0.8, scale_pos_weight = 10.5; and "
    "(3) CatBoost: 250 iterations, depth = 5, learning_rate = 0.05, auto_class_weights = 'Balanced'."
)
add_heading_2("C. Validation Threshold Optimization")
add_p(
    "Under severe class imbalance, the standard default classification threshold (t = 0.50) is arbitrary and suboptimal. "
    "We systematically optimize the decision threshold t* on the independent validation cohort to maximize the F1-score across 100 candidate thresholds in [0.01, 0.99]. "
    "The optimal thresholds identified are: t* = 0.56 for Random Forest, t* = 0.77 for XGBoost, and t* = 0.78 for CatBoost. "
    "These tuned thresholds are frozen and deployed directly to the isolated out-of-time test cohort."
)
add_heading_2("D. Stratified Evaluation Cohort Selection")
add_p(
    "Computing Tree-SHAP attributions across tens of thousands of customers requires substantial computational overhead. "
    "Following established methodology [2], [8], we extract a stratified cohort of N = 100 representative customers from the out-of-time test set, "
    "capturing key behavioral segments: Full Model Agreement (n = 80), Model Disagreement (n = 20), Actual Churners (n = 45), Actual Non-Churners (n = 55), "
    "as well as balanced representations of True Positives, False Positives, True Negatives, and False Negatives. "
    "Tree-SHAP values are calculated using an interventional background baseline of 100 representative instances."
)
add_heading_2("E. Operational Retention Action Mapping Engine")
add_p(
    "To evaluate commercial impact, we implement a rule-based engine mapping each customer's dominant positive churn driver (feature maximizing phi_{u,j}) "
    "to an operational CRM intervention: "
    "(i) Subscription & Expiration Features (last_is_auto_renew, tx_days_until_expiry, tx_cancel_rate) -> 'renewal_support' (targeted renewal alerts, auto-renew opt-in discounts); "
    "(ii) Pricing & Payment Features (plan_list_price, tx_mean_paid, payment_method_id) -> 'plan_or_price_communication' (downgrade to flexible tier, localized payment channel); "
    "(iii) Listening Activity Features (log_skip_ratio, log_active_days, log_total_secs) -> 'engagement_campaign' (personalized discovery playlists, push notifications); "
    "(iv) Demographic & Tenure Features (tenure_days, city, registered_via) -> 'general_review' (loyalty check-in, customer satisfaction survey)."
)

# SECTION VI: EXPERIMENTAL RESULTS
add_heading_1("VI. EXPERIMENTAL RESULTS AND EMPIRICAL ANALYSIS")
add_heading_2("A. Predictive Classification Performance")
add_p(
    "Table II details the performance of the three models on the out-of-time test set (N = 25,000). "
    "All three models demonstrate strong discriminative capability. XGBoost achieves the highest accuracy (89.96%), precision (0.4267), and ROC-AUC (0.7984). "
    "CatBoost displays virtually identical performance (accuracy 89.86%, precision 0.4195, ROC-AUC 0.7974, PR-AUC 0.3586). "
    "Random Forest exhibits higher recall (0.5128) and F1-score (0.4193) at the expense of lower precision (0.3546) and ROC-AUC (0.7784). "
    "Critically, all three models exhibit a three-way prediction consensus rate of 93.58%, establishing that all models function as effective churn classifiers."
)

# Table 2: Model Performance
p_tbl2 = doc.add_paragraph()
p_tbl2.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p_tbl2.add_run("TABLE II. OUT-OF-TIME TEST SET PREDICTIVE PERFORMANCE (N = 25,000)")
r.font.name = "Times New Roman"
r.font.size = Pt(9)
r.font.bold = True

t2 = doc.add_table(rows=1, cols=9)
headers2 = ["Model", "Accuracy", "Precision", "Recall", "F1-Score", "ROC-AUC", "PR-AUC", "Log Loss", "Threshold"]
data2 = [
    ["Random Forest", "87.38%", "0.3546", "0.5128", "0.4193", "0.7784", "0.3217", "0.4334", "0.56"],
    ["XGBoost", "89.96%", "0.4267", "0.3787", "0.4012", "0.7984", "0.3587", "0.4481", "0.77"],
    ["CatBoost", "89.86%", "0.4195", "0.3670", "0.3915", "0.7974", "0.3586", "0.4656", "0.78"]
]
format_table(t2, [Inches(1.2), Inches(0.7), Inches(0.7), Inches(0.7), Inches(0.7), Inches(0.7), Inches(0.7), Inches(0.7), Inches(0.7)], headers2, data2)

add_p("")

# Embed Fig 1: ROC & PR Curves
roc_img_path = os.path.join(results_dir, "model_roc_pr_curves.png")
if os.path.exists(roc_img_path):
    doc.add_picture(roc_img_path, width=Inches(6.2))
    p_fig = doc.add_paragraph()
    p_fig.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_fig = p_fig.add_run("Fig. 1. Out-of-time ROC curves (left) and Precision-Recall curves (right) across Random Forest, XGBoost, and CatBoost.")
    r_fig.font.name = "Times New Roman"
    r_fig.font.size = Pt(8.5)
    r_fig.font.italic = True

# Table 3: Confusion Matrices
p_tbl3 = doc.add_paragraph()
p_tbl3.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p_tbl3.add_run("TABLE III. CONFUSION MATRIX DISTRIBUTION ON OUT-OF-TIME TEST SET")
r.font.name = "Times New Roman"
r.font.size = Pt(9)
r.font.bold = True

t3 = doc.add_table(rows=1, cols=6)
headers3 = ["Model", "True Negatives (TN)", "False Positives (FP)", "False Negatives (FN)", "True Positives (TP)", "Specificity"]
data3 = [
    ["Random Forest", "20,706", "2,073", "1,082", "1,139", "90.90%"],
    ["XGBoost", "21,649", "1,130", "1,380", "841", "95.04%"],
    ["CatBoost", "21,651", "1,128", "1,406", "815", "95.05%"]
]
format_table(t3, [Inches(1.5), Inches(1.0), Inches(1.0), Inches(1.0), Inches(1.0), Inches(0.9)], headers3, data3)

add_p("")
add_heading_2("B. Global Feature Importance and Attribution Divergence")
add_p(
    "Table IV displays the top ten features ranked by global mean absolute SHAP value across models. "
    "All three models unanimously identify last_is_auto_renew (auto-renewal flag of latest transaction) as the primary churn determinant. "
    "Subscribers who disable auto-renewal experience massive positive churn attribution. "
    "However, marked divergence emerges among secondary features. Random Forest distributes attribution across payment method categories "
    "(payment_method_id_41, payment_method_id_38) and aggregated financial metrics (tx_mean_paid, tx_mean_list_price). "
    "In contrast, XGBoost and CatBoost attribute substantial weight to temporal recency and expiration proximity "
    "(tx_days_since_last, tx_days_until_expiry) as well as behavioral listening patterns (log_skip_ratio)."
)

# Table 4: Top Features
p_tbl4 = doc.add_paragraph()
p_tbl4.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p_tbl4.add_run("TABLE IV. TOP 10 CHURN DRIVERS RANKED BY GLOBAL MEAN |SHAP| ATTRIBUTION")
r.font.name = "Times New Roman"
r.font.size = Pt(9)
r.font.bold = True

t4 = doc.add_table(rows=1, cols=4)
headers4 = ["Rank", "Random Forest (Mean |SHAP|)", "XGBoost (Mean |SHAP|)", "CatBoost (Mean |SHAP|)"]
data4 = [
    ["1", "last_is_auto_renew (0.0476)", "last_is_auto_renew (0.0978)", "last_is_auto_renew (0.0909)"],
    ["2", "tx_auto_renew_rate (0.0400)", "payment_method_id_Unknown (0.0703)", "payment_method_id_Unknown (0.0591)"],
    ["3", "payment_method_id_Unknown (0.0378)", "tx_days_since_last (0.0470)", "tx_days_since_last (0.0493)"],
    ["4", "registered_via_7.0 (0.0287)", "registered_via_7.0 (0.0459)", "tx_days_until_expiry (0.0419)"],
    ["5", "payment_method_id_41.0 (0.0227)", "tx_days_until_expiry (0.0458)", "registered_via_7.0 (0.0417)"],
    ["6", "tx_days_since_last (0.0180)", "last_actual_amount_paid (0.0267)", "tx_auto_renew_rate (0.0396)"],
    ["7", "tx_mean_list_price (0.0172)", "tx_auto_renew_rate (0.0257)", "log_days_since_last (0.0202)"],
    ["8", "tx_mean_paid (0.0169)", "log_skip_ratio (0.0213)", "tx_total_paid (0.0188)"],
    ["9", "payment_method_id_38.0 (0.0150)", "tenure_days (0.0200)", "bd (Age) (0.0183)"],
    ["10", "tx_count (0.0139)", "log_total_songs (0.0194)", "log_skip_ratio (0.0161)"]
]
format_table(t4, [Inches(0.6), Inches(2.0), Inches(2.0), Inches(2.0)], headers4, data4)

add_p("")

# Embed Fig 2: Global SHAP Importance Comparison
shap_bar_path = os.path.join(results_dir, "global_shap_importance_comparison.png")
if os.path.exists(shap_bar_path):
    doc.add_picture(shap_bar_path, width=Inches(6.2))
    p_fig2 = doc.add_paragraph()
    p_fig2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_fig2 = p_fig2.add_run("Fig. 2. Global feature importance comparison based on mean absolute SHAP values across models.")
    r_fig2.font.name = "Times New Roman"
    r_fig2.font.size = Pt(8.5)
    r_fig2.font.italic = True

add_heading_2("C. Global Explanation Stability Metrics")
add_p(
    "Table V reports pairwise global explanation stability measures. "
    "A stark dichotomy is evident: XGBoost and CatBoost demonstrate near-perfect concordance, yielding a Spearman rank correlation rho = 0.9601 "
    "and a Top-5 Jaccard similarity of 1.0000 (identifying the exact same 5 most critical churn features: last_is_auto_renew, payment_method_id_Unknown, "
    "tx_days_since_last, registered_via_7.0, and tx_days_until_expiry). "
    "In contrast, Random Forest exhibits marked divergence when compared against the gradient-boosted models, achieving Top-5 Jaccard similarities "
    "of only 0.4286 (sharing only 3 of 5 features) and Top-10 Jaccard similarities of 0.3333 (sharing only 5 of 10 features). "
    "Nevertheless, because macro-level feature rankings preserve broad monotonic consistency across the full 88-dimensional space, "
    "overall Spearman rank correlations remain above 0.92."
)

# Table 5: Global Stability
p_tbl5 = doc.add_paragraph()
p_tbl5.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p_tbl5.add_run("TABLE V. GLOBAL EXPLANATION STABILITY METRICS ACROSS MODEL PAIRS")
r.font.name = "Times New Roman"
r.font.size = Pt(9)
r.font.bold = True

t5 = doc.add_table(rows=1, cols=8)
headers5 = ["Model Pair", "Spearman (rho)", "Top-5 Jaccard", "Top-5 Overlap", "Top-10 Jaccard", "Top-10 Overlap", "Top-15 Jaccard", "Top-15 Overlap"]
data5 = [
    ["XGBoost vs. CatBoost", "0.9601", "1.0000", "5 / 5", "0.5385", "7 / 10", "0.7647", "13 / 15"],
    ["Random Forest vs. CatBoost", "0.9327", "0.4286", "3 / 5", "0.3333", "5 / 10", "0.5789", "11 / 15"],
    ["Random Forest vs. XGBoost", "0.9282", "0.4286", "3 / 5", "0.3333", "5 / 10", "0.4286", "9 / 15"]
]
format_table(t5, [Inches(1.6), Inches(0.8), Inches(0.8), Inches(0.7), Inches(0.8), Inches(0.7), Inches(0.8), Inches(0.7)], headers5, data5)

add_p("")

# Embed Fig 3: Heatmaps
heat_path = os.path.join(results_dir, "shap_consistency_matrices.png")
if os.path.exists(heat_path):
    doc.add_picture(heat_path, width=Inches(6.2))
    p_fig3 = doc.add_paragraph()
    p_fig3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_fig3 = p_fig3.add_run("Fig. 3. Global explanation consistency heatmaps: Spearman rank correlation (left) and Top-10 Jaccard similarity (right).")
    r_fig3.font.name = "Times New Roman"
    r_fig3.font.size = Pt(8.5)
    r_fig3.font.italic = True

add_heading_2("D. Local Per-Customer Explanation Stability Across Stratified Subgroups")
add_p(
    "Table VI summarizes per-customer explanation consistency across the stratified 100-customer test cohort. "
    "At the granular customer level, XGBoost and CatBoost maintain exceptional alignment, achieving a mean attribution vector correlation r = 0.9417, "
    "a contribution sign agreement of 83.56%, and an average Top-5 feature overlap of 3.61 out of 5 features (Jaccard = 0.5873). "
    "Random Forest displays lower local concordance, averaging r = 0.7913 against XGBoost and r = 0.8099 against CatBoost."
)
add_p(
    "A critical empirical discovery emerges when analyzing the Model Disagreement subgroup (n = 20 customers where models produced conflicting predictions). "
    "One might hypothesize that prediction disagreement stems from chaotic, inverted feature attributions. "
    "Remarkably, the empirical data refutes this: for Model Disagreement cases, the vector correlation between XGBoost and CatBoost actually rises "
    "to r = 0.9704, and sign agreement reaches 85.23%. "
    "This indicates that the models agree almost perfectly on the structural direction of customer risk; the divergence in binary prediction is driven "
    "solely by subtle margin shifts around classification thresholds rather than conflicting behavioral interpretations."
)

# Table 6: Subgroup Stability
p_tbl6 = doc.add_paragraph()
p_tbl6.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p_tbl6.add_run("TABLE VI. LOCAL PER-CUSTOMER EXPLANATION STABILITY ACROSS STRATIFIED SUBGROUPS (N = 100)")
r.font.name = "Times New Roman"
r.font.size = Pt(9)
r.font.bold = True

t6 = doc.add_table(rows=1, cols=7)
headers6 = ["Customer Subgroup", "Sample Size (n)", "RF vs. XGB (r)", "RF vs. XGB Sign Agree", "XGB vs. CAT (r)", "XGB vs. CAT Sign Agree", "XGB vs. CAT Top-5 Overlap"]
data6 = [
    ["Overall Cohort", "100", "0.7913", "83.53%", "0.9417", "83.56%", "3.61 / 5"],
    ["Full Model Agreement", "80", "0.7752", "82.90%", "0.9345", "83.15%", "3.59 / 5"],
    ["Model Disagreement", "20", "0.8559", "86.04%", "0.9704", "85.23%", "3.70 / 5"],
    ["Actual Churners", "45", "0.7981", "84.60%", "0.9375", "84.22%", "3.73 / 5"],
    ["Actual Non-Churners", "55", "0.7858", "82.66%", "0.9450", "83.03%", "3.51 / 5"]
]
format_table(t6, [Inches(1.6), Inches(0.8), Inches(0.8), Inches(0.9), Inches(0.8), Inches(0.9), Inches(0.9)], headers6, data6)

add_p("")

# SECTION VII: RETENTION RECOMMENDATION CONCORDANCE
add_heading_1("VII. ACTIONABLE RETENTION CONCORDANCE ANALYSIS")
add_p(
    "To quantify how explanation stability impacts real-world retention interventions, Table VII reports the operational concordance "
    "of rule-based recommendations derived independently from each model's top positive churn driver. "
    "Overall, 74.0% of evaluated subscribers receive the identical retention action regardless of which model is deployed. "
    "Pairwise policy concordance between XGBoost and CatBoost reaches 94.0%, while Random Forest achieves 76.0% concordance with both gradient boosters."
)
add_p(
    "Crucially, explanation divergence directly alters the prescribed commercial strategy: "
    "Random Forest attributes churn predominantly to payment amounts and pricing plans, directing 38.0% of subscribers to plan_or_price_communication "
    "(such as fee discounts or plan downgrades). "
    "In contrast, XGBoost and CatBoost direct 55.0% and 57.0% of subscribers to renewal_support (proactive renewal reminders and payment retry assistance), "
    "recommending price communication to only 27.0%–28.0% of users. "
    "If an enterprise relied uncritically on Random Forest explanations, it would unnecessarily sacrifice subscription revenue through unwarranted price discounts, "
    "whereas gradient-boosted models correctly recommend administrative renewal support."
)

# Table 7: Retention Concordance
p_tbl7 = doc.add_paragraph()
p_tbl7.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p_tbl7.add_run("TABLE VII. OPERATIONAL RETENTION ACTION DISTRIBUTION AND CONCORDANCE SUMMARY")
r.font.name = "Times New Roman"
r.font.size = Pt(9)
r.font.bold = True

t7 = doc.add_table(rows=1, cols=6)
headers7 = ["Retention Action", "Operational Justification", "Random Forest", "XGBoost", "CatBoost", "Three-Model Concordance"]
data7 = [
    ["renewal_support", "Auto-renewal lapse or pending expiration", "36.0%", "55.0%", "57.0%", "Concordant across models: 74.0%"],
    ["plan_or_price_communication", "Price friction, plan duration, amount paid", "38.0%", "27.0%", "28.0%", "XGB vs. CAT pairwise: 94.0%"],
    ["general_review", "Demographic, tenure, or account channels", "18.0%", "16.0%", "14.0%", "RF vs. XGB pairwise: 76.0%"],
    ["engagement_campaign", "Listening inactivity, high skip ratio", "8.0%", "2.0%", "1.0%", "RF vs. CAT pairwise: 76.0%"]
]
format_table(t7, [Inches(1.5), Inches(1.8), Inches(0.7), Inches(0.7), Inches(0.7), Inches(1.3)], headers7, data7)

add_p("")

# Embed Fig 4: Retention Concordance
ret_path = os.path.join(results_dir, "retention_recommendation_concordance.png")
if os.path.exists(ret_path):
    doc.add_picture(ret_path, width=Inches(6.2))
    p_fig4 = doc.add_paragraph()
    p_fig4.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_fig4 = p_fig4.add_run("Fig. 4. Operational retention recommendation concordance: action distribution comparison (left) and pairwise policy agreement (right).")
    r_fig4.font.name = "Times New Roman"
    r_fig4.font.size = Pt(8.5)
    r_fig4.font.italic = True

# SECTION VIII: DISCUSSION
add_heading_1("VIII. DISCUSSION AND THEORETICAL IMPLICATIONS")
add_heading_2("A. The Rashomon Effect in Explainability")
add_p(
    "Our empirical results provide a concrete demonstration of Breiman's Rashomon effect [3] in Explainable AI. "
    "Random Forest, XGBoost, and CatBoost all exhibit robust, comparable predictive accuracy (AUC ~ 0.78–0.80) and agree on 93.58% of customer predictions. "
    "Yet, internally, Random Forest partitions credit across collinear subscription and payment features, whereas gradient-boosted trees concentrate "
    "attribution on sequential transactional recency. High predictive accuracy does not ensure explanation stability."
)
add_heading_2("B. Correlated Feature Splitting and Attribution Cannibalization")
add_p(
    "A primary driver of explanation instability in tree ensembles is feature correlation [9]. "
    "In the KKBOX dataset, last_is_auto_renew, tx_auto_renew_rate, and tx_days_since_last are strongly correlated. "
    "Random Forest randomly selects feature subsets at each split, diluting attribution across all correlated proxies. "
    "In contrast, XGBoost and CatBoost greedily select the single most informative split on the primary feature during early boosting rounds, "
    "effectively cannibalizing the SHAP attribution of correlated alternates. While mathematically sound under game theory, "
    "this mechanism creates severe explanation divergence across distinct tree families."
)
add_heading_2("C. The Imperative of Causality Distinction")
add_p(
    "We emphasize that SHAP explains the internal associative mechanics of a trained mathematical function f(x); it does not establish causal "
    "mechanisms of customer behavior [8], [9]. When Tree-SHAP assigns high positive attribution to tx_days_since_last, it indicates that the model "
    "relies on this feature to increase predicted churn probability. It does not prove that contacting the user will alter their underlying intent. "
    "Enterprise XAI systems must maintain rigorous distinction between statistical attribution and causal business intervention."
)

# SECTION IX: THREATS TO VALIDITY
add_heading_1("IX. THREATS TO VALIDITY AND LIMITATIONS")
add_p("1. Single Dataset Scope: Although the KKBOX dataset comprises millions of interactions, findings reflect subscription dynamics specific to music streaming in East Asian markets in 2017.")
add_p("2. Architectural Restriction: The evaluation focuses exclusively on decision tree ensembles (Random Forest, XGBoost, CatBoost). While tree models dominate tabular benchmarks, future work should evaluate deep neural networks and tabular transformers.")
add_p("3. Sample Stratification: Per-customer SHAP stability was assessed on a 100-customer stratified cohort due to computational constraints of TreeExplainer interventional sampling. Although stratified across critical subgroups, larger sample audits are warranted.")
add_p("4. Heuristic Action Mapping: The retention action mapping rules represent transparent, heuristic domain mappings rather than policies validated through live A/B randomized controlled retention trials.")

# SECTION X: CONCLUSION
add_heading_1("X. CONCLUSION AND FUTURE WORK")
add_p(
    "This research conducted a rigorous empirical evaluation of the cross-model stability of SHAP explanations for music-streaming customer churn prediction. "
    "Using real-world data from the KKBOX challenge under strict temporal leakage controls, we demonstrated that while tree-based models achieve "
    "comparable predictive performance (ROC-AUC 0.78–0.80) and 93.58% classification consensus, their internal SHAP explanations diverge significantly across "
    "learning paradigms. Gradient-boosted models (XGBoost and CatBoost) exhibit exceptional global (rho = 0.9601, Top-5 Jaccard = 1.0000) and local (r = 0.9417) "
    "concordance, but bagging models (Random Forest) display marked attribution divergence (Top-5 Jaccard = 0.4286). "
    "Furthermore, this instability propagates into commercial operations: multi-model retention policy concordance is 74.0%, with Random Forest "
    "disproportionately prescribing fee discounts while gradient boosters prescribe administrative renewal reminders. "
    "These findings confirm that XAI explanations reflect model-specific mechanics rather than absolute churn causes, establishing that multi-model "
    "explanation stability audits are essential before deploying automated retention interventions in production enterprise systems."
)
add_p(
    "Future work will extend this framework to deep tabular architectures, incorporate causal directed acyclic graphs (DAGs) to isolate counterfactual effects, "
    "and conduct live randomized controlled retention trials to empirically validate intervention efficacy."
)

# ACKNOWLEDGMENT
add_heading_1("ACKNOWLEDGMENT")
add_p(
    "The authors express sincere gratitude to their project guides, Prof. Ajaj Khan, Dr. Margi Chhabra, and Prof. Tithirupa Tapaswini, "
    "Department of Computer Science & Engineering, Medi-Caps University, Indore, for their invaluable academic guidance, constructive feedback, "
    "and continuous encouragement throughout this research."
)

# REFERENCES
add_heading_1("REFERENCES")
refs = [
    "[1] S. M. Lundberg and S.-I. Lee, \"A Unified Approach to Interpreting Model Predictions,\" in Advances in Neural Information Processing Systems 30 (NeurIPS 2017), 2017, pp. 4765-4774.",
    "[2] S. M. Lundberg et al., \"From local explanations to global understanding with explainable AI for trees,\" Nature Machine Intelligence, vol. 2, no. 1, pp. 56-67, 2020, doi: 10.1038/s42256-019-0138-9.",
    "[3] L. Breiman, \"Statistical Modeling: The Two Cultures (with comments and a rejoinder by the author),\" Statistical Science, vol. 16, no. 3, pp. 199-231, 2001.",
    "[4] \"WSDM - KKBox's Churn Prediction Challenge,\" Kaggle, 2018. [Online]. Available: https://www.kaggle.com/c/kkbox-churn-prediction-challenge",
    "[5] B. Gregory, \"Predicting Customer Churn: Extreme Gradient Boosting with Temporal Data,\" arXiv:1802.03396, 2018.",
    "[6] U. G. Joy, K. E. Hoque, M. N. Uddin, L. Chowdhury, and S.-B. Park, \"A Big Data-Driven Hybrid Model for Enhancing Streaming Service Customer Retention Through Churn Prediction Integrated With Explainable AI,\" IEEE Access, vol. 12, pp. 69130-69150, 2024, doi: 10.1109/ACCESS.2024.3401247.",
    "[7] H. Parmaksız and Ö. Öztürk, \"Feature Selection Strategies: A Comparative Analysis of SHAP-XAI and Importance-Based Methods in Customer Churn Data,\" in Proc. International Conference on Applied Economics and Finance (ICOAEF XII), Berlin, Germany, 2024, pp. 316-342.",
    "[8] S. Krishna, T. Han, A. Gu, S. Wu, S. Jabbari, and H. Lakkaraju, \"The Disagreement Problem in Explainable Machine Learning: A Practitioner's Perspective,\" Transactions on Machine Learning Research, 2024.",
    "[9] I. E. Kumar, S. Venkatasubramanian, C. Scheidegger, and S. Friedler, \"Problems with Shapley-value-based explanations as feature importance measures,\" in Proc. 37th International Conference on Machine Learning (ICML 2020), vol. 119, 2020, pp. 5491-5500.",
    "[10] L. Breiman, \"Random Forests,\" Machine Learning, vol. 45, no. 1, pp. 5-32, 2001.",
    "[11] T. Chen and C. Guestrin, \"XGBoost: A Scalable Tree Boosting System,\" in Proc. 22nd ACM SIGKDD Int. Conf. Knowledge Discovery and Data Mining, 2016, pp. 785-794.",
    "[12] L. Prokhorenkova, G. Gusev, A. Vorobev, A. V. Dorogush, and A. Gulin, \"CatBoost: unbiased boosting with categorical features,\" in Advances in Neural Information Processing Systems 31 (NeurIPS 2018), 2018, pp. 6638-6648.",
    "[13] K. Peng, Y. Peng, and W. Li, \"Research on customer churn prediction and model interpretability analysis,\" PLOS ONE, vol. 18, no. 7, p. e0289724, 2023, doi: 10.1371/journal.pone.0289724.",
    "[14] S.-V. Oprea and A. Bâra, \"Customer-Centric Decision-Making with XAI and Counterfactual Explanations for Churn Mitigation,\" Journal of Theoretical and Applied Electronic Commerce Research, vol. 20, no. 2, pp. 129-152, 2025, doi: 10.3390/jtaer200200129."
]

for r_text in refs:
    p_ref = doc.add_paragraph()
    p_ref.paragraph_format.left_indent = Inches(0.25)
    p_ref.paragraph_format.first_line_indent = Inches(-0.25)
    p_ref.paragraph_format.space_after = Pt(3)
    p_ref.paragraph_format.line_spacing = 1.0
    run_ref = p_ref.add_run(r_text)
    run_ref.font.name = "Times New Roman"
    run_ref.font.size = Pt(8.5)

docx_path = os.path.join(paper_dir, "IEEE_Research_Paper_SHAP_Stability.docx")
doc.save(docx_path)
print(f"Successfully generated DOCX paper at: {docx_path}")

# -------------------------------------------------------------
# 3. GENERATE FULL IEEE LaTeX DOCUMENT (.TEX)
# -------------------------------------------------------------
latex_content = r"""\documentclass[conference]{IEEEtran}
\IEEEoverridecommandlockouts
\usepackage{cite}
\usepackage{amsmath,amssymb,amsfonts}
\usepackage{algorithmic}
\usepackage{graphicx}
\usepackage{textcomp}
\usepackage{xcolor}
\usepackage{booktabs}
\usepackage{url}
\usepackage{multirow}

\def\BibTeX{{\rm B\kern-.05em{\sc i\kern-.025em b}\kern-.08em
    T\kern-.1667em\lower.7ex\hbox{E}\kern-.125emX}}

\begin{document}

\title{Evaluating the Stability of SHAP Explanations Across Machine Learning Models for Music-Streaming Customer Churn Prediction}

\author{
    \IEEEauthorblockN{Bhumi Wadhwani\IEEEauthorrefmark{1}, Ayushi Ralhan\IEEEauthorrefmark{2}}
    \IEEEauthorblockA{Department of Computer Science \& Engineering, Faculty of Engineering\\
    Medi-Caps University, Indore, Madhya Pradesh, India\\
    Email: \IEEEauthorrefmark{1}EN23CS301265, \IEEEauthorrefmark{2}EN23CS301251}
    \and
    \IEEEauthorblockN{Ajaj Khan, Margi Chhabra, Tithirupa Tapaswini}
    \IEEEauthorblockA{Department of Computer Science \& Engineering\\
    Medi-Caps University, Indore, Madhya Pradesh, India}
}

\maketitle

\begin{abstract}
Customer churn prediction is vital for subscriber retention in the digital streaming economy. While Explainable Artificial Intelligence (XAI) frameworks, especially SHAP (SHapley Additive exPlanations), are extensively deployed to interpret complex ensemble classifiers, standard practice routinely assumes that an explanation extracted from a single accurate model represents an algorithm-agnostic ground truth. However, distinct model architectures can achieve comparable classification performance while relying on fundamentally different internal decision mechanisms (the Rashomon effect). This paper presents a rigorous empirical investigation into the cross-model stability of Tree-SHAP explanations using the large-scale Kaggle WSDM KKBOX Churn Prediction Challenge dataset. To ensure empirical validity, we institute strict temporal cutoff controls ($T_{\text{early}} = \text{2017-01-31}$ and $T_{\text{late}} = \text{2017-02-28}$) with a 60-day historical lookback window, entirely eliminating look-ahead target leakage. We train and tune three distinct tree ensembles---Random Forest, XGBoost, and CatBoost---incorporating validation-based F1 threshold optimization. On the strictly isolated out-of-time test cohort ($N = 25,000$), the models achieve robust predictive performance (ROC-AUC: 0.7784--0.7984; PR-AUC: 0.3217--0.3587; Accuracy: 87.38\%--89.96\%) with a high three-model prediction consensus rate of 93.58\%. We evaluate explanation stability at both global cohort and localized per-customer levels. Globally, gradient-boosted trees exhibit high concordance (XGBoost vs. CatBoost: Spearman rank correlation $\rho = 0.9601$; Top-5 Jaccard similarity = 1.0000 with 5/5 identical features), whereas bagging-based Random Forest demonstrates substantial attribution divergence (Top-5 Jaccard = 0.4286 with only 3/5 overlap). Locally across a 100-customer stratified cohort, XGBoost and CatBoost maintain high per-customer SHAP vector correlation ($r = 0.9417$) and sign agreement (83.56\%), while Random Forest exhibits weaker concordance ($r = 0.7913$). Notably, in cases of model prediction disagreement, directional vector correlation remains remarkably strong ($r = 0.9704$ for XGBoost vs. CatBoost), indicating that threshold boundary shifts rather than inverted feature physics drive prediction differences. Finally, we map SHAP churn attributions to four actionable retention policies (renewal support, plan/price communication, engagement campaigns, and general review). While overall multi-model policy concordance is 74.0\% (94.0\% between XGBoost and CatBoost), Random Forest disproportionately prescribes pricing adjustments (38.0\%) compared to gradient boosters (27.0\%--28.0\%), which favor expiration support (55.0\%--57.0\%). These findings confirm that Tree-SHAP explanations reflect model-internal associative mechanisms rather than causal customer churn drivers, underscoring the necessity of multi-model explanation audits before deploying operational XAI retention interventions.
\end{abstract}

\begin{IEEEkeywords}
Customer churn prediction, Explainable AI (XAI), SHapley Additive exPlanations (SHAP), TreeExplainer, explanation stability, Rashomon effect, retention decision concordance, KKBOX dataset, temporal data leakage.
\end{IEEEkeywords}

\section{Introduction}
Customer churn---the rate at which subscribers discontinue paid services---represents a primary determinant of long-term commercial viability in subscription businesses~\cite{lundberg2017unified}. In streaming music services such as Spotify, Apple Music, and KKBOX, subscriber acquisition costs substantially exceed the capital required to retain existing subscribers. Consequently, deploying predictive machine learning (ML) models to identify churn risks before service lapse is standard industrial practice~\cite{gregory2018wsdm, joy2024bigdata}.

While predictive accuracy is necessary, modern operations require transparent, actionable interpretability. Enterprise retention teams and regulatory bodies demand robust justifications for automated interventions~\cite{krishna2024disagreement}. To bridge this gap, Explainable Artificial Intelligence (XAI) frameworks have gained prominence. In particular, SHAP (SHapley Additive exPlanations)~\cite{lundberg2017unified}, grounded in cooperative game theory, has become the de facto standard, particularly with the TreeExplainer algorithm~\cite{lundberg2020nature}.

In standard industrial workflows, practitioners train an ensemble model, verify validation accuracy, compute SHAP attributions, and interpret top-ranking features as commercial churn drivers. This paradigm assumes that explanations derived from an accurate model represent algorithm-agnostic ground truth~\cite{krishna2024disagreement}. However, Breiman's Rashomon effect~\cite{breiman2001two} demonstrates that distinct models can achieve near-identical predictive accuracy while relying on conflicting combinations of internal features. If different algorithms explain the churn risk of the same subscriber using conflicting attributions, which explanation should guide commercial retention budgets?

This research addresses this vulnerability through an empirical, multi-tiered stability evaluation system. We evaluate whether SHAP explanations are stable across model families, subscriber subgroups, and operational decision mappings. Specifically, our paper delivers five core contributions:
\begin{enumerate}
    \item \textbf{Strict Temporal Leakage Elimination:} Formulating a leakage-safe temporal pipeline on the KKBOX dataset~\cite{kkbox2018challenge} with non-overlapping cutoffs ($T_{\text{early}} = \text{2017-01-31}$, $T_{\text{late}} = \text{2017-02-28}$) and a 60-day lookback window across 25,000 customers.
    \item \textbf{Out-of-Time Ensemble Benchmarking:} Training and evaluating Random Forest~\cite{breiman2001rf}, XGBoost~\cite{chen2016xgboost}, and CatBoost~\cite{prokhorenkova2018catboost} under validation-based F1 threshold optimization.
    \item \textbf{Global Explanation Stability Auditing:} Quantifying macro concordance via Spearman rank correlation ($\rho$) and Top-$K$ Jaccard similarities ($K \in \{5, 10, 15\}$).
    \item \textbf{Local Per-Customer Consistency:} Evaluating per-customer attribution vector correlations and sign agreements across stratified behavioral subgroups.
    \item \textbf{Operational Retention Concordance:} Establishing a rule-based retention engine translating attributions into commercial policies to evaluate downstream business impacts.
\end{enumerate}

\section{Related Work}
\subsection{Churn Prediction in Streaming Platforms}
Customer churn modeling has evolved from statistical survival analysis to gradient-boosted ensembles and deep learning. In the WSDM KKBOX Challenge~\cite{kkbox2018challenge}, Gregory~\cite{gregory2018wsdm} secured first place using XGBoost, emphasizing that temporal feature engineering over transaction and listening logs is decisive. Joy et al.~\cite{joy2024bigdata} proposed a hybrid deep learning and ensemble framework on streaming data with post-hoc XAI. Peng et al.~\cite{peng2023research} investigated interpretability in customer attrition, while Oprea and B\^ara~\cite{oprea2025customer} explored counterfactual XAI explanations for churn mitigation.

\subsection{Game-Theoretic Interpretability and Tree-SHAP}
Lundberg and Lee~\cite{lundberg2017unified} proposed SHAP as a unified framework satisfying Local Accuracy, Missingness, and Consistency. Lundberg et al.~\cite{lundberg2020nature} developed TreeExplainer, reducing exact Shapley complexity from exponential to polynomial time $O(TLD^2)$, enabling widespread industrial adoption~\cite{parmaksiz2024feature}.

\subsection{The Disagreement Problem in XAI}
Krishna et al.~\cite{krishna2024disagreement} formalized the disagreement problem, proving that different explanation algorithms routinely disagree on the same prediction. Kumar et al.~\cite{kumar2020problems} highlighted mathematical issues when applying Shapley values to correlated features. However, prior work focused on comparing different explainers on a single model. Our work audits the stability of Tree-SHAP across different ensemble architectures under strict temporal leakage controls.

\section{Problem Formulation}
Let $U$ denote subscription customers. For customer $u \in U$ and cutoff $T_{\text{cutoff}}$, historical interactions are observed in $[T_{\text{cutoff}} - W, T_{\text{cutoff}}]$ with $W = 60$ days. The target $Y_u \in \{0, 1\}$ represents churn status within a 30-day grace period. The classifier $f_m: \mathbb{R}^M \rightarrow [0, 1]$ maps feature vector $x_u$ to predicted churn probability $p_u = f_m(x_u)$.

\subsection{Shapley Values and Local Additivity}
The contribution $\phi_j(x)$ of feature $j$ over expectation $\mathbb{E}[f(x)]$ is defined as:
\begin{equation}
\phi_j(x) = \sum_{S \subseteq F \setminus \{j\}} \frac{|S|!(|F| - |S| - 1)!}{|F|!} [f_x(S \cup \{j\}) - f_x(S)]
\end{equation}
Tree-SHAP guarantees local additivity: $f(x) = \phi_0 + \sum_{j=1}^M \phi_j(x)$, where $\phi_0 = \mathbb{E}[f(x)]$. Global importance $I_j$ is the mean absolute SHAP value:
\begin{equation}
I_j = \frac{1}{N} \sum_{i=1}^N |\phi_{i,j}|
\end{equation}

\subsection{Stability Metrics}
\textbf{Top-$K$ Jaccard Similarity:} For top-$K$ feature sets $S_A^K$ and $S_B^K$:
\begin{equation}
J(S_A^K, S_B^K) = \frac{|S_A^K \cap S_B^K|}{|S_A^K \cup S_B^K|} \in [0, 1]
\end{equation}

\textbf{Spearman Rank Correlation ($\rho$):} Between complete feature rankings $R_A$ and $R_B$:
\begin{equation}
\rho = 1 - \frac{6 \sum_{j=1}^M d_j^2}{M(M^2 - 1)}
\end{equation}

\textbf{Local Vector Correlation and Sign Agreement:} Pearson correlation $r_u = \text{corr}(\phi_u^{(A)}, \phi_u^{(B)})$ and sign agreement:
\begin{equation}
A_{\text{sign}}(u) = \frac{1}{M} \sum_{j=1}^M \mathbb{I}(\text{sgn}(\phi_{u,j}^{(A)}) = \text{sgn}(\phi_{u,j}^{(B)}))
\end{equation}

\section{KKBOX Dataset and Leakage Prevention}
The evaluation utilizes the Kaggle WSDM KKBOX Churn Prediction Challenge dataset~\cite{kkbox2018challenge}, comprising five relational tables across 2.8 million users, 21.5 million transactions, and 400 million daily listening logs.

\begin{table}[htbp]
\caption{Temporal Dataset Cohort Partitioning and Coverage Audit}
\centering
\begin{tabular}{lcccccc}
\toprule
\textbf{Cohort Partition} & \textbf{Cutoff Date} & \textbf{Customers} & \textbf{Churn Rate} & \textbf{Tx Cov.} & \textbf{Log Cov.} & \textbf{Demog Cov.} \\
\midrule
Development Cohort & 2017-01-31 & 24,388 & 6.48\% & 88.62\% & 51.23\% & 88.59\% \\
Out-of-Time Test & 2017-02-28 & 25,000 & 8.88\% & 89.24\% & 50.62\% & 88.82\% \\
\bottomrule
\end{tabular}
\label{tab:cohort}
\end{table}

To prevent target leakage, records occurring after $T_{\text{cutoff}}$ are strictly masked. We extract 88 engineered features: (1) Subscription dynamics (auto-renew rate, transaction frequency, spend, days to expiry); (2) Listening engagement (active days, total playback duration, skip and completion ratios); and (3) Demographics (age cleaned to $[10, 100]$, tenure, one-hot encoded cities and payment methods). Imputation statistics are computed strictly on the training split.

\section{Experimental Methodology}
We examine three diverse tree ensemble architectures with class-weighting to counter 1:10 imbalance:
\begin{itemize}
    \item \textbf{Random Forest:} 100 trees, max depth 10, min samples leaf 5, class weight `balanced\_subsample'.
    \item \textbf{XGBoost:} 200 estimators, max depth 4, learning rate 0.05, subsample 0.8, colsample 0.8, scale\_pos\_weight 10.5.
    \item \textbf{CatBoost:} 250 iterations, depth 5, learning rate 0.05, auto\_class\_weights `Balanced'.
\end{itemize}

Optimal F1 classification thresholds are identified on validation data ($t^* = 0.56$ for RF, $0.77$ for XGBoost, $0.78$ for CatBoost) and evaluated on the isolated out-of-time test cohort ($N = 25,000$). For localized analysis, a stratified cohort of $N = 100$ users is audited across agreement, disagreement, churner, and non-churner subgroups.

Dominant positive churn drivers are mapped to four operational retention policies:
\begin{itemize}
    \item \textbf{renewal\_support:} Auto-renewal lapse, expiration proximity.
    \item \textbf{plan\_or\_price\_communication:} Price friction, payment channel issues.
    \item \textbf{engagement\_campaign:} Declining listening, high skip ratio.
    \item \textbf{general\_review:} Demographic, tenure, or account channels.
\end{itemize}

\section{Experimental Results}
\subsection{Predictive Classification Performance}
Table~\ref{tab:metrics} details out-of-time test set performance ($N = 25,000$). XGBoost achieves the highest accuracy (89.96\%), precision (0.4267), and ROC-AUC (0.7984). CatBoost yields comparable results (accuracy 89.86\%, ROC-AUC 0.7974). Random Forest provides higher recall (0.5128) and F1-score (0.4193). All three models exhibit a three-way prediction consensus rate of 93.58\%.

\begin{table}[htbp]
\caption{Out-of-Time Test Set Predictive Performance ($N = 25,000$)}
\centering
\begin{tabular}{lcccccccc}
\toprule
\textbf{Model} & \textbf{Acc.} & \textbf{Prec.} & \textbf{Rec.} & \textbf{F1} & \textbf{ROC} & \textbf{PR} & \textbf{Loss} & \textbf{Thresh.} \\
\midrule
Random Forest & 87.38\% & 0.3546 & 0.5128 & 0.4193 & 0.7784 & 0.3217 & 0.4334 & 0.56 \\
XGBoost       & 89.96\% & 0.4267 & 0.3787 & 0.4012 & 0.7984 & 0.3587 & 0.4481 & 0.77 \\
CatBoost      & 89.86\% & 0.4195 & 0.3670 & 0.3915 & 0.7974 & 0.3586 & 0.4656 & 0.78 \\
\bottomrule
\end{tabular}
\label{tab:metrics}
\end{table}

\begin{table}[htbp]
\caption{Confusion Matrix Distribution on Out-of-Time Test Set}
\centering
\begin{tabular}{lccccc}
\toprule
\textbf{Model} & \textbf{TN} & \textbf{FP} & \textbf{FN} & \textbf{TP} & \textbf{Specificity} \\
\midrule
Random Forest & 20,706 & 2,073 & 1,082 & 1,139 & 90.90\% \\
XGBoost       & 21,649 & 1,130 & 1,380 & 841   & 95.04\% \\
CatBoost      & 21,651 & 1,128 & 1,406 & 815   & 95.05\% \\
\bottomrule
\end{tabular}
\label{tab:cm}
\end{table}

\subsection{Global Feature Importance and Explanation Stability}
Table~\ref{tab:top_features} presents the top ten features ranked by global mean absolute SHAP values. All models agree that \texttt{last\_is\_auto\_renew} is the dominant negative churn driver. However, Random Forest distributes credit across payment channels and pricing metrics, whereas XGBoost and CatBoost allocate weight to temporal recency (\texttt{tx\_days\_since\_last}) and expiration proximity (\texttt{tx\_days\_until\_expiry}).

\begin{table}[htbp]
\caption{Top 10 Churn Drivers Ranked by Global Mean |SHAP| Attribution}
\centering
\begin{tabular}{clll}
\toprule
\textbf{Rank} & \textbf{Random Forest} & \textbf{XGBoost} & \textbf{CatBoost} \\
\midrule
1 & last\_is\_auto\_renew & last\_is\_auto\_renew & last\_is\_auto\_renew \\
2 & tx\_auto\_renew\_rate & payment\_id\_Unknown & payment\_id\_Unknown \\
3 & payment\_id\_Unknown & tx\_days\_since\_last & tx\_days\_since\_last \\
4 & registered\_via\_7.0 & registered\_via\_7.0 & tx\_days\_until\_expiry \\
5 & payment\_id\_41.0 & tx\_days\_until\_expiry & registered\_via\_7.0 \\
6 & tx\_days\_since\_last & last\_amount\_paid & tx\_auto\_renew\_rate \\
7 & tx\_mean\_list\_price & tx\_auto\_renew\_rate & log\_days\_since\_last \\
8 & tx\_mean\_paid & log\_skip\_ratio & tx\_total\_paid \\
9 & payment\_id\_38.0 & tenure\_days & bd (Age) \\
10 & tx\_count & log\_total\_songs & log\_skip\_ratio \\
\bottomrule
\end{tabular}
\label{tab:top_features}
\end{table}

Table~\ref{tab:stability} displays pairwise global stability. XGBoost and CatBoost demonstrate near-perfect concordance (Spearman $\rho = 0.9601$, Top-5 Jaccard = 1.0000 with 5/5 identical features). Random Forest exhibits significant divergence (Top-5 Jaccard = 0.4286 with 3/5 overlap against both gradient boosters).

\begin{table}[htbp]
\caption{Global Explanation Stability Metrics Across Model Pairs}
\centering
\begin{tabular}{lcccccc}
\toprule
\textbf{Model Pair} & \textbf{$\rho$} & \textbf{Jacc. Top-5} & \textbf{O/L 5} & \textbf{Jacc. Top-10} & \textbf{O/L 10} & \textbf{Jacc. Top-15} \\
\midrule
XGB vs. CAT & 0.9601 & 1.0000 & 5/5 & 0.5385 & 7/10 & 0.7647 \\
RF vs. CAT  & 0.9327 & 0.4286 & 3/5 & 0.3333 & 5/10 & 0.5789 \\
RF vs. XGB  & 0.9282 & 0.4286 & 3/5 & 0.3333 & 5/10 & 0.4286 \\
\bottomrule
\end{tabular}
\label{tab:stability}
\end{table}

\subsection{Local Per-Customer Explanation Stability}
Table~\ref{tab:local} summarizes local consistency across the stratified 100-customer cohort. XGBoost and CatBoost maintain high per-customer vector correlation ($r = 0.9417$) and sign agreement ($83.56\%$). In cases of Model Disagreement ($n=20$), vector correlation rises to $r = 0.9704$, proving that prediction disagreement stems from margin shifts near classification thresholds rather than conflicting behavioral attributions.

\begin{table}[htbp]
\caption{Local Per-Customer Explanation Stability Across Subgroups ($N = 100$)}
\centering
\begin{tabular}{lccccc}
\toprule
\textbf{Subgroup} & \textbf{$n$} & \textbf{RF-XGB ($r$)} & \textbf{RF-XGB Sign} & \textbf{XGB-CAT ($r$)} & \textbf{XGB-CAT Sign} \\
\midrule
Overall Cohort       & 100 & 0.7913 & 83.53\% & 0.9417 & 83.56\% \\
Model Agreement      & 80  & 0.7752 & 82.90\% & 0.9345 & 83.15\% \\
Model Disagreement   & 20  & 0.8559 & 86.04\% & 0.9704 & 85.23\% \\
Actual Churners      & 45  & 0.7981 & 84.60\% & 0.9375 & 84.22\% \\
Actual Non-Churners  & 55  & 0.7858 & 82.66\% & 0.9450 & 83.03\% \\
\bottomrule
\end{tabular}
\label{tab:local}
\end{table}

\section{Actionable Retention Concordance}
Table~\ref{tab:retention} details operational retention concordance. Overall three-model policy concordance is 74.0\% (94.0\% between XGBoost and CatBoost). Random Forest prescribes pricing interventions for 38.0\% of users, whereas gradient boosters allocate 55.0\%--57.0\% of subscribers to renewal support and only 27.0\%--28.0\% to pricing actions. Uncritical reliance on Random Forest would unnecessarily sacrifice revenue via unwarranted price discounts.

\begin{table}[htbp]
\caption{Operational Retention Action Distribution and Concordance}
\centering
\begin{tabular}{lcccc}
\toprule
\textbf{Retention Action} & \textbf{Random Forest} & \textbf{XGBoost} & \textbf{CatBoost} & \textbf{Concordance} \\
\midrule
renewal\_support          & 36.0\% & 55.0\% & 57.0\% & \multirow{4}{*}{\shortstack{All 3 Models: 74\%\\XGB vs CAT: 94\%\\RF vs XGB: 76\%}} \\
plan\_or\_price\_comm.    & 38.0\% & 27.0\% & 28.0\% & \\
general\_review           & 18.0\% & 16.0\% & 14.0\% & \\
engagement\_campaign      & 8.0\%  & 2.0\%  & 1.0\%  & \\
\bottomrule
\end{tabular}
\label{tab:retention}
\end{table}

\section{Discussion and Limitations}
\subsection{The Rashomon Effect and Correlated Feature Splitting}
Our findings empirically demonstrate Breiman's Rashomon effect~\cite{breiman2001two} in XAI. Random Forest splits credit among collinear features due to random feature subsampling, while gradient boosters greedily assign credit to primary features during early boosting stages. Thus, high predictive accuracy does not imply explanation stability. Furthermore, SHAP attributions reflect internal model mechanics rather than causal customer behavior~\cite{kumar2020problems}.

\subsection{Limitations}
This study is bounded by: (1) evaluation on a single commercial dataset (KKBOX 2017); (2) focus on tree ensembles; (3) 100-customer stratified cohort for localized TreeExplainer sampling; and (4) heuristic rather than randomized trial-validated retention rules.

\section{Conclusion}
This study evaluated the stability of SHAP explanations across machine learning models for music-streaming churn prediction. Under strict temporal leakage controls, while tree ensembles achieve comparable predictive accuracy (ROC-AUC $\approx 0.80$) and 93.58\% consensus, their SHAP explanations diverge markedly across model families. Gradient boosters maintain high stability ($\rho = 0.9601$, Top-5 Jaccard = 1.0000), while Random Forest diverges substantially (Top-5 Jaccard = 0.4286). This divergence alters downstream retention policies: three-model concordance is 74.0\%, with Random Forest favoring price discounts and gradient boosters favoring renewal reminders. Multi-model explanation audits are essential before operationalizing XAI retention systems.

\section*{Acknowledgment}
The authors thank their project guides, Prof. Ajaj Khan, Dr. Margi Chhabra, and Prof. Tithirupa Tapaswini, Department of Computer Science \& Engineering, Medi-Caps University, Indore, for their guidance and support.

\bibliographystyle{IEEEtran}
\bibliography{references}

\end{document}
"""

with open(os.path.join(paper_dir, "IEEE_Research_Paper_SHAP_Stability.tex"), "w", encoding="utf-8") as f:
    f.write(latex_content)
print("Saved IEEE_Research_Paper_SHAP_Stability.tex")

print("\nAll paper files successfully created in:", paper_dir)
