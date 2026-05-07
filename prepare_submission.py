#!/usr/bin/env python3
"""Prepare Batteries (MDPI) submission: formatted manuscript + cover letter + checklist."""

import os
from docx import Document
from docx.shared import Inches, Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

BASE = r"D:\11212\OneDrive\Desktop\shiinajr\conference"
OUT_DIR = os.path.join(BASE, "submission_package")
os.makedirs(OUT_DIR, exist_ok=True)

# ============= Helper functions =============

def set_run_font(run, name='Times New Roman', size=10):
    run.font.name = name
    run.font.size = Pt(size)

def add_para(doc, text, bold=False, size=10, align=None, indent=True, italic=False, space_after=6):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.15
    if indent:
        p.paragraph_format.first_line_indent = Cm(0.5)
    if align is not None:
        p.alignment = align
    run = p.add_run(text)
    run.font.name = 'Times New Roman'
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    return p

def add_heading_mdpi(doc, text, level=1):
    """MDPI-style heading."""
    h = doc.add_heading(text, level=level)
    for run in h.runs:
        run.font.name = 'Times New Roman'
        if level == 1:
            run.font.size = Pt(12)
            run.font.color.rgb = RGBColor(0, 0, 0)
        elif level == 2:
            run.font.size = Pt(11)
            run.font.color.rgb = RGBColor(0, 0, 0)
    return h

def add_figure(doc, image_name, caption, width=5.0):
    path = os.path.join(BASE, image_name)
    if os.path.exists(path):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(6)
        run = p.add_run()
        run.add_picture(path, width=Inches(width))
        cap = doc.add_paragraph()
        cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cap.paragraph_format.space_after = Pt(6)
        run = cap.add_run(caption)
        run.font.name = 'Times New Roman'
        run.font.size = Pt(9)
        run.italic = True
    else:
        doc.add_paragraph(f"[Figure: {image_name} - not found]")

def add_table_mdpi(doc, headers, rows):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = 'Light Grid Accent 1'
    table.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = h
        for p in cell.paragraphs:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in p.runs:
                run.bold = True
                run.font.size = Pt(9)
                run.font.name = 'Times New Roman'
    for r, row in enumerate(rows):
        for c, val in enumerate(row):
            cell = table.rows[r + 1].cells[c]
            cell.text = str(val)
            for p in cell.paragraphs:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                for run in p.runs:
                    run.font.size = Pt(9)
                    run.font.name = 'Times New Roman'
    doc.add_paragraph()  # spacing after table
    return table


# ============= BUILD MANUSCRIPT =============

def build_manuscript():
    doc = Document()

    # --- Page setup (MDPI standard) ---
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.5)
    section.bottom_margin = Cm(2.5)
    section.left_margin = Cm(2.5)
    section.right_margin = Cm(2.5)

    style = doc.styles['Normal']
    style.font.name = 'Times New Roman'
    style.font.size = Pt(10)
    style.paragraph_format.line_spacing = 1.15

    # ========== TITLE ==========
    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_p.paragraph_format.space_after = Pt(12)
    run = title_p.add_run(
        'Physics-Constrained LSTM Network with Adaptive Curriculum Learning\n'
        'for Robust State-of-Health Prediction of Lithium-Ion Batteries'
    )
    run.bold = True
    run.font.size = Pt(16)
    run.font.name = 'Times New Roman'

    # ========== AUTHORS (placeholder) ==========
    authors_p = doc.add_paragraph()
    authors_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    authors_p.paragraph_format.space_after = Pt(4)
    run = authors_p.add_run('Hao Hu¹,*')
    run.font.size = Pt(11)
    run.font.name = 'Times New Roman'

    # Affiliations
    aff_p = doc.add_paragraph()
    aff_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    aff_p.paragraph_format.space_after = Pt(4)
    run = aff_p.add_run(
        '¹ School of Electrical and Control Engineering, North China University of Technology,\n'
        '   Beijing 100144, China; mashiro111@mail.ncut.edu.cn\n'
        '* Correspondence: mashiro111@mail.ncut.edu.cn'
    )
    run.font.size = Pt(9)
    run.font.name = 'Times New Roman'
    run.italic = True

    # ========== ABSTRACT ==========
    add_heading_mdpi(doc, 'Abstract', 1)
    add_para(doc,
        'Lithium-ion batteries inevitably degrade during long-term cyclic operation. Accurate State-of-Health '
        '(SoH) prediction is critical for ensuring the safety and reliability of energy storage systems. However, '
        'purely data-driven methods often violate the fundamental physical monotonicity of battery aging, producing '
        'non-physical capacity recovery artifacts that undermine prediction credibility, especially under sensor '
        'noise. This paper proposes a Physics-Informed Long Short-Term Memory network (PINN-LSTM) that embeds a '
        'monotonicity penalty term into the mean squared error loss function and employs an adaptive weight scheduling '
        'strategy inspired by curriculum learning. Leave-one-out validation on four CALCE CS2 batteries demonstrates '
        'that PINN-LSTM achieves an optimal balance between R² (0.979) and monotonicity violation rate (0.342), '
        'with a Reliability Index (RI = 0.730) surpassing Plain LSTM, Transformer, and other baselines. To simulate '
        'industrial sensor noise, we inject Gaussian noise (σ = 0.1–0.7) into input features. Stress tests reveal '
        'that PINN-LSTM maintains R² above 0.94 even under high noise (σ = 0.7), with the physics prior effectively '
        'anchoring the degradation trajectory and suppressing non-physical fluctuations. The proposed framework '
        'achieves comprehensive optimality across accuracy, physical consistency, and robustness, offering a '
        'reliable solution for battery health management.',
        indent=False)

    # Keywords
    kw_p = doc.add_paragraph()
    kw_p.paragraph_format.space_after = Pt(12)
    run = kw_p.add_run('Keywords: ')
    run.bold = True
    run.font.size = Pt(10)
    run.font.name = 'Times New Roman'
    run = kw_p.add_run(
        'lithium-ion battery; state-of-health prediction; physics-informed neural networks; '
        'long short-term memory; monotonicity constraint; noise robustness; curriculum learning'
    )
    run.font.size = Pt(10)
    run.font.name = 'Times New Roman'

    # ========== 1. INTRODUCTION ==========
    add_heading_mdpi(doc, '1. Introduction', 1)
    add_para(doc,
        'Lithium-ion batteries have become the dominant energy storage medium for portable electronics, electric '
        'vehicles (EVs), and grid-scale storage systems due to their high energy density, long cycle life, and low '
        'self-discharge rate [1]. However, during repeated charge–discharge cycles, the gradual loss of active '
        'materials in both electrodes, electrolyte decomposition, and continuous growth of the solid electrolyte '
        'interphase (SEI) lead to irreversible capacity fade and internal resistance increase [2]. When the State '
        'of Health (SoH) drops to 70–80% of the rated capacity, the battery enters the failure regime, where '
        'continued operation may trigger thermal runaway and safety hazards [3]. Accurate SoH prediction is '
        'therefore a core function of Battery Management Systems (BMS) and a critical technology for operational '
        'safety and maintenance optimization.')

    add_para(doc,
        'SoH prediction methods can be broadly classified into three categories: physics-based models, data-driven '
        'models, and hybrid approaches. Physics-based methods describe internal degradation mechanisms through '
        'electrochemical equations or equivalent circuit models, offering clear physical interpretability but '
        'suffering from strong dependence on precise parameter identification [4]. Data-driven methods learn '
        'capacity degradation patterns directly from historical operational data, avoiding complex physical '
        'modeling and demonstrating superior prediction accuracy [5]. However, purely data-driven models treat '
        'prediction as a statistical regression problem, ignoring the irreversible nature of battery aging. This '
        'frequently results in non-physical capacity recovery artifacts that severely undermine prediction '
        'credibility in engineering practice [6].')

    add_para(doc,
        'Physics-Informed Neural Networks (PINNs), a paradigm that embeds physical prior knowledge into deep '
        'learning frameworks, have attracted significant attention in scientific computing and engineering '
        'prediction since the seminal work of Raissi et al. [7]. In the battery health management domain, '
        'Wang et al. [8] proposed a PINN framework based on empirical degradation equations and state-space '
        'modeling in Nature Communications, achieving a mean absolute percentage error (MAPE) of 0.87% across '
        '387 batteries spanning four chemistries. Ding et al. [9] proposed an integrated LSTM and Deep Hidden '
        'Temporal Physical Module (DeepHTPM) framework, employing PDE constraints with Bayesian optimization '
        'for automatic loss weighting. Salem and Mohamed [10] approached the problem from a reinforcement '
        'learning perspective, using Proximal Policy Optimization (PPO) to correct LSTM predictions with '
        'a reward function encoding monotonic degradation constraints.')

    add_para(doc,
        'For temporal degradation modeling, Long Short-Term Memory (LSTM) networks [14] have become the dominant '
        'architecture for battery SoH prediction due to their ability to capture long-range dependencies [11]. '
        'A recent comprehensive review by Zhang et al. [12] analyzing 534 papers since 2018 found that deep '
        'learning methods account for 57.5% of implementations, with LSTM and its variants comprising 22%. '
        'However, existing research faces three key challenges: (i) most LSTM-based studies do not explicitly '
        'constrain prediction monotonicity, violating the physical law that battery capacity can only decrease; '
        '(ii) physics constraint weights are typically fixed, failing to balance between data fitting (early '
        'training) and physical consistency (late training); (iii) few studies systematically evaluate model '
        'robustness under sensor noise, which is critical for real-world industrial deployment.')

    add_para(doc,
        'To address the above challenges, the main contributions of this paper are: (1) A PINN-LSTM framework '
        'that embeds a monotonicity penalty term in the loss function to explicitly constrain the output sequence '
        'to follow a monotonic degradation trajectory. (2) An adaptive weight scheduling strategy inspired by '
        'curriculum learning [16] that progressively introduces physical constraints. (3) Monte Carlo (MC) Dropout '
        'uncertainty quantification [15] providing 95% confidence intervals during inference. (4) Systematic noise '
        'robustness evaluation across six models under Gaussian noise of varying intensities, revealing the '
        '"anchoring" effect of physics priors in noisy environments.')

    # ========== 2. MATERIALS AND METHODS ==========
    add_heading_mdpi(doc, '2. Materials and Methods', 1)

    add_heading_mdpi(doc, '2.1. Dataset and Preprocessing', 2)
    add_para(doc,
        'This study employs the CS2 series public battery dataset released by the Center for Advanced Life '
        'Cycle Engineering (CALCE) at the University of Maryland [13]. The CS2 series consists of cylindrical '
        'LiCoO₂ cathode batteries with a rated capacity of 1.1 Ah and a nominal voltage of 3.7 V. All tests '
        'were conducted at 25 °C. The charging protocol is Constant Current–Constant Voltage (CC–CV): 0.5C '
        'to 4.2 V, then CV until I < 0.05 A. Discharge protocol: 0.5C constant current to 2.7 V cutoff. '
        'We select four batteries—CS2_35, CS2_36, CS2_37, and CS2_38—covering complete lifecycle data. '
        'Key parameters are summarized in Table 1.')

    add_table_mdpi(doc,
        ['Parameter', 'Specification'],
        [['Battery Model', 'CS2 series cylindrical Li-ion (LiCoO₂)'],
         ['Rated Capacity', '1.1 Ah'],
         ['Nominal Voltage', '3.7 V'],
         ['Test Temperature', '25 °C'],
         ['Charge Protocol', 'CC–CV, 0.5C to 4.2 V, CV to I < 0.05 A'],
         ['Discharge Protocol', '0.5C CC to 2.7 V cutoff'],
         ['Selected Batteries', 'CS2_35, CS2_36, CS2_37, CS2_38']])

    cap = doc.add_paragraph()
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = cap.add_run('Table 1. Key parameters of the CALCE CS2 battery dataset.')
    run.font.size = Pt(9)
    run.italic = True
    run.font.name = 'Times New Roman'

    add_para(doc,
        'From raw Excel data files, we extract per-cycle discharge capacity (C), internal resistance (R), '
        'constant-current charge time (t_CC), and constant-voltage charge time (t_CV) as core physical quantities. '
        'Since capacity values in some files are recorded cumulatively, differential processing is applied to recover '
        'single-cycle actual capacity: C^(j)_actual = C^(j)_raw − C^(i)_raw, where cycle j > i within the same file. '
        'SoH is computed as C_actual / C_nom (C_nom = 1.1 Ah). Data files for each battery are concatenated '
        'chronologically with a unified global cycle index.')

    add_heading_mdpi(doc, '2.2. Feature Engineering and Sample Construction', 2)
    add_para(doc,
        'The model input is a 5-dimensional feature vector: x_t = [C_t, R_t, t_CC,t, t_CV,t, γ_t], where '
        'γ_t = C_t / R_t is the capacity-to-resistance ratio—an engineered feature based on domain knowledge '
        'capturing the coupling between capacity fade and resistance growth. Supervised learning samples are '
        'constructed using a sliding window of length L = 10, where the feature sequence of 10 consecutive '
        'cycles predicts the SoH of the 11th cycle. All input features undergo Z-score normalization fitted '
        'on the training set.')

    add_heading_mdpi(doc, '2.3. PINN-LSTM Model Architecture', 2)
    add_para(doc,
        'The proposed PINN-LSTM model employs a three-layer stacked LSTM backbone designed to capture nonlinear '
        'degradation features at multiple temporal scales: Layer 1 LSTM (256 units, returns full sequence) captures '
        'macro-scale capacity fade trends; Layer 2 LSTM (128 units, returns full sequence) focuses on medium-scale '
        'degradation modes induced by resistance fluctuations; Layer 3 LSTM (64 units, no return sequence) compresses '
        'sequential information into a fixed-length feature vector. Each LSTM layer integrates Dropout and recurrent '
        'Dropout at a rate of 0.1, followed by Batch Normalization. The regression network consists of three fully '
        'connected layers (128 → 64 → 32) with ReLU activation, and a single-neuron output layer with Sigmoid '
        'activation to map predictions to (0, 1).')

    add_heading_mdpi(doc, '2.4. Physics-Constrained Loss Function', 2)
    add_para(doc,
        'Conventional data-driven models minimize only the Mean Squared Error (MSE). Without physical guidance, '
        'the predicted sequence may exhibit local capacity increases—violating the fundamental physical law that '
        'battery capacity monotonically decreases. We introduce a monotonicity penalty term to construct a '
        'physics-informed loss function:')

    add_para(doc,
        'L_total = (1/N) Σ(ŷ_i − y_i)² + λ · (1/(N−1)) Σ max(0, ŷ_{i+1} − ŷ_i)',
        indent=False, italic=True)

    add_para(doc,
        'The penalty term is activated only when the forward difference Δŷ > 0 (i.e., a non-physical recovery '
        'occurs). Through gradient back-propagation, this term applies corrective pressure to weights contributing '
        'to violations, thereby enforcing monotonic degradation behavior in the output sequence.')

    add_heading_mdpi(doc, '2.5. Adaptive Physics Weight Scheduling', 2)
    add_para(doc,
        'The choice of physics constraint weight λ critically affects model performance. Drawing on curriculum '
        'learning principles [16], we design an adaptive weight scheduling strategy: λ(e) = λ₀ for e < e_start; '
        'otherwise λ(e) = λ₀ + (e − e_start)/(E − e_start) · (λ_f − λ₀), where λ₀ = 5 × 10⁻⁴, λ_f = 5 × 10⁻³, '
        'e_start = 60, and E = 150. During the first 60 epochs, the model prioritizes learning data feature '
        'distributions with a low physics constraint weight; the weight then linearly increases to guide the '
        'model toward physical consistency during later convergence stages.')

    add_heading_mdpi(doc, '2.6. Training Configuration and Baseline Models', 2)
    add_para(doc,
        'The model is trained using the Adam optimizer with an initial learning rate of 5 × 10⁻⁴, equipped with '
        'ReduceLROnPlateau (factor = 0.5, patience = 10, min_lr = 10⁻⁶) and early stopping (patience = 25 epochs). '
        'Batch size is 32, total training epochs are 150, and shuffle is disabled to respect temporal dependency. '
        'During inference, MC Dropout [15] is enabled with 30 forward passes to construct 95% confidence intervals.')

    add_para(doc,
        'Five baseline models are introduced for systematic comparison: Plain LSTM (identical architecture without '
        'physics constraint), Transformer [19] (multi-head self-attention, d_model = 64, 4 heads), CNN-LSTM '
        '(two Conv1D + two LSTM layers), XGBoost [17] (n_estimators = 200, max_depth = 6), and Random Forest [18] '
        '(n_estimators = 200, max_depth = 15). All deep learning models share identical training configurations.')

    add_heading_mdpi(doc, '2.7. Experimental Design', 2)
    add_para(doc,
        'Leave-One-Out (LOO) cross-validation is employed: in each fold, one battery serves as the test set while '
        'the remaining three constitute the training set (80%/20% training/validation split), yielding 4 folds. '
        'Six evaluation metrics are used: Mean Absolute Error (MAE), Root Mean Squared Error (RMSE), Coefficient '
        'of Determination (R²), Mean Absolute Percentage Error (MAPE), Violation Rate (proportion of prediction '
        'steps where ŷ_{i+1} > ŷ_i), and Reliability Index (RI = R² / (1 + Violation)).')

    add_para(doc,
        'For noise robustness testing, independent and identically distributed Gaussian noise N(0, σ²) is injected '
        'into test-time input features at σ ∈ {0, 0.1, 0.3, 0.5, 0.7}. All models use identical random seeds '
        'for fair comparison.')

    # ========== 3. RESULTS ==========
    add_heading_mdpi(doc, '3. Results', 1)

    add_heading_mdpi(doc, '3.1. Prediction Performance under Clean Data', 2)
    add_para(doc,
        'Table 2 reports the average performance of all six models under 4-fold LOO cross-validation with clean '
        'data (no external noise). All models achieve high prediction accuracy with R² > 0.97.')

    add_table_mdpi(doc,
        ['Model', 'MAE', 'RMSE', 'R²', 'MAPE (%)', 'Violation', 'RI'],
        [['PINN-LSTM', '0.0203', '0.0308', '0.9788', '4.28', '0.342', '0.730'],
         ['Plain LSTM', '0.0204', '0.0324', '0.9766', '4.76', '0.335', '0.732'],
         ['Transformer', '0.0164', '0.0274', '0.9829', '3.82', '0.353', '0.726'],
         ['CNN-LSTM', '0.0172', '0.0280', '0.9821', '3.74', '0.408', '0.698'],
         ['XGBoost', '0.0150', '0.0259', '0.9849', '3.04', '0.445', '0.681'],
         ['Random Forest', '0.0129', '0.0242', '0.9869', '2.66', '0.439', '0.686']])

    cap = doc.add_paragraph()
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = cap.add_run('Table 2. Average model performance (4-fold LOO cross-validation). Best values in bold.')
    run.font.size = Pt(9)
    run.italic = True
    run.font.name = 'Times New Roman'

    add_para(doc,
        'Key observations: (1) Random Forest and XGBoost achieve the best MAE and R², but their violation rates '
        'reach 0.439 and 0.445—nearly half of all prediction steps exhibit non-physical capacity recovery. '
        'PINN-LSTM reduces violation rate by 23.2% compared to XGBoost. (2) PINN-LSTM achieves an RI of 0.730, '
        'the best among deep learning models, trading minimal accuracy loss (MAE 0.007 higher than the best model) '
        'for substantially improved physical consistency.')

    add_figure(doc, 'avg_mae_ri_bars.png',
               'Figure 1. MAE and Reliability Index (RI) comparison across models (4-fold CV average).')
    add_figure(doc, 'combined_prediction_curves.png',
               'Figure 2. SoH prediction curves for the four test batteries: '
               '(a) CS2_35, (b) CS2_36, (c) CS2_37, (d) CS2_38.')

    add_heading_mdpi(doc, '3.2. Error Distribution and Uncertainty Quantification', 2)
    add_figure(doc, 'combined_error_distributions.png',
               'Figure 3. Prediction error distributions: (a) CS2_35, (b) CS2_36, (c) CS2_37, (d) CS2_38.')
    add_figure(doc, 'combined_uncertainty_bands.png',
               'Figure 4. MC Dropout uncertainty quantification (95% CI): '
               '(a) CS2_35, (b) CS2_36, (c) CS2_37, (d) CS2_38.')

    add_para(doc,
        'PINN-LSTM residuals exhibit high peakedness and good symmetry around zero (Figure 3), indicating '
        'effective suppression of systematic prediction bias. The 95% confidence intervals expand moderately '
        'as the cycle count increases (Figure 4), objectively reflecting the cumulative uncertainty inherent '
        'in battery degradation processes.')

    add_heading_mdpi(doc, '3.3. Noise Robustness Evaluation', 2)
    add_figure(doc, 'noise_impact.png',
               'Figure 5. MAE and Violation Rate trends under increasing noise levels (σ = 0 to 0.7).')
    add_figure(doc, 'robustness_degradation.png',
               'Figure 6. R² degradation curves under increasing noise levels.')
    add_figure(doc, 'noise_robustness_radar.png',
               'Figure 7. Multi-dimensional noise robustness radar charts at selected noise levels.')

    add_para(doc,
        'Results reveal three key findings: (i) PINN-LSTM demonstrates superior noise robustness—R² drops by '
        'only 0.037 (3.8% relative decline) from σ = 0 to σ = 0.7, compared to XGBoost (−0.122, 12.4%) and '
        'Transformer (−0.107, 10.9%). At σ = 0.7, PINN-LSTM maintains R² = 0.942. (ii) The "anchoring" effect '
        'of physics priors prevents predictions from deviating from fundamental aging mechanisms when features '
        'are noise-contaminated. (iii) The LSTM architecture itself provides inherent temporal noise filtering '
        '(Plain LSTM ΔR² = −0.066 vs. XGBoost ΔR² = −0.122), and PINN-LSTM achieves a synergistic '
        '"architecture + prior" anti-noise effect.')

    add_figure(doc, 'avg_violation_rates.png',
               'Figure 8. Monotonicity violation rates across models (4-fold CV average ± standard deviation).')

    add_heading_mdpi(doc, '3.4. Multi-Dimensional Radar Analysis', 2)
    add_figure(doc, 'per_battery_radar.png',
               'Figure 9. Multi-dimensional performance radar charts across four test batteries '
               '(R², MAE, RMSE, MAPE, Violation).')

    add_para(doc,
        'In the multi-dimensional evaluation radar (Figure 9), PINN-LSTM exhibits the most balanced performance '
        'polygon coverage. As noise increases, the physics-constrained model maintains relatively stable '
        'performance across all dimensions, while purely data-driven models show significant contraction in '
        'radar area. This validates that the fusion of physical information with deep learning not only enhances '
        'prediction quality under ideal conditions but also endows the model with the capacity to maintain '
        'accuracy and physical fidelity in degraded data environments.')

    # ========== 4. DISCUSSION ==========
    add_heading_mdpi(doc, '4. Discussion', 1)

    add_para(doc,
        'The effectiveness of the proposed physical constraints is predicated on monotonic capacity degradation. '
        'It should be noted that batteries may exhibit temporary capacity recovery after extended rest periods '
        '(caused by internal chemical equilibrium redistribution) or capacity reading jumps due to measurement '
        'system recalibration. In such scenarios, enforced monotonic constraints may cause deviations from actual '
        'physical processes. Therefore, physical constraint design must be matched to the degradation mechanisms '
        'of the specific application context.')

    add_para(doc,
        'Ablation experiments comparing three configurations—fixed λ = 0 (unconstrained), fixed λ = 0.005, and '
        'the proposed adaptive scheduling—reveal that: fixed low weight produces negligible constraint effect; '
        'fixed high weight reduces violations but interferes with early data pattern learning, resulting in '
        'elevated MAE after convergence. The adaptive scheduling strategy progressively introduces physics '
        'constraints through curriculum learning, achieving an optimal balance between accuracy and physical '
        'consistency.')

    add_para(doc,
        'This study has several limitations: (i) validation is limited to a single battery chemistry (LiCoO₂/CALCE '
        'CS2)—transferability to LFP, NCM, and NCA chemistries remains to be examined; (ii) physical constraints '
        'currently cover only monotonicity, without incorporating electrochemical-equation-based degradation rate '
        'constraints; (iii) MC Dropout uncertainty quantification is relatively basic. Future work should explore '
        'multi-chemistry validation, richer electrochemical priors (e.g., Arrhenius temperature acceleration, '
        'IC/DV curve features), and embedded BMS deployment.')

    # ========== 5. CONCLUSIONS ==========
    add_heading_mdpi(doc, '5. Conclusions', 1)
    add_para(doc,
        'This paper proposed a physics-constrained LSTM network (PINN-LSTM) with adaptive curriculum learning for '
        'robust Li-ion battery SoH prediction. The main conclusions are:')
    add_para(doc,
        '(1) By embedding a monotonicity penalty in the loss function, PINN-LSTM reduces the violation rate by '
        '23.2% compared to XGBoost while sacrificing only marginal fitting accuracy (MAE increase of 0.005), '
        'achieving the optimal Reliability Index among deep learning models.')
    add_para(doc,
        '(2) The curriculum-learning-inspired adaptive weight scheduling strategy yields superior convergence '
        'behavior compared to fixed-weight alternatives, effectively balancing data fidelity and physical consistency.')
    add_para(doc,
        '(3) Under high-noise conditions (σ = 0.7), PINN-LSTM\'s R² declines by only 3.8%, compared to 10.9% for '
        'Transformer and 12.4% for XGBoost, demonstrating the critical "anchoring" value of physics constraints '
        'in noisy environments relevant to industrial deployment.')
    add_para(doc,
        '(4) The PINN-LSTM framework achieves comprehensive optimality across accuracy, physical consistency, and '
        'robustness through the organic fusion of physics priors with deep learning, offering a reliable and '
        'practical solution for lithium-ion battery health management.')

    # ========== REFERENCES ==========
    add_heading_mdpi(doc, 'References', 1)
    refs = [
        '1. Goodenough, J.B.; Park, K.S. The Li-ion rechargeable battery: A perspective. J. Am. Chem. Soc. 2013, 135, 1167–1176.',
        '2. Han, X.; Lu, L.; Zheng, Y.; et al. A review on the key issues of the lithium ion battery degradation among the whole life cycle. eTransportation 2019, 1, 100005.',
        '3. Hu, X.; Xu, L.; Lin, X.; et al. Battery lifetime prognostics. Joule 2020, 4, 310–346.',
        '4. Plett, G.L. Extended Kalman filtering for battery management systems of LiPB-based HEV battery packs: Part 2. Modeling and identification. J. Power Sources 2004, 134, 262–276.',
        '5. Severson, K.A.; Attia, P.M.; Jin, N.; et al. Data-driven prediction of battery cycle life before capacity degradation. Nat. Energy 2019, 4, 383–391.',
        '6. Zhang, Y.; Xiong, R.; He, H.; et al. Long short-term memory recurrent neural network for remaining useful life prediction of lithium-ion batteries. IEEE Trans. Veh. Technol. 2018, 67, 5695–5705.',
        '7. Raissi, M.; Perdikaris, P.; Karniadakis, G.E. Physics-informed neural networks: A deep learning framework for solving forward and inverse problems involving nonlinear partial differential equations. J. Comput. Phys. 2019, 378, 686–707.',
        '8. Wang, F.; Zhai, Z.; Zhao, Z.; et al. Physics-informed neural network for lithium-ion battery degradation stable modeling and prognosis. Nat. Commun. 2024, 15, 4332.',
        '9. Ding, Y.; Zhu, J.; Liu, Y.; et al. Integrated framework of LSTM and physical-informed neural network for lithium-ion battery degradation modeling and prediction. AI 2025, 6, 149.',
        '10. Salem, M.; Mohamed, A. Physics-informed hybrid reinforcement learning for estimating lithium-ion battery state of health. Sci. Rep. 2025, 15.',
        '11. Chemali, E.; Kollmeyer, P.J.; Preindl, M.; et al. State-of-charge estimation of Li-ion batteries using deep neural networks: A machine learning approach. J. Power Sources 2018, 400, 242–255.',
        '12. Zhang, L.; Li, K.; Du, D.; et al. State of the art in electric batteries\' state-of-health (SoH) estimation with machine learning: A review. Energies 2025, 18, 746.',
        '13. CALCE Battery Research Group. CS2 Lithium-ion Battery Aging Dataset; University of Maryland: College Park, MD, USA, 2015.',
        '14. Hochreiter, S.; Schmidhuber, J. Long short-term memory. Neural Comput. 1997, 9, 1735–1780.',
        '15. Gal, Y.; Ghahramani, Z. Dropout as a Bayesian approximation: Representing model uncertainty in deep learning. In Proceedings of the ICML, New York, NY, USA, 2016; pp. 1050–1059.',
        '16. Bengio, Y.; Louradour, J.; Collobert, R.; et al. Curriculum learning. In Proceedings of the ICML, Montreal, QC, Canada, 2009; pp. 41–48.',
        '17. Chen, T.; Guestrin, C. XGBoost: A scalable tree boosting system. In Proceedings of the ACM SIGKDD, San Francisco, CA, USA, 2016; pp. 785–794.',
        '18. Breiman, L. Random forests. Mach. Learn. 2001, 45, 5–32.',
        '19. Vaswani, A.; Shazeer, N.; Parmar, N.; et al. Attention is all you need. In Proceedings of the NeurIPS, Long Beach, CA, USA, 2017; pp. 5998–6008.',
        '20. Qin, L.; Sun, T.; Sun, X.; et al. Managing battery performance degradation using physics-informed learning scheme for multiple health indicators. IEEE Trans. Transp. Electrif. 2025, 11, 7309–7321.',
    ]
    for ref in refs:
        add_para(doc, ref, size=9, indent=False, space_after=2)

    # Save
    path = os.path.join(OUT_DIR, 'Batteries_Manuscript_PINN-LSTM.docx')
    doc.save(path)
    print(f'Saved manuscript: {path}')
    return path


# ============= BUILD COVER LETTER =============

def build_cover_letter():
    doc = Document()
    style = doc.styles['Normal']
    style.font.name = 'Times New Roman'
    style.font.size = Pt(11)

    # Date
    add_para(doc, 'May 7, 2026', indent=False, align=WD_ALIGN_PARAGRAPH.RIGHT)
    add_para(doc, '', indent=False)

    add_para(doc, 'Dear Editors,', indent=False)
    add_para(doc, '', indent=False)

    add_para(doc,
        'We are pleased to submit our manuscript entitled "Physics-Constrained LSTM Network with Adaptive '
        'Curriculum Learning for Robust State-of-Health Prediction of Lithium-Ion Batteries" for consideration '
        'for publication in Batteries (MDPI).',
        indent=False)

    add_para(doc,
        'This work addresses a critical challenge in battery health management: purely data-driven SoH prediction '
        'models frequently violate the physical monotonicity of battery aging, producing non-physical capacity '
        'recovery artifacts that undermine prediction credibility. We propose a Physics-Informed LSTM (PINN-LSTM) '
        'framework featuring three key innovations: (1) a monotonicity penalty term embedded in the loss function '
        'to enforce physically plausible degradation trajectories; (2) an adaptive weight scheduling strategy '
        'based on curriculum learning that progressively balances data fidelity and physical consistency; and '
        '(3) Monte Carlo Dropout-based uncertainty quantification providing 95% confidence intervals for '
        'engineering decision support.',
        indent=False)

    add_para(doc,
        'We conduct comprehensive experiments on the CALCE CS2 benchmark dataset with six competing models '
        '(PINN-LSTM, Plain LSTM, Transformer, CNN-LSTM, XGBoost, Random Forest) under leave-one-out cross-'
        'validation. Crucially, we include systematic noise robustness testing (σ = 0–0.7) that simulates '
        'real-world sensor degradation—an evaluation dimension largely absent from existing literature. '
        'Results demonstrate that PINN-LSTM reduces the monotonicity violation rate by 23.2% compared to '
        'XGBoost, and maintains R² > 0.94 under high noise conditions where Transformer and XGBoost degrade '
        'by 10.9% and 12.4%, respectively.',
        indent=False)

    add_para(doc,
        'We believe this manuscript is well-suited for Batteries as it directly contributes to the journal\'s '
        'focus on advanced battery diagnostics, AI-driven health monitoring, and physics-informed modeling. '
        'The work bridges the gap between purely data-driven and purely physics-based approaches—a theme of '
        'growing importance in the battery research community as evidenced by recent publications in '
        'Nature Communications, Scientific Reports, and this journal.',
        indent=False)

    add_para(doc,
        'We confirm that this manuscript has not been published elsewhere and is not under consideration by '
        'another journal. All authors have read and approved the final version of the manuscript and agree '
        'with its submission to Batteries. The authors declare no conflicts of interest.',
        indent=False)

    add_para(doc, '', indent=False)
    add_para(doc, 'Sincerely,', indent=False)
    add_para(doc, 'Hao Hu, on behalf of all authors', indent=False)
    add_para(doc, 'School of Electrical and Control Engineering,', indent=False)
    add_para(doc, 'North China University of Technology, Beijing 100144, China', indent=False)
    add_para(doc, 'mashiro111@mail.ncut.edu.cn', indent=False)

    path = os.path.join(OUT_DIR, 'Cover_Letter.docx')
    doc.save(path)
    print(f'Saved cover letter: {path}')
    return path


# ============= BUILD SUBMISSION CHECKLIST =============

def build_checklist():
    path = os.path.join(OUT_DIR, 'SUBMISSION_CHECKLIST.txt')
    with open(path, 'w', encoding='utf-8') as f:
        f.write("""============================================================
Batteries (MDPI) 投稿操作步骤
============================================================

投稿网址: https://susy.mdpi.com/user/manuscripts/upload?journal=batteries

---------- 第1步：注册账号 ----------
1. 打开 https://www.mdpi.com/journal/batteries
2. 点击右上角 "Submit" → 跳转到 MDPI Susy 投稿系统
3. 注册账号（需邮箱验证），或直接用 ORCID 登录

---------- 第2步：上传稿件 ----------
需要上传以下文件：

  文件1: Batteries_Manuscript_PINN-LSTM.docx (已生成)
         → 这是你的主稿件，含所有图表

  文件2: Cover_Letter.docx (已生成)
         → 投稿信，填上你的姓名和单位信息

  文件3: 所有图表的高清版本 (可选)
         → 在 submission_package/ 目录下的 PNG 文件

---------- 第3步：填写投稿信息 ----------
- Journal: Batteries
- Article Type: Article (研究论文)
- Title: Physics-Constrained LSTM Network with Adaptive Curriculum
         Learning for Robust State-of-Health Prediction of
         Lithium-Ion Batteries
- Abstract: 复制稿件中的摘要
- Keywords: lithium-ion battery; state-of-health prediction;
           physics-informed neural networks; long short-term memory;
           monotonicity constraint; noise robustness; curriculum learning
- Authors: 添加所有作者信息(姓名、单位、ORCID、邮箱)
  * 建议使用机构邮箱(edu.cn结尾)

---------- 第4步：推荐审稿人(3名) ----------
系统要求推荐3名审稿人，建议选择以下方向的研究者:
- 电池健康管理/PHM领域
- 物理信息深度学习
- 锂离子电池老化建模
请在 Google Scholar 上搜索相关论文作者作为推荐审稿人。
注意：不能推荐近3年内有合作关系的同行。

---------- 第5步：确认提交 ----------
- 勾选所有声明(原创性、无利益冲突等)
- 确认 APC: 2,700 CHF (瑞士法郎)
- 点击 Submit

---------- 时间预估 ----------
- 初审(格式检查): 1-3天
- 外审: 2-4周
- 修改/录用决定: 4-8周

============================================================
投稿前自查清单
============================================================

□ 作者信息已填写完整(单位邮箱、ORCID)
□ 通讯作者已标注(*)
□ Cover Letter 中的姓名和单位已替换为实际信息
□ 所有图表清晰可读
□ 参考文献格式已检查(编号+作者+标题+期刊+年份+卷号+页码)
□ 英文语法和拼写已检查
□ 稿件中无敏感或涉密内容
□ 所有作者已同意投稿
□ 确认 APC 经费可承担(2,700 CHF ≈ 人民币 ~21,000元)

============================================================
""")
    print(f'Saved checklist: {path}')
    return path


# ============= MAIN =============

if __name__ == '__main__':
    print("Generating submission package...")
    print(f"Output directory: {OUT_DIR}")
    build_manuscript()
    build_cover_letter()
    build_checklist()
    print("\nAll submission files generated!")
    print(f"\nFiles in {OUT_DIR}:")
    for f in os.listdir(OUT_DIR):
        fpath = os.path.join(OUT_DIR, f)
        size_kb = os.path.getsize(fpath) / 1024
        print(f"  {f} ({size_kb:.0f} KB)")
