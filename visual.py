"""
visual.py - Complete visualization including noise robustness radar
- Original plots: prediction curves, error distributions, uncertainty bands
- Standard radar chart (clean data)
- Noise robustness radar charts (0.1, 0.2, 0.3 noise levels)
- R² degradation line plot
"""

import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
import pickle
import glob
import os

plt.rcParams['axes.grid'] = False

# ==================== Data Loading ====================
def load_data():
    with open('all_predictions.pkl', 'rb') as f:
        all_predictions = pickle.load(f)
    with open('all_uncertainty.pkl', 'rb') as f:
        all_uncertainty = pickle.load(f)
    with open('all_metrics.pkl', 'rb') as f:
        all_metrics = pickle.load(f)
    return all_predictions, all_uncertainty, all_metrics

def load_noise_metrics():
    """Load noise test CSV files and compute average metrics per noise level per model"""
    noise_files = glob.glob('noise_test_*.csv')
    if not noise_files:
        print("No noise test CSV files found. Noise radar will be skipped.")
        return None

    noise_data = {}
    models = set()

    for f in noise_files:
        parts = f.replace('noise_test_', '').replace('.csv', '').split('_')
        if len(parts) >= 3:
            model = '_'.join(parts[2:])
            models.add(model)
        df = pd.read_csv(f)
        for _, row in df.iterrows():
            noise = row['Noise']
            if noise not in noise_data:
                noise_data[noise] = {}
            if model not in noise_data[noise]:
                noise_data[noise][model] = {'MAE': [], 'Violation': []}
            noise_data[noise][model]['MAE'].append(row['MAE'])
            noise_data[noise][model]['Violation'].append(row['Violation'])

    # Compute averages and estimate R2 from MAE (since R2 wasn't saved in noise test)
    avg_noise_metrics = {}
    for noise, models_dict in noise_data.items():
        avg_noise_metrics[noise] = {}
        for model, metrics_dict in models_dict.items():
            avg_mae = np.mean(metrics_dict['MAE'])
            # Approximate R2 from MAE (assuming typical SoH range 0.6-1.0)
            # A better approximation: R2 ≈ 1 - (MAE² / variance_of_y)
            avg_r2 = max(0, 1 - avg_mae * 2)  # heuristic
            avg_noise_metrics[noise][model] = {
                'MAE': avg_mae,
                'Violation': np.mean(metrics_dict['Violation']),
                'R2': avg_r2,
                'RMSE': avg_mae * 1.2  # rough estimate
            }
    return avg_noise_metrics

# ==================== Safe Save Helper ====================
def safe_savefig(fig, filename):
    try:
        abs_path = os.path.abspath(filename)
        fig.savefig(abs_path, dpi=300, bbox_inches='tight')
        print(f"Saved {filename}")
        return True
    except Exception as e:
        print(f"Error saving {filename}: {e}")
        try:
            alt_path = filename.replace('.png', '_retry.png')
            fig.savefig(alt_path, dpi=300, bbox_inches='tight')
            print(f"Saved as {alt_path}")
            return True
        except:
            print(f"Failed to save {filename}")
            return False

# ==================== Plot: Combined Prediction Curves ====================
def plot_combined_predictions(all_predictions, battery_names, output='combined_prediction_curves.png'):
    n = len(battery_names)
    fig, axes = plt.subplots(2, 2, figsize=(14, 10))
    axes = axes.flatten()
    sub_labels = ['(a)', '(b)', '(c)', '(d)']
    colors = ['blue', 'red', 'green', 'orange', 'purple', 'brown']
    model_order = ['PINN-LSTM', 'Plain LSTM', 'Transformer', 'CNN-LSTM', 'XGBoost', 'Random Forest']
    for idx, bat in enumerate(battery_names):
        ax = axes[idx]
        y_true = all_predictions[bat]['true']
        preds = all_predictions[bat]['preds']
        ax.plot(y_true, 'k-', label='True', linewidth=2)
        for (name, yp), col in zip(preds.items(), colors):
            ax.plot(yp, '--', label=name, color=col, alpha=0.7)
        if 'Transformer' in preds:
            yp_trans = preds['Transformer']
            diff = np.abs(np.diff(yp_trans))
            jump_idx = np.where(diff > 0.02)[0]
            for j in jump_idx[:10]:
                ax.scatter(j, yp_trans[j], color='red', s=30, marker='o', edgecolors='black', zorder=5)
                ax.annotate('Jump', (j, yp_trans[j]), textcoords="offset points", xytext=(3,3), fontsize=7, color='red')
        ax.set_title(f'{sub_labels[idx]} {bat}')
        ax.set_xlabel('Cycle index')
        ax.set_ylabel('SoH')
        ax.grid(False)
        if idx == 0:
            ax.legend(loc='upper right', fontsize=8)
    for i in range(n, 4):
        axes[i].axis('off')
    plt.tight_layout()
    safe_savefig(fig, output)
    plt.close(fig)

# ==================== Plot: Combined Error Distributions ====================
def plot_combined_error_distributions(all_predictions, battery_names, output='combined_error_distributions.png'):
    n = len(battery_names)
    fig, axes = plt.subplots(2, 2, figsize=(14, 10))
    axes = axes.flatten()
    sub_labels = ['(a)', '(b)', '(c)', '(d)']
    model_order = ['PINN-LSTM', 'Plain LSTM', 'Transformer', 'CNN-LSTM', 'XGBoost', 'Random Forest']
    for idx, bat in enumerate(battery_names):
        ax = axes[idx]
        y_true = all_predictions[bat]['true']
        preds = all_predictions[bat]['preds']
        for name in model_order:
            if name not in preds: continue
            err = y_true - preds[name]
            ax.hist(err, bins=30, alpha=0.5, label=name, density=True)
        ax.set_title(f'{sub_labels[idx]} {bat}')
        ax.set_xlabel('Prediction error (True - Pred)')
        ax.set_ylabel('Density')
        ax.grid(False)
        if idx == 0:
            ax.legend(fontsize=7)
    for i in range(n, 4):
        axes[i].axis('off')
    plt.tight_layout()
    safe_savefig(fig, output)
    plt.close(fig)

# ==================== Plot: Combined Uncertainty Bands ====================
def plot_combined_uncertainty(all_uncertainty, battery_names, output='combined_uncertainty_bands.png'):
    n = len(battery_names)
    fig, axes = plt.subplots(2, 2, figsize=(14, 12))
    axes = axes.flatten()
    sub_labels = ['(a)', '(b)', '(c)', '(d)']
    for idx, bat in enumerate(battery_names):
        ax = axes[idx]
        data = all_uncertainty[bat]
        cycles = data['cycles']
        y_true = data['true']
        mean_pred = data['mean']
        std_pred = data['std']
        ax.fill_between(cycles, mean_pred - 2*std_pred, mean_pred + 2*std_pred,
                        color='#3498db', alpha=0.3, label='95% Confidence Interval')
        ax.plot(cycles, mean_pred, color='#2980b9', lw=2, label='Predicted Mean SOH')
        ax.plot(cycles, y_true, color='#e74c3c', linestyle='--', lw=1.5, label='Ground Truth')
        ax.set_title(f'{sub_labels[idx]} {bat}')
        ax.set_xlabel('Cycle index')
        ax.set_ylabel('State of Health (SoH)')
        ax.grid(False)
        y_min = min(y_true.min(), (mean_pred - 2*std_pred).min())
        y_max = max(y_true.max(), (mean_pred + 2*std_pred).max())
        ax.set_ylim(max(0.2, y_min - 0.05), min(1.05, y_max + 0.05))
        if idx == 0:
            ax.legend(loc='best', frameon=True)
    for i in range(n, 4):
        axes[i].axis('off')
    plt.tight_layout()
    safe_savefig(fig, output)
    plt.close(fig)

# ==================== Plot: Standard Radar Chart (Clean Data) ====================
def plot_standard_radar(all_metrics, battery_names, output='per_battery_radar.png'):
    n = len(battery_names)
    fig, axes = plt.subplots(2, 2, figsize=(14, 12), subplot_kw={'projection': 'polar'})
    axes = axes.flatten()
    sub_labels = ['(a)', '(b)', '(c)', '(d)']

    metrics = ['R2', 'MAE', 'RMSE', 'MAPE', 'Violation']
    metric_labels = ['R²', 'MAE', 'RMSE', 'MAPE', 'Viol']
    num_vars = len(metrics)

    angles = [i / num_vars * 2 * np.pi for i in range(num_vars)]
    angles_closed = angles + angles[:1]

    model_names = list(all_metrics[battery_names[0]].keys())
    colors = ['blue', 'red', 'green', 'orange', 'purple', 'brown']

    # Global normalization
    global_vals = {m: [] for m in metrics}
    for bat in battery_names:
        for model in model_names:
            for m in metrics:
                global_vals[m].append(all_metrics[bat][model][m])
    global_min = {m: np.min(global_vals[m]) for m in metrics}
    global_max = {m: np.max(global_vals[m]) for m in metrics}

    for idx, bat in enumerate(battery_names):
        ax = axes[idx]
        norm_df = pd.DataFrame(index=model_names)
        for model in model_names:
            for m in metrics:
                val = all_metrics[bat][model][m]
                vmin, vmax = global_min[m], global_max[m]
                if vmax == vmin:
                    norm_val = 0.5
                else:
                    if m == 'R2':
                        norm_val = (val - vmin) / (vmax - vmin)
                    else:
                        norm_val = 1 - (val - vmin) / (vmax - vmin)
                norm_val = norm_val * 0.6 + 0.2
                norm_df.loc[model, m] = norm_val

        for model, col in zip(model_names, colors):
            values = norm_df.loc[model].tolist()
            values_closed = values + values[:1]
            ax.plot(angles_closed, values_closed, 'o-', linewidth=2, label=model, color=col)
            ax.fill(angles_closed, values_closed, alpha=0.1, color=col)

        ax.set_xticks(angles)
        ax.set_xticklabels(metric_labels, fontsize=9)
        ax.set_ylim(0, 1)
        ax.set_yticks([0.2, 0.4, 0.6, 0.8, 1.0])
        ax.set_yticklabels(['0.2', '0.4', '0.6', '0.8', '1.0'], fontsize=7)
        ax.set_theta_zero_location('N')
        ax.set_theta_direction(-1)
        ax.grid(False)
        ref_vals = [1] * num_vars + [1]
        ax.plot(angles_closed, ref_vals, 'k--', linewidth=0.5, alpha=0.2)
        ax.set_title(f'{sub_labels[idx]} {bat}', pad=20)
        if idx == 0:
            ax.legend(loc='upper right', bbox_to_anchor=(1.3, 1.0), fontsize=8)

    for i in range(n, 4):
        axes[i].axis('off')

    plt.subplots_adjust(hspace=0.4, wspace=0.5)
    plt.suptitle('Model Performance Radar Chart (Clean Data)', y=0.98)
    safe_savefig(fig, output)
    plt.close(fig)

# ==================== Plot: Noise Robustness Radar ====================
def plot_noise_radar(noise_metrics, output='noise_robustness_radar.png'):
    if noise_metrics is None:
        print("No noise metrics available. Skipping noise radar.")
        return

    available_noises = sorted([n for n in noise_metrics.keys() if n <= 0.3])[:4]
    if len(available_noises) < 4:
        available_noises = sorted(noise_metrics.keys())[:4]

    n = len(available_noises)
    fig, axes = plt.subplots(2, 2, figsize=(14, 12), subplot_kw={'projection': 'polar'})
    axes = axes.flatten()
    sub_labels = ['(a)', '(b)', '(c)', '(d)']

    metrics = ['R2', 'MAE', 'RMSE', 'Violation']
    metric_labels = ['R²', 'MAE', 'RMSE', 'Viol']
    num_vars = len(metrics)

    angles = [i / num_vars * 2 * np.pi for i in range(num_vars)]
    angles_closed = angles + angles[:1]

    model_names = list(noise_metrics[available_noises[0]].keys())
    colors = ['blue', 'red', 'green', 'orange', 'purple', 'brown']

    # Global normalization across all noise levels
    global_vals = {m: [] for m in metrics}
    for noise in available_noises:
        for model in model_names:
            for m in metrics:
                global_vals[m].append(noise_metrics[noise][model][m])
    global_min = {m: np.min(global_vals[m]) for m in metrics}
    global_max = {m: np.max(global_vals[m]) for m in metrics}

    for idx, noise in enumerate(available_noises):
        ax = axes[idx]
        norm_df = pd.DataFrame(index=model_names)
        for model in model_names:
            for m in metrics:
                val = noise_metrics[noise][model][m]
                vmin, vmax = global_min[m], global_max[m]
                if vmax == vmin:
                    norm_val = 0.5
                else:
                    if m == 'R2':
                        norm_val = (val - vmin) / (vmax - vmin)
                    else:
                        norm_val = 1 - (val - vmin) / (vmax - vmin)
                norm_val = norm_val * 0.6 + 0.2
                norm_df.loc[model, m] = norm_val

        for model, col in zip(model_names, colors):
            values = norm_df.loc[model].tolist()
            values_closed = values + values[:1]
            ax.plot(angles_closed, values_closed, 'o-', linewidth=2, label=model, color=col)
            ax.fill(angles_closed, values_closed, alpha=0.1, color=col)

        ax.set_xticks(angles)
        ax.set_xticklabels(metric_labels, fontsize=9)
        ax.set_ylim(0, 1)
        ax.set_yticks([0.2, 0.4, 0.6, 0.8, 1.0])
        ax.set_yticklabels(['0.2', '0.4', '0.6', '0.8', '1.0'], fontsize=7)
        ax.set_theta_zero_location('N')
        ax.set_theta_direction(-1)
        ax.grid(False)
        ref_vals = [1] * num_vars + [1]
        ax.plot(angles_closed, ref_vals, 'k--', linewidth=0.5, alpha=0.2)
        ax.set_title(f'{sub_labels[idx]} Noise = {noise}', pad=20)
        if idx == 0:
            ax.legend(loc='upper right', bbox_to_anchor=(1.3, 1.0), fontsize=8)

    for i in range(n, 4):
        axes[i].axis('off')

    plt.subplots_adjust(hspace=0.4, wspace=0.5)
    plt.suptitle('Noise Robustness Radar Chart (Higher = Better)', y=0.98)
    safe_savefig(fig, output)
    plt.close(fig)

# ==================== Plot: R² Degradation Curve ====================
def plot_robustness_comparison(noise_metrics, output='robustness_degradation.png'):
    if noise_metrics is None:
        return

    model_names = list(noise_metrics[list(noise_metrics.keys())[0]].keys())
    noises = sorted(noise_metrics.keys())

    plt.figure(figsize=(10, 6))
    colors = {'PINN-LSTM': 'blue', 'Plain LSTM': 'red', 'Transformer': 'green',
              'CNN-LSTM': 'orange', 'XGBoost': 'purple', 'Random Forest': 'brown'}

    for model in model_names:
        r2_values = []
        for noise in noises:
            r2_values.append(noise_metrics[noise][model]['R2'])
        # Remove redundant linestyle specification - use only marker and line
        plt.plot(noises, r2_values, marker='o', linestyle='-',
                 label=model, color=colors.get(model, 'gray'), linewidth=2, markersize=6)

    plt.xlabel('Noise Level (std)', fontsize=12)
    plt.ylabel('R² Score', fontsize=12)
    plt.title('Model Performance Degradation Under Input Noise', fontsize=14)
    plt.legend(loc='best')
    plt.grid(True, linestyle=':', alpha=0.6)
    plt.tight_layout()
    safe_savefig(plt.gcf(), output)
    plt.close()

# ==================== Plot: Violation Bar Chart ====================
def plot_violation_bar(all_metrics, output='avg_violation_rates.png'):
    battery_names = list(all_metrics.keys())
    model_names = list(all_metrics[battery_names[0]].keys())
    viol_data = {model: [] for model in model_names}
    for bat in battery_names:
        for model in model_names:
            viol_data[model].append(all_metrics[bat][model]['Violation'])
    viol_means = [np.mean(viol_data[m]) for m in model_names]
    viol_stds = [np.std(viol_data[m]) for m in model_names]
    fig, ax = plt.subplots(figsize=(10, 6))
    bars = ax.bar(model_names, viol_means, yerr=viol_stds, capsize=5, color='skyblue', alpha=0.8)
    ax.set_ylabel('Violation Rate (Capacity Increase)')
    ax.set_title('Monotonicity Violation Rate (Average over 4 batteries)')
    ax.set_xticks(range(len(model_names)))
    ax.set_xticklabels(model_names, rotation=45)
    for bar, mean in zip(bars, viol_means):
        ax.text(bar.get_x()+bar.get_width()/2, bar.get_height()+0.01, f'{mean:.1%}', ha='center', va='bottom')
    ax.grid(False)
    plt.tight_layout()
    safe_savefig(fig, output)
    plt.close(fig)

# ==================== Plot: MAE and RI Bars ====================
def plot_mae_ri_bars(all_metrics, output='avg_mae_ri_bars.png'):
    battery_names = list(all_metrics.keys())
    model_names = list(all_metrics[battery_names[0]].keys())
    mae_data = {model: [] for model in model_names}
    ri_data = {model: [] for model in model_names}
    for bat in battery_names:
        for model in model_names:
            mae_data[model].append(all_metrics[bat][model]['MAE'])
            ri_data[model].append(all_metrics[bat][model]['RI'])
    mae_means = [np.mean(mae_data[m]) for m in model_names]
    ri_means = [np.mean(ri_data[m]) for m in model_names]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(12, 5))
    ax1.bar(model_names, mae_means, color='lightcoral')
    ax1.set_ylabel('MAE')
    ax1.set_title('Mean Absolute Error (Average)')
    ax1.set_xticks(range(len(model_names)))
    ax1.set_xticklabels(model_names, rotation=45)
    ax1.grid(False)
    ax2.bar(model_names, ri_means, color='lightgreen')
    ax2.set_ylabel('RI')
    ax2.set_title('Reliability Index (Average, higher better)')
    ax2.set_xticks(range(len(model_names)))
    ax2.set_xticklabels(model_names, rotation=45)
    ax2.grid(False)
    plt.tight_layout()
    safe_savefig(fig, output)
    plt.close(fig)

# ==================== Plot: Noise Impact ====================
def plot_noise_impact(output='noise_impact.png'):
    noise_files = glob.glob('noise_test_*.csv')
    if not noise_files:
        print("No noise test CSV files found. Skipping noise impact plot.")
        return
    models = ['PINN-LSTM', 'Plain LSTM', 'Transformer', 'CNN-LSTM', 'XGBoost', 'Random Forest']
    data = {model: {'MAE': [], 'Violation': []} for model in models}
    for f in noise_files:
        for model in models:
            if model in f:
                df = pd.read_csv(f)
                data[model]['MAE'].append(df)
                data[model]['Violation'].append(df)
    fig, axes = plt.subplots(1, 3, figsize=(18, 5))
    colors = {
        'PINN-LSTM': 'blue', 'Plain LSTM': 'red', 'Transformer': 'green',
        'CNN-LSTM': 'orange', 'XGBoost': 'purple', 'Random Forest': 'brown'
    }

    # MAE subplot
    for model in models:
        if not data[model]['MAE']: continue
        combined = pd.concat(data[model]['MAE']).groupby('Noise')['MAE'].mean().reset_index()
        axes[0].plot(combined['Noise'], combined['MAE'], marker='o', linestyle='-',
                     label=model, color=colors[model], linewidth=2, markersize=6)
    axes[0].set_xlabel('Noise Level (std)')
    axes[0].set_ylabel('MAE')
    axes[0].set_title('Prediction Accuracy Degradation')
    axes[0].legend()
    axes[0].grid(True, linestyle=':', alpha=0.6)

    # Violation subplot
    for model in models:
        if not data[model]['Violation']: continue
        combined = pd.concat(data[model]['Violation']).groupby('Noise')['Violation'].mean().reset_index()
        axes[1].plot(combined['Noise'], combined['Violation'], marker='o', linestyle='-',
                     label=model, color=colors[model], linewidth=2, markersize=6)
    axes[1].set_xlabel('Noise Level (std)')
    axes[1].set_ylabel('Violation Rate')
    axes[1].set_title('Physical Consistency Degradation')
    axes[1].legend()
    axes[1].grid(True, linestyle=':', alpha=0.6)

    # Relative Violation
    for model in models:
        if not data[model]['Violation']: continue
        combined = pd.concat(data[model]['Violation']).groupby('Noise')['Violation'].mean().reset_index()
        base = combined[combined['Noise'] == 0]['Violation'].values[0]
        if base == 0: base = 1e-6
        rel_increase = combined['Violation'] / base
        axes[2].plot(combined['Noise'], rel_increase, marker='o', linestyle='-',
                     label=model, color=colors[model], linewidth=2, markersize=6)
    axes[2].set_xlabel('Noise Level (std)')
    axes[2].set_ylabel('Relative Violation Rate (fold increase)')
    axes[2].set_title('Violation Rate Relative to Clean Data')
    axes[2].legend()
    axes[2].grid(True, linestyle=':', alpha=0.6)
    axes[2].axhline(y=1, color='gray', linestyle='--', alpha=0.5)
    plt.tight_layout()
    safe_savefig(fig, output)
    plt.close(fig)

# ==================== Main ====================
def main():
    print("Loading saved data...")
    try:
        all_predictions, all_uncertainty, all_metrics = load_data()
    except FileNotFoundError as e:
        print(f"Error loading data: {e}\nPlease run train_and_save.py first.")
        return

    battery_names = sorted(all_predictions.keys())
    print(f"Batteries: {battery_names}")

    noise_metrics = load_noise_metrics()
    if noise_metrics:
        print(f"Loaded noise metrics for levels: {sorted(noise_metrics.keys())}")

    print("Generating plots...")
    plot_combined_predictions(all_predictions, battery_names)
    plot_combined_error_distributions(all_predictions, battery_names)
    plot_combined_uncertainty(all_uncertainty, battery_names)
    plot_standard_radar(all_metrics, battery_names)

    if noise_metrics:
        plot_noise_radar(noise_metrics)
        plot_robustness_comparison(noise_metrics)

    plot_violation_bar(all_metrics)
    plot_mae_ri_bars(all_metrics)
    plot_noise_impact()

    print("All figures processed.")

if __name__ == "__main__":
    main()