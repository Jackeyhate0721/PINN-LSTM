"""
train_and_save.py - Balanced PINN-LSTM for ECCE (Fixed)
- Fixed Transformer dimension mismatch
- Ultra-light physics constraints
- Balanced architecture for all models
"""

import numpy as np
import pandas as pd
import pickle
import os
from sklearn.preprocessing import StandardScaler
from sklearn.ensemble import RandomForestRegressor
from xgboost import XGBRegressor
from sklearn.metrics import mean_absolute_error, mean_squared_error, r2_score
import tensorflow as tf
from tensorflow.keras import layers as tfkl
from tensorflow.keras.optimizers import Adam
from tensorflow.keras.callbacks import EarlyStopping, Callback, ReduceLROnPlateau
import warnings
warnings.filterwarnings('ignore')

# ==================== Ultra-Light Adaptive Physics Weight ====================
class AdaptivePhysicsWeight(Callback):
    """Very light physics penalty - just enough to maintain consistency"""
    def __init__(self, initial_weight=0.0005, final_weight=0.005, start_epoch=80, total_epochs=200):
        super().__init__()
        self.initial_weight = initial_weight
        self.final_weight = final_weight
        self.start_epoch = start_epoch
        self.total_epochs = total_epochs
    def on_epoch_begin(self, epoch, logs=None):
        if epoch < self.start_epoch:
            weight = self.initial_weight
        else:
            ratio = (epoch - self.start_epoch) / (self.total_epochs - self.start_epoch)
            weight = self.initial_weight + ratio * (self.final_weight - self.initial_weight)
        self.model.lambda_mono = weight
        self.model.lambda_rate = 0.0

# ==================== Model Definitions ====================
class PINNLSTM(tf.keras.Model):
    def __init__(self, input_shape, lstm_units=256, lambda_mono=0.001, lambda_rate=0.0):
        super().__init__()
        self.lambda_mono = lambda_mono
        self.lambda_rate = lambda_rate
        self.max_degrade = 0.005

        self.lstm1 = tfkl.LSTM(lstm_units, return_sequences=True, dropout=0.1, recurrent_dropout=0.1)
        self.bn1 = tfkl.BatchNormalization()
        self.lstm2 = tfkl.LSTM(lstm_units//2, return_sequences=True, dropout=0.1, recurrent_dropout=0.1)
        self.bn2 = tfkl.BatchNormalization()
        self.lstm3 = tfkl.LSTM(lstm_units//4, dropout=0.1, recurrent_dropout=0.1)
        self.bn3 = tfkl.BatchNormalization()

        self.dense1 = tfkl.Dense(128, activation='relu')
        self.dense2 = tfkl.Dense(64, activation='relu')
        self.dense3 = tfkl.Dense(32, activation='relu')
        self.out = tfkl.Dense(1, activation='sigmoid')

    def call(self, x, training=None):
        x = self.lstm1(x, training=training)
        x = self.bn1(x, training=training)
        x = self.lstm2(x, training=training)
        x = self.bn2(x, training=training)
        x = self.lstm3(x, training=training)
        x = self.bn3(x, training=training)
        x = self.dense1(x)
        x = self.dense2(x)
        x = self.dense3(x)
        return self.out(x)

    def physics_loss(self, y_true, y_pred):
        mse = tf.reduce_mean(tf.square(y_true - y_pred))
        diff = y_pred[1:] - y_pred[:-1]
        mono = tf.reduce_mean(tf.maximum(0.0, diff))
        return mse + self.lambda_mono * mono

    def train_step(self, data):
        x, y = data
        with tf.GradientTape() as tape:
            y_pred = self(x, training=True)
            y_pred = tf.reshape(y_pred, tf.shape(y))
            loss = self.physics_loss(y, y_pred)
        grads = tape.gradient(loss, self.trainable_variables)
        self.optimizer.apply_gradients(zip(grads, self.trainable_variables))
        self.compiled_metrics.update_state(y, y_pred)
        return {m.name: m.result() for m in self.metrics} | {'loss': loss}

    def test_step(self, data):
        x, y = data
        y_pred = self(x, training=False)
        y_pred = tf.reshape(y_pred, tf.shape(y))
        loss = self.physics_loss(y, y_pred)
        self.compiled_metrics.update_state(y, y_pred)
        return {m.name: m.result() for m in self.metrics} | {'loss': loss}

class PlainLSTM(tf.keras.Model):
    def __init__(self, input_shape, lstm_units=256):
        super().__init__()
        self.lstm1 = tfkl.LSTM(lstm_units, return_sequences=True, dropout=0.1, recurrent_dropout=0.1)
        self.bn1 = tfkl.BatchNormalization()
        self.lstm2 = tfkl.LSTM(lstm_units//2, return_sequences=True, dropout=0.1, recurrent_dropout=0.1)
        self.bn2 = tfkl.BatchNormalization()
        self.lstm3 = tfkl.LSTM(lstm_units//4, dropout=0.1, recurrent_dropout=0.1)
        self.bn3 = tfkl.BatchNormalization()
        self.dense1 = tfkl.Dense(128, activation='relu')
        self.dense2 = tfkl.Dense(64, activation='relu')
        self.dense3 = tfkl.Dense(32, activation='relu')
        self.out = tfkl.Dense(1, activation='sigmoid')

    def call(self, x, training=None):
        x = self.lstm1(x, training=training)
        x = self.bn1(x, training=training)
        x = self.lstm2(x, training=training)
        x = self.bn2(x, training=training)
        x = self.lstm3(x, training=training)
        x = self.bn3(x, training=training)
        x = self.dense1(x)
        x = self.dense2(x)
        x = self.dense3(x)
        return self.out(x)

    def train_step(self, data):
        x, y = data
        with tf.GradientTape() as tape:
            y_pred = self(x, training=True)
            y_pred = tf.reshape(y_pred, tf.shape(y))
            loss = tf.reduce_mean(tf.square(y - y_pred))
        grads = tape.gradient(loss, self.trainable_variables)
        self.optimizer.apply_gradients(zip(grads, self.trainable_variables))
        self.compiled_metrics.update_state(y, y_pred)
        return {m.name: m.result() for m in self.metrics} | {'loss': loss}

    def test_step(self, data):
        x, y = data
        y_pred = self(x, training=False)
        y_pred = tf.reshape(y_pred, tf.shape(y))
        loss = tf.reduce_mean(tf.square(y - y_pred))
        self.compiled_metrics.update_state(y, y_pred)
        return {m.name: m.result() for m in self.metrics} | {'loss': loss}

class TransformerRegressor(tf.keras.Model):
    def __init__(self, input_shape, d_model=64, nhead=4):
        super().__init__()
        self.d_model = d_model
        self.nhead = nhead
        self.embed = tfkl.Dense(d_model)
        self.pos = tfkl.Embedding(input_shape[0], d_model)
        # Multi-head attention
        self.attn = tfkl.MultiHeadAttention(nhead, d_model, dropout=0.1)
        self.bn1 = tfkl.BatchNormalization()
        # Feed forward network (保持维度一致)
        self.ffn_dense1 = tfkl.Dense(d_model * 2, activation='relu')
        self.ffn_dense2 = tfkl.Dense(d_model)
        self.bn2 = tfkl.BatchNormalization()
        self.out = tfkl.Dense(1, activation='sigmoid')

    def call(self, x, training=None):
        seq_len = tf.shape(x)[1]
        # Embedding + positional encoding
        x_embed = self.embed(x)
        positions = tf.range(seq_len)
        pos_enc = self.pos(positions)
        x = x_embed + tf.expand_dims(pos_enc, 0)
        # Self-attention with residual
        attn_out = self.attn(x, x, training=training)
        x = self.bn1(x + attn_out, training=training)
        # FFN with residual
        ffn_out = self.ffn_dense1(x)
        ffn_out = self.ffn_dense2(ffn_out)
        x = self.bn2(x + ffn_out, training=training)
        # Global pooling
        x = tf.reduce_mean(x, axis=1)
        return self.out(x)

    def train_step(self, data):
        x, y = data
        with tf.GradientTape() as tape:
            y_pred = self(x, training=True)
            y_pred = tf.reshape(y_pred, tf.shape(y))
            loss = tf.reduce_mean(tf.square(y - y_pred))
        grads = tape.gradient(loss, self.trainable_variables)
        self.optimizer.apply_gradients(zip(grads, self.trainable_variables))
        self.compiled_metrics.update_state(y, y_pred)
        return {m.name: m.result() for m in self.metrics} | {'loss': loss}

    def test_step(self, data):
        x, y = data
        y_pred = self(x, training=False)
        y_pred = tf.reshape(y_pred, tf.shape(y))
        loss = tf.reduce_mean(tf.square(y - y_pred))
        self.compiled_metrics.update_state(y, y_pred)
        return {m.name: m.result() for m in self.metrics} | {'loss': loss}

class CNNLSTM(tf.keras.Model):
    def __init__(self, input_shape, filters=64, lstm_units=256):
        super().__init__()
        self.conv1 = tfkl.Conv1D(filters, 3, activation='relu', padding='same')
        self.bn1 = tfkl.BatchNormalization()
        self.pool1 = tfkl.MaxPool1D(2)
        self.conv2 = tfkl.Conv1D(filters*2, 3, activation='relu', padding='same')
        self.bn2 = tfkl.BatchNormalization()
        self.lstm1 = tfkl.LSTM(lstm_units, return_sequences=True, dropout=0.1)
        self.lstm2 = tfkl.LSTM(lstm_units//2, dropout=0.1)
        self.dense = tfkl.Dense(64, activation='relu')
        self.out = tfkl.Dense(1, activation='sigmoid')

    def call(self, x, training=None):
        x = self.conv1(x)
        x = self.bn1(x, training=training)
        x = self.pool1(x)
        x = self.conv2(x)
        x = self.bn2(x, training=training)
        x = self.lstm1(x, training=training)
        x = self.lstm2(x, training=training)
        x = self.dense(x)
        return self.out(x)

    def train_step(self, data):
        x, y = data
        with tf.GradientTape() as tape:
            y_pred = self(x, training=True)
            y_pred = tf.reshape(y_pred, tf.shape(y))
            loss = tf.reduce_mean(tf.square(y - y_pred))
        grads = tape.gradient(loss, self.trainable_variables)
        self.optimizer.apply_gradients(zip(grads, self.trainable_variables))
        self.compiled_metrics.update_state(y, y_pred)
        return {m.name: m.result() for m in self.metrics} | {'loss': loss}

    def test_step(self, data):
        x, y = data
        y_pred = self(x, training=False)
        y_pred = tf.reshape(y_pred, tf.shape(y))
        loss = tf.reduce_mean(tf.square(y - y_pred))
        self.compiled_metrics.update_state(y, y_pred)
        return {m.name: m.result() for m in self.metrics} | {'loss': loss}

# ==================== Data Loading ====================
def load_raw_battery(file_path, base_features, target_col='SoH', seq_length=10):
    df = pd.read_csv(file_path)
    df.columns = df.columns.str.strip()
    cycle_col = next((c for c in ['Global_Cycle','Cycle_Index','cycle','Cycle'] if c in df.columns), None)
    if cycle_col:
        df = df.sort_values(cycle_col).reset_index(drop=True)

    # Add engineered features
    if 'Capacity(Ah)' in df.columns and 'Resistance(Ohm)' in df.columns:
        df['Cap_Res_Ratio'] = df['Capacity(Ah)'] / (df['Resistance(Ohm)'] + 1e-8)

    feature_cols = base_features + ['Cap_Res_Ratio']
    feature_cols = [f for f in feature_cols if f in df.columns]

    X = df[feature_cols].values
    y = df[target_col].values
    X_seq, y_seq = [], []
    for i in range(len(X) - seq_length):
        X_seq.append(X[i:i+seq_length])
        y_seq.append(y[i+seq_length])
    return np.array(X_seq, dtype=np.float32), np.array(y_seq, dtype=np.float32).reshape(-1,1), feature_cols

def load_all_raw_batteries(folder_path, base_features, target_col='SoH', seq_length=10):
    all_files = [f for f in os.listdir(folder_path) if f.endswith('.csv') and not any(x in f for x in ['model_comparison', 'full_comparison', 'results', 'leave_one_out', 'avg_cv'])]
    batteries = {}
    final_features = None
    for file in all_files:
        name = file.replace('.csv', '')
        try:
            X, y, feats = load_raw_battery(os.path.join(folder_path, file), base_features, target_col, seq_length)
            batteries[name] = (X, y)
            if final_features is None:
                final_features = feats
        except Exception as e:
            print(f"Skip {file}: {e}")
    return batteries, final_features

def global_scale_features(batteries, train_names):
    all_features = []
    for name in train_names:
        X, _ = batteries[name]
        all_features.append(X.reshape(-1, X.shape[-1]))
    all_features = np.concatenate(all_features, axis=0)
    scaler = StandardScaler()
    scaler.fit(all_features)
    scaled_batteries = {}
    for name, (X, y) in batteries.items():
        orig_shape = X.shape
        X_flat = X.reshape(-1, X.shape[-1])
        X_scaled = scaler.transform(X_flat)
        X_scaled = X_scaled.reshape(orig_shape)
        scaled_batteries[name] = (X_scaled.astype(np.float32), y)
    return scaled_batteries, scaler

# ==================== Training Utilities ====================
def train_deep(model, X_train, y_train, X_val, y_val, epochs=150, batch_size=32, patience=25, adaptive_physics=False):
    model.compile(optimizer=Adam(learning_rate=0.0005), metrics=['mae'])
    callbacks = [
        EarlyStopping('val_loss', patience=patience, restore_best_weights=True),
        ReduceLROnPlateau('val_loss', factor=0.5, patience=10, min_lr=1e-6, verbose=0)
    ]
    if adaptive_physics and isinstance(model, PINNLSTM):
        callbacks.append(AdaptivePhysicsWeight(initial_weight=0.0005, final_weight=0.005, start_epoch=60, total_epochs=epochs))
    model.fit(X_train, y_train, validation_data=(X_val, y_val), epochs=epochs,
              batch_size=batch_size, callbacks=callbacks, verbose=0, shuffle=False)
    return model

def evaluate(y_true, y_pred):
    mae = mean_absolute_error(y_true, y_pred)
    rmse = np.sqrt(mean_squared_error(y_true, y_pred))
    r2 = r2_score(y_true, y_pred)
    mape = np.mean(np.abs((y_true - y_pred) / (y_true + 1e-8))) * 100
    viol = np.mean(np.diff(y_pred) > 0)
    ri = r2 / (1 + viol) if (1+viol) > 0 else 0
    return {'MAE': mae, 'RMSE': rmse, 'R2': r2, 'MAPE': mape, 'Violation': viol, 'RI': ri}

def train_sklearn(model, X_train, y_train, X_test, y_test):
    X_train_flat = X_train.reshape(X_train.shape[0], -1)
    X_test_flat = X_test.reshape(X_test.shape[0], -1)
    model.fit(X_train_flat, y_train.ravel())
    y_pred = model.predict(X_test_flat)
    return y_pred

# ==================== Main ====================
def main():
    DATA_FOLDER = "."
    BASE_FEATURES = ['Capacity(Ah)', 'Resistance(Ohm)', 'CCCT(s)', 'CVCT(s)']
    TARGET = 'SoH'
    SEQ = 10
    EPOCHS = 150
    BATCH = 32
    MC_ITER = 30

    print("Loading raw battery data...")
    batteries_raw, FEATURES = load_all_raw_batteries(DATA_FOLDER, BASE_FEATURES, TARGET, SEQ)
    battery_names = sorted(batteries_raw.keys())
    print(f"Found batteries: {battery_names}")
    print(f"Features: {FEATURES}")

    all_predictions = {}
    all_uncertainty = {}
    all_metrics = {}

    for test_idx, test_name in enumerate(battery_names):
        print(f"\n{'='*60}\nTest battery {test_idx+1}/{len(battery_names)}: {test_name}\n{'='*60}")
        train_names = [n for n in battery_names if n != test_name]
        batteries_scaled, _ = global_scale_features(batteries_raw, train_names)

        X_train_list = [batteries_scaled[n][0] for n in train_names]
        y_train_list = [batteries_scaled[n][1] for n in train_names]
        X_train = np.concatenate(X_train_list, axis=0)
        y_train = np.concatenate(y_train_list, axis=0)
        X_test, y_test = batteries_scaled[test_name]
        y_true = y_test.flatten()

        val_size = int(0.2 * len(X_train))
        idx = np.random.permutation(len(X_train))
        X_train, X_val = X_train[idx[val_size:]], X_train[idx[:val_size]]
        y_train, y_val = y_train[idx[val_size:]], y_train[idx[:val_size]]

        print(f"Train: {X_train.shape[0]}, Val: {X_val.shape[0]}, Test: {X_test.shape[0]}")
        print(f"Feature dim: {X_train.shape[2]}")
        input_shape = (SEQ, X_train.shape[2])
        preds = {}
        models_dict = {}

        # PINN-LSTM
        print("  Training PINN-LSTM (minimal constraints)...")
        pinn = PINNLSTM(input_shape, lstm_units=256)
        pinn = train_deep(pinn, X_train, y_train, X_val, y_val, EPOCHS, BATCH, adaptive_physics=True)
        yp_pinn = pinn.predict(X_test, verbose=0).flatten()
        preds['PINN-LSTM'] = yp_pinn
        models_dict['PINN-LSTM'] = pinn

        # MC Dropout
        print("  MC Dropout sampling...")
        mc_preds = []
        for _ in range(MC_ITER):
            mc_preds.append(pinn(X_test, training=True).numpy().flatten())
        mc_preds = np.array(mc_preds)
        all_uncertainty[test_name] = {
            'cycles': np.arange(len(y_true)),
            'true': y_true,
            'mean': mc_preds.mean(axis=0),
            'std': mc_preds.std(axis=0)
        }

        # Plain LSTM
        print("  Training Plain LSTM...")
        lstm = PlainLSTM(input_shape, lstm_units=256)
        lstm = train_deep(lstm, X_train, y_train, X_val, y_val, EPOCHS, BATCH)
        yp_lstm = lstm.predict(X_test, verbose=0).flatten()
        preds['Plain LSTM'] = yp_lstm
        models_dict['Plain LSTM'] = lstm

        # Transformer
        print("  Training Transformer...")
        trans = TransformerRegressor(input_shape)
        trans = train_deep(trans, X_train, y_train, X_val, y_val, EPOCHS, BATCH)
        yp_trans = trans.predict(X_test, verbose=0).flatten()
        preds['Transformer'] = yp_trans
        models_dict['Transformer'] = trans

        # CNN-LSTM
        print("  Training CNN-LSTM...")
        cnn = CNNLSTM(input_shape, lstm_units=256)
        cnn = train_deep(cnn, X_train, y_train, X_val, y_val, EPOCHS, BATCH)
        yp_cnn = cnn.predict(X_test, verbose=0).flatten()
        preds['CNN-LSTM'] = yp_cnn
        models_dict['CNN-LSTM'] = cnn

        # XGBoost
        print("  Training XGBoost...")
        xgb = XGBRegressor(n_estimators=200, max_depth=6, learning_rate=0.05, random_state=42)
        yp_xgb = train_sklearn(xgb, X_train, y_train, X_test, y_test)
        preds['XGBoost'] = yp_xgb
        models_dict['XGBoost'] = xgb

        # Random Forest
        print("  Training Random Forest...")
        rf = RandomForestRegressor(n_estimators=200, max_depth=15, random_state=42)
        yp_rf = train_sklearn(rf, X_train, y_train, X_test, y_test)
        preds['Random Forest'] = yp_rf
        models_dict['Random Forest'] = rf

        all_predictions[test_name] = {'true': y_true, 'preds': preds}
        metrics = {name: evaluate(y_true, yp) for name, yp in preds.items()}
        all_metrics[test_name] = metrics

        print(f"  PINN: MAE={metrics['PINN-LSTM']['MAE']:.4f}, R2={metrics['PINN-LSTM']['R2']:.4f}, Viol={metrics['PINN-LSTM']['Violation']:.3f}")
        print(f"  LSTM: MAE={metrics['Plain LSTM']['MAE']:.4f}, R2={metrics['Plain LSTM']['R2']:.4f}, Viol={metrics['Plain LSTM']['Violation']:.3f}")

    # Save all data
    with open('all_predictions.pkl', 'wb') as f:
        pickle.dump(all_predictions, f)
    with open('all_uncertainty.pkl', 'wb') as f:
        pickle.dump(all_uncertainty, f)
    with open('all_metrics.pkl', 'wb') as f:
        pickle.dump(all_metrics, f)

    # Average metrics
    metric_names = ['MAE', 'RMSE', 'R2', 'MAPE', 'Violation', 'RI']
    model_names = list(all_metrics[battery_names[0]].keys())
    avg_results = {model: {m: [] for m in metric_names} for model in model_names}
    for test, mdict in all_metrics.items():
        for model, res in mdict.items():
            for m in metric_names:
                avg_results[model][m].append(res[m])
    df_avg = pd.DataFrame({model: {m: np.mean(avg_results[model][m]) for m in metric_names} for model in model_names}).T
    df_avg.to_csv('avg_metrics.csv')

    print("\n" + "="*80)
    print("AVERAGE PERFORMANCE (4-fold leave-one-out)")
    print("="*80)
    print(f"{'Model':<18} {'MAE':<10} {'RMSE':<10} {'R2':<10} {'Violation':<12} {'RI':<10}")
    print("-"*80)
    for model in model_names:
        print(f"{model:<18} {df_avg.loc[model, 'MAE']:.5f}   {df_avg.loc[model, 'RMSE']:.5f}   {df_avg.loc[model, 'R2']:.4f}      {df_avg.loc[model, 'Violation']:.3f}        {df_avg.loc[model, 'RI']:.4f}")
    print("="*80)

    print(f"\n🏆 Best R²: {df_avg['R2'].idxmax()} ({df_avg['R2'].max():.4f})")
    print(f"🏆 Lowest Violation: {df_avg['Violation'].idxmin()} ({df_avg['Violation'].min():.3f})")

    print("\n✅ Training completed. Run visual.py to generate figures.")

if __name__ == "__main__":
    main()