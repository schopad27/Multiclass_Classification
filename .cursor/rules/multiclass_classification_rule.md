# Multiclass Classification Agent Rules

## Goal
Generate or refactor modular Python classification code for multiclass targets (3+ classes) matching the existing `src/` project structure.

## Architectural Conventions
1. **Target Encoding**: Dynamically detect `n_classes = len(np.unique(y))` and use `LabelEncoder`.
2. **Out-of-Fold (OOF) Matrix**: Store probabilities as a 2D array of shape `(n_samples, n_classes)` instead of a 1D vector (`model.predict_proba(X)`).
3. **Metrics**:
   - Calculate multi-class Log Loss (`log_loss`).
   - Use `roc_auc_score` with `multi_class="ovr"` and `average="macro"`.
   - Calculate `macro` and `weighted` F1, Precision, and Recall.
   - Use `np.argmax(scores, axis=1)` for class predictions instead of binary thresholding (`thr=0.5`).
4. **Feature Selection**: Replace binary correlation relevance with ANOVA F-score (`f_classif`) or Mutual Information (`mutual_info_classif`).
5. **Model Support**: Ensure scikit-learn / LightGBM / XGBoost specs specify multiclass objectives (e.g., `objective='multiclass'` / `multi:softprob`).
6. **Dynamic Metric Summarization**: Retain the `summarize_folds` pattern using `getattr(fold_df[m], kind)()` to calculate `mean` and `std` across cross-validation folds.
7. **Error Handling**: Maintain exception tracking in a `failed` dictionary formatted as `f"{type(exc).__name__}: {exc}"`.
