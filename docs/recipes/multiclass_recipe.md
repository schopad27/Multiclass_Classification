# Multiclass Classification Code Generation Blueprint

### Input Requirements
- Dataset file path (`data/raw/dataset.csv`)
- Target column name (`target`)
- Task type (`multiclass`)

### Required Pipeline Modules to Produce:
1. `src/data_loader.py`:
   - Load dataset, handle missing target rows.
   - Encode target with `LabelEncoder`.
   - Perform `StratifiedKFold` split.

2. `src/preprocessing.py`:
   - Extend feature planning (`learn_feature_plan`) using `f_classif` or `mutual_info_classif` for multiclass target relevance.
   - Scale numerical columns and one-hot encode categorical features.

3. `src/model.py`:
   - Define baseline models configured for multiclass output:
     - `LogisticRegression(multi_class='multinomial')`
     - `RandomForestClassifier()`
     - `LGBMClassifier(objective='multiclass', num_class=n_classes)`
     - `XGBClassifier(objective='multi:softprob', num_class=n_classes)`

4. `src/evaluate.py`:
   - `cross_validate_one()`: Populate `oof` matrix of shape `(N, K)`.
   - `compute_metrics()`: Return `log_loss`, `accuracy`, `f1_macro`, `roc_auc_ovr`.
   - `summarize_folds()`: Aggregate fold-level stats into mean and std using `getattr`.

5. `main.py`:
   - Orchestrate pipeline execution, run `cross_validate_all`, log error tracking, and save final summary report.
