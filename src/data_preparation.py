"""Prepare features for modeling (imputation, scaling, and related transforms)."""

import pandas as pd


def prepare_data(train_df: pd.DataFrame, test_df: pd.DataFrame):
    """Run data-preparation steps for the model.

    Imputation and scaling happen inside shortlist/optimize pipelines so they
    are learned on training folds only. This step currently returns None.
    """
    print("Preparing data... skipped (returns None).")
    return None
