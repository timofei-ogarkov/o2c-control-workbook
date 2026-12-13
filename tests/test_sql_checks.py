import pytest

import sql_checks
from helpers import MUTATIONS, mutated_copy


def test_all_ten_controls_pass_in_sqlite(data_dir):
    results = sql_checks.controls(sql_checks.load(data_dir))
    assert len(results) == 10
    failed = [c["name"] for c in results if not c["passed"]]
    assert failed == []


def test_rollforward_identity_holds(data_dir):
    rf = sql_checks.rollforward(sql_checks.load(data_dir))
    closing = rf["opening"] + rf["invoiced"] - rf["paid"] - rf["credited"]
    assert closing == pytest.approx(rf["closing_per_ledger"], abs=0.005)
    assert rf["opening"] > 0 and rf["invoiced"] > 0 and rf["paid"] > 0


def test_aging_buckets_add_up_to_total_open(data_dir):
    s = sql_checks.summary(sql_checks.load(data_dir))
    assert sum(s["buckets"].values()) == pytest.approx(s["total_open_eur"], abs=0.005)
    assert all(v > 0 for v in s["buckets"].values())  # every bucket is populated


@pytest.mark.parametrize("mutation", sorted(MUTATIONS))
def test_broken_data_makes_the_right_control_fail(data_dir, tmp_path, mutation):
    broken, control = mutated_copy(data_dir, tmp_path / "data", mutation)
    results = sql_checks.controls(sql_checks.load(broken))
    assert not results[control - 1]["passed"], f"control {control} should fail for {mutation}"
