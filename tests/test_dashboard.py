"""Smoke and unit tests for transfer_dashboard.py (no network, no GUI)."""
import json
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

import transfer_dashboard as td  # noqa: E402

WEIGHTS = {"Approved": 1.0, "In Review": 0.7, "In Progress": 0.4, "Not Started": 0.0, "Blocked": 0.0}


def test_calc_domain_pct_weighted():
    items = [("a", "Approved"), ("b", "In Progress"), ("c", "Not Started"), ("d", "In Review")]
    assert td.calc_domain_pct(items, WEIGHTS) == round((1.0 + 0.4 + 0.0 + 0.7) / 4 * 100, 1)


def test_calc_domain_pct_empty():
    assert td.calc_domain_pct([], WEIGHTS) == 0.0


@pytest.mark.parametrize("pct,label", [(100, "ON TRACK"), (80, "ON TRACK"), (79.9, "AT RISK"),
                                       (50, "AT RISK"), (49.9, "BEHIND"), (0, "BEHIND")])
def test_traffic_light_thresholds(pct, label):
    assert td.traffic_light(pct)[0] == label


def test_config_loads_and_weights_sum_to_one():
    cfg = td.load_config(str(ROOT / "config.yaml"))
    assert abs(sum(cfg["domain_weights"].values()) - 1.0) < 1e-9
    for sheet, key in cfg["domain_key_map"].items():
        assert key in cfg["domain_weights"]
        assert sheet in cfg["domains"]


def test_apply_status_overrides(tmp_path):
    domains = {"DMR Documentation": [("UDI GUDID update", "Not Started"), ("Other", "Approved")]}
    f = tmp_path / "o.json"
    f.write_text(json.dumps({"_comment": "x", "DMR Documentation": {"UDI GUDID update": "In Progress"}}))
    out = td.apply_status_overrides(domains, str(f))
    assert out["DMR Documentation"] == [("UDI GUDID update", "In Progress"), ("Other", "Approved")]


def test_cli_generates_workbook(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)  # change_log.json is written to the CWD
    out = tmp_path / "out.xlsx"
    monkeypatch.setattr(sys, "argv", ["transfer_dashboard.py", "--config", str(ROOT / "config.yaml"),
                                      "--output", str(out), "--no-pdf"])
    td.main()
    assert out.exists()
    assert (tmp_path / "change_log.json").exists()
