import pytest
import web.gridpaste as mod

CASES = [
    ("gps_cell_split", (1,)),
    ("gps_bounds_check", (1,)),
    ("gps_batch_recalc", (1,)),
    ("gps_type_infer", (1,)),
    ("gps_undo_block", (1,)),
    ("gps_overwrite_prompt", (1,)),
    ("load_gridpaste", (1,)),
    ("build_gridpaste", (1,)),
    ("render_gridpaste", (1,)),
    ("validate_gridpaste", (1,)),
    ("metrics_gridpaste", (1,)),
    ("audit_gridpaste", (1,)),
    ("fallback_gridpaste", (1,)),
    ("determinism_gridpaste", (1,)),
    ("replay_gridpaste", (1,)),
]

@pytest.mark.parametrize("fn_name,args", CASES)
def test_contract(fn_name, args):
    fn = getattr(mod, fn_name)
    assert fn(*args) is not None
