from lib.ribbon_aux_expectations import evaluate_ac_r01_logging


def test_evaluate_ac_r01_passes():
    result = evaluate_ac_r01_logging(
        {
            "pass": True,
            "toggle_steps": [
                {
                    "requested_detailed": False,
                    "requested_benchmark": False,
                    "registry_detailed": False,
                    "registry_benchmark": False,
                    "pass": True,
                },
                {
                    "requested_detailed": True,
                    "requested_benchmark": False,
                    "registry_detailed": True,
                    "registry_benchmark": False,
                    "pass": True,
                },
                {
                    "requested_detailed": True,
                    "requested_benchmark": True,
                    "registry_detailed": True,
                    "registry_benchmark": True,
                    "pass": True,
                },
                {
                    "requested_detailed": False,
                    "requested_benchmark": False,
                    "registry_detailed": False,
                    "registry_benchmark": False,
                    "pass": True,
                },
            ],
        }
    )
    assert result["pass"] is True


def test_evaluate_ac_r01_fails_on_registry_mismatch():
    result = evaluate_ac_r01_logging(
        {
            "pass": True,
            "toggle_steps": [
                {
                    "requested_detailed": True,
                    "requested_benchmark": False,
                    "registry_detailed": False,
                    "registry_benchmark": False,
                    "pass": False,
                },
            ],
        }
    )
    assert result["pass"] is False


def test_evaluate_ac_r02_about_passes():
    from lib.ribbon_aux_expectations import evaluate_ac_r02_about

    result = evaluate_ac_r02_about(
        {
            "pass": True,
            "expected_version": "1.3.3",
            "about_dialog_text": "WordTools v1.3.3\n\nbatch insert",
        }
    )
    assert result["pass"] is True


def test_evaluate_ac_cfg01_passes():
    from lib.ribbon_aux_expectations import evaluate_ac_cfg01_config_echo

    result = evaluate_ac_cfg01_config_echo(
        {
            "pass": True,
            "form_reopened": True,
            "saved_folder_path": r"C:\images\test2",
            "peek_folder_path": r"C:\images\test2",
            "peek_include_root_images": True,
            "peek_include_subfolder_images": False,
        }
    )
    assert result["pass"] is True
