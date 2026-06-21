from lib.register_e2e_expectations import evaluate_register_e2e


def _sample_report(*, registration_pass: bool, live: bool, word_registered: bool, addin_loaded: bool) -> dict:
    return {
        "env_name": "word64_register_e2e",
        "pass": registration_pass and addin_loaded,
        "layers": [
            {
                "name": "host_probe",
                "payload": {
                    "pass": True,
                    "word": {"installed": True, "bitness": "64"},
                },
            },
            {
                "name": "registration",
                "payload": {
                    "pass": registration_pass,
                    "cases": [
                        {
                            "case_id": "AC-REG-E2E-01",
                            "execution_intent": "Live" if live else "PreviewOnly",
                            "word_register_success": word_registered,
                            "pass": word_registered,
                        }
                    ],
                },
            },
            {
                "name": "verify_registration",
                "payload": {
                    "pass": word_registered,
                    "word_registry_ok": word_registered,
                },
            },
            {
                "name": "smoke",
                "payload": {
                    "pass": addin_loaded,
                    "mode": "com_load",
                    "word": {"addin_loaded": addin_loaded, "launched": True},
                },
            },
        ],
    }


def test_evaluate_register_e2e_ac_reg_e2e_01_passes_when_live_register_and_addin_loaded():
    report = _sample_report(
        registration_pass=True,
        live=True,
        word_registered=True,
        addin_loaded=True,
    )

    outcome = evaluate_register_e2e("AC-REG-E2E-01", report)

    assert outcome["pass"] is True
    assert outcome["word_register_success"] is True
    assert outcome["addin_loaded"] is True
    assert outcome["execution_intent"] == "Live"


def test_evaluate_register_e2e_ac_reg_e2e_01_fails_when_preview_only():
    report = _sample_report(
        registration_pass=True,
        live=False,
        word_registered=True,
        addin_loaded=True,
    )

    outcome = evaluate_register_e2e("AC-REG-E2E-01", report)

    assert outcome["pass"] is False
    assert any("Live" in detail for detail in outcome["details"])


def test_evaluate_register_e2e_ac_reg_e2e_01_fails_when_addin_not_loaded():
    report = _sample_report(
        registration_pass=True,
        live=True,
        word_registered=True,
        addin_loaded=False,
    )

    outcome = evaluate_register_e2e("AC-REG-E2E-01", report)

    assert outcome["pass"] is False
    assert any("addin_loaded" in detail for detail in outcome["details"])
