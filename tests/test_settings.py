from vhlookup_core.settings import SettingsStore


def test_mapping_templates_store_nested_workflow_settings(tmp_path):
    store = SettingsStore(tmp_path / "settings.sqlite3")
    payload = {"mapping": {"사번": "직원번호"}, "key_columns": ["사번"]}

    store.save_mapping_template("diff:monthly", payload)

    assert store.list_mapping_templates("diff:") == ["diff:monthly"]
    assert store.load_mapping_template("diff:monthly") == payload
