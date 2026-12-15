from finance_report.__main__ import main


def test_cli_genere_un_rapport(tmp_path, capsys):
    assert main(["DEMO", "--sortie", str(tmp_path)]) == 0
    assert len(list(tmp_path.glob("Rapport_Financier_DEMO_*.xlsx"))) == 1
    assert "prix cible" in capsys.readouterr().out


def test_cli_reutilise_des_hypotheses(tmp_path, capsys):
    main(["DEMO", "--sortie", str(tmp_path)])
    rapport = next(tmp_path.glob("*.xlsx"))
    assert main(["DEMO", "--sortie", str(tmp_path / "bis"), "--hypotheses", str(rapport)]) == 0


def test_cli_ticker_invalide(tmp_path, capsys):
    assert main(["MC PA", "--sortie", str(tmp_path)]) == 1
    assert "ticker" in capsys.readouterr().err
