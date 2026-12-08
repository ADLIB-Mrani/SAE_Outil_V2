"""Vrai navigateur Chromium et vrais fichiers XLSX fictifs, sans données client."""
from io import BytesIO
from pathlib import Path
import os
import re
import subprocess
import sys
import tempfile
import time
import urllib.request

import pandas as pd
from playwright.sync_api import sync_playwright, expect

ROOT = Path(__file__).resolve().parents[1]

def fixtures(directory):
    first = directory / "source1_fictive.xlsx"
    second = directory / "source2_fictive.xlsx"
    with pd.ExcelWriter(first, engine="openpyxl") as writer:
        pd.DataFrame({"id_repondant": range(120), "Q1": [1,2,3]*40,
                      "Q2": ["Oui","Non"]*60}).to_excel(writer, sheet_name="DATA", index=False)
        pd.DataFrame({"code":["[id_repondant]","1","[Q1]","1","2","3"],
                      "label":["","Identifiant","","Alpha","Beta","Gamma"]}).to_excel(writer,sheet_name="PLAN",index=False)
    data = {f"Q{i}": [f"Quelle est votre préférence pour la question {i} ?"] +
            ["Oui","Non"]*60 for i in range(1,13)}
    data["WEIGHT"] = ["Coefficient de redressement"] + [1.5]*120
    pd.DataFrame(data).to_excel(second,index=False)
    return first, second

def main():
    with tempfile.TemporaryDirectory() as tmp:
        first, second = fixtures(Path(tmp))
        env = dict(os.environ, SAE_ALLOW_UPLOAD="1", SAE_PUBLIC_DEMO="1",
                   SAE_LOCAL_PERSIST="0", SAE_APPWRITE_SETTINGS="0")
        proc = subprocess.Popen([sys.executable,"-m","streamlit","run","streamlit_app.py",
                                 "--server.headless","true","--server.port","8765",
                                 "--browser.gatherUsageStats","false"],cwd=ROOT,env=env)
        try:
            for _ in range(60):
                try:
                    urllib.request.urlopen("http://127.0.0.1:8765/_stcore/health",timeout=2).close()
                    break
                except OSError:
                    time.sleep(1)
            else:
                raise RuntimeError("Streamlit ne démarre pas")
            with sync_playwright() as pw:
                browser = pw.chromium.launch(headless=True)
                for path in (first,second):
                    page = browser.new_page(accept_downloads=True)
                    page.set_default_timeout(60000)
                    page.goto("http://127.0.0.1:8765")
                    page.get_by_test_id("stFileUploader").first.locator("input[type=file]").set_input_files(str(path))
                    page.get_by_text("Je confirme utiliser des données fictives",exact=False).click()
                    button=page.get_by_role("button",name="Importer & contrôler")
                    expect(button).to_be_enabled()
                    button.click()
                    expect(page.get_by_text("Import terminé :",exact=False)).to_be_visible(timeout=90000)
                    # Attendre le rendu de chaque page, pas seulement le clic du radio.
                    for name, heading in (
                        ("Regroupements", "Regrouper les modalités."),
                        ("Cibles d’analyse", "Définir vos cibles."),
                        ("Tableaux & tests", "Visualiser, comparer, tester."),
                        ("Sauvegarde", "Enregistrer votre travail."),
                    ):
                        page.get_by_text(re.compile(r"^0[2-5]\s+"+re.escape(name)+r"$")).click()
                        expect(page.get_by_text(heading, exact=True)).to_be_visible()
                        expect(page.get_by_test_id("stException")).to_have_count(0)
                    page.get_by_text(re.compile(r"^04\s+Tableaux & tests$")).click()
                    expect(page.get_by_text("Visualiser, comparer, tester.", exact=True)).to_be_visible()
                    expect(page.get_by_role("button", name="Générer le tableau")).to_be_visible()
                    # Sélection explicite : ne pas cliquer l'option transitoire « No results ».
                    questions=page.get_by_role("combobox",name="Questions affichées en lignes")
                    questions.click()
                    questions.fill("Q1")
                    option=page.get_by_role("option",name=re.compile(r"\[Q1\]$"))
                    expect(option).to_be_visible(timeout=15000)
                    option.click()
                    page.keyboard.press("Escape")
                    expect(page.get_by_role("button",name="Générer le tableau")).to_be_visible(timeout=15000)
                    page.get_by_role("button",name="Générer le tableau").click()
                    expect(page.get_by_role("button",name=re.compile("Télécharger le tableau Excel"))).to_be_visible()
                    with page.expect_download() as download:
                        page.get_by_role("button",name=re.compile("Télécharger le tableau Excel")).click()
                    assert download.value.suggested_filename.endswith(".xlsx")
                    expect(page.get_by_test_id("stException")).to_have_count(0)
                    print("RECETTE CHROMIUM OK:",path.name,flush=True)
                    page.close()
                browser.close()
        finally:
            proc.terminate()
            proc.wait(timeout=15)

if __name__=="__main__":
    main()
