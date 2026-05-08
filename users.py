  import pandas as pd
  from playwright.sync_api import sync_playwright, TimeoutError                                                                                                                                                    
  FICHIER_EXCEL = "utilisateurs.xlsx"                                                                                                                                                                                URL_PLATEFORME = "https://TON_URL_ICI"  # <- ADAPTER

  # Si login requis
  LOGIN_URL = "https://TON_URL_ICI/login"  # <- ADAPTER ou supprimer
  EMAIL_ADMIN = "ton@email.com"            # <- ADAPTER ou supprimer
  MOT_DE_PASSE = "ton_mot_de_passe"        # <- ADAPTER ou supprimer


  def login(page):
      page.goto(LOGIN_URL)
      page.fill("#email", EMAIL_ADMIN)      # <- ADAPTER (inspecter le champ email)
      page.fill("#password", MOT_DE_PASSE)  # <- ADAPTER (inspecter le champ mot de passe)
      page.click("button[type='submit']")   # <- ADAPTER si nécessaire
      page.wait_for_load_state("networkidle")


  def creer_utilisateur(page, row):
      # 1. Ouvrir le popup
      page.click("text=Ajouter")            # <- ADAPTER (texte exact du bouton)
      page.wait_for_selector("#nom")        # <- ADAPTER (attendre que le popup s'ouvre)

      # 2. Remplir les champs
      page.fill("#nom", str(row["Nom"]))                        # <- ADAPTER
      page.fill("#prenom", str(row["Prenom"]))                  # <- ADAPTER
      page.fill("#matricule", str(row["Matricul"]))             # <- ADAPTER
      page.fill("#email", str(row["Email"]))                    # <- ADAPTER
      page.fill("#telephone", str(row["Numero telephone"]))     # <- ADAPTER

      # 3. Soumettre
      page.click("button[type='submit']")   # <- ADAPTER si nécessaire
      page.wait_for_timeout(1500)           # attendre fermeture du popup


  def main():
      df = pd.read_excel(FICHIER_EXCEL)
      total = len(df)
      succes = 0
      echecs = []

      with sync_playwright() as p:
          browser = p.chromium.launch(headless=False)  # mettre True pour lancer sans fenêtre
          page = browser.new_page()

          # Connexion
          login(page)

          # Aller sur la page des utilisateurs
          page.goto(URL_PLATEFORME)
          page.wait_for_load_state("networkidle")

          for index, row in df.iterrows():
              try:
                  print(f"[{index+1}/{total}] Création de {row['Prenom']} {row['Nom']}...")
                  creer_utilisateur(page, row)
                  succes += 1
                  print(f"  OK")
              except TimeoutError:
                  print(f"  ECHEC - Timeout (popup pas apparu ou champ introuvable)")
                  echecs.append(index + 1)
              except Exception as e:
                  print(f"  ECHEC - {e}")
                  echecs.append(index + 1)

          browser.close()

      print(f"\n--- Résultat ---")
      print(f"Succès  : {succes}/{total}")
      if echecs:
          print(f"Echecs  : lignes {echecs}")


  if __name__ == "__main__":
      main()
