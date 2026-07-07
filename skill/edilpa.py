import csv
import requests

URL = "http://127.0.0.1:5000/ajouter_membre"

def ajouter_membre():
    nom = input("Nom complet: ")
    tel = input("Téléphone: ")
    ministere = input("Ministère: ")
    membre = {"nom": nom, "tel": tel, "ministere": ministere}
    response = requests.post(URL, json=membre)
    print("✅ Ajout:", response.text)

def importer_csv():
    fichier = input("Nom du fichier CSV: ")
    with open(fichier, newline="") as f:
        reader = csv.DictReader(f)
        for row in reader:
            membre = {
                "nom": row["nom"],
                "tel": row["tel"],
                "ministere": row["ministere"]
            }
            response = requests.post(URL, json=membre)
            print(f"✅ {row['nom']} ajouté")

def menu():
    while True:
        print("\n=== Gestion EDILPA ===")
        print("1. Ajouter un membre")
        print("2. Importer depuis CSV")
        print("3. Quitter")
        choix = input("Choix: ")

        if choix == "1":
            ajouter_membre()
        elif choix == "2":
            importer_csv()
        elif choix == "3":
            print("👋 Fin du programme")
            break
        else:
            print("❌ Choix invalide")

if __name__ == "__main__":
    menu()
