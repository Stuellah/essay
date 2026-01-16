# create_db_simple.py
import os
import pyodbc

def creer_base_simple():
    """Créer une base Access simple avec les tables nécessaires"""
    
    # Chemin de la base
    db_path = r"C:\GestionCommerce\simple_commerce.accdb"
    dossier = os.path.dirname(db_path)
    
    # Créer le dossier
    if not os.path.exists(dossier):
        os.makedirs(dossier)
    
    print(f"Création de la base: {db_path}")
    
    try:
        # Chaîne de connexion
        conn_str = (
            r'DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};'
            rf'DBQ={db_path};'
        )
        
        # Essayer de se connecter (créera le fichier si nécessaire)
        conn = pyodbc.connect(conn_str)
        cursor = conn.cursor()
        
        # Créer les tables (simplifiées)
        tables = [
            # Clients
            """CREATE TABLE Clients (
                id_client AUTOINCREMENT PRIMARY KEY,
                nom TEXT(100),
                prenom TEXT(100),
                telephone TEXT(20)
            )""",
            
            # Produits
            """CREATE TABLE Produits (
                id_produit AUTOINCREMENT PRIMARY KEY,
                designation TEXT(200),
                prix_ht CURRENCY,
                tva DOUBLE,
                stock INTEGER
            )""",
            
            # Factures
            """CREATE TABLE Factures (
                id_facture AUTOINCREMENT PRIMARY KEY,
                id_client INTEGER,
                date_facture DATETIME,
                total_ht CURRENCY,
                total_ttc CURRENCY
            )""",
            
            # Lignes_Facture
            """CREATE TABLE Lignes_Facture (
                id_ligne AUTOINCREMENT PRIMARY KEY,
                id_facture INTEGER,
                id_produit INTEGER,
                quantite INTEGER,
                prix_unitaire_ht CURRENCY
            )"""
        ]
        
        # Exécuter chaque création de table
        for i, table_sql in enumerate(tables, 1):
            try:
                cursor.execute(table_sql)
                print(f"✓ Table {i}/4 créée")
            except Exception as e:
                print(f"⚠ Table {i}: {str(e)[:50]}")
        
        conn.commit()
        
        # Ajouter quelques données de test
        print("\nAjout de données de test...")
        
        # Clients
        cursor.execute("INSERT INTO Clients (nom, prenom, telephone) VALUES (?, ?, ?)",
                      ("TEST", "Client", "01 23 45 67 89"))
        
        # Produits
        cursor.execute("INSERT INTO Produits (designation, prix_ht, tva, stock) VALUES (?, ?, ?, ?)",
                      ("Produit Test 1", 100.0, 20.0, 50))
        cursor.execute("INSERT INTO Produits (designation, prix_ht, tva, stock) VALUES (?, ?, ?, ?)",
                      ("Produit Test 2", 50.0, 10.0, 100))
        
        conn.commit()
        
        # Vérifier
        cursor.execute("SELECT COUNT(*) FROM Clients")
        nb_clients = cursor.fetchone()[0]
        
        cursor.execute("SELECT COUNT(*) FROM Produits")
        nb_produits = cursor.fetchone()[0]
        
        print(f"\n✓ Base créée avec succès!")
        print(f"   {nb_clients} client(s)")
        print(f"   {nb_produits} produit(s)")
        
        cursor.close()
        conn.close()
        
        return True
        
    except Exception as e:
        print(f"✗ Erreur: {e}")
        print("\nAssurez-vous que:")
        print("1. Le pilote Access ODBC est installé")
        print("2. Vous avez les droits d'écriture sur C:\\")
        print("3. Vous utilisez Python 32-bit si Access est 32-bit (ou vice-versa)")
        return False

if __name__ == "__main__":
    creer_base_simple()