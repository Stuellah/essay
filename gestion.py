import pyodbc
import datetime
from decimal import Decimal
import os

class GestionCommerce:
    def __init__(self, db_path):
        """Initialisation de la connexion à la base Access"""
        self.db_path = db_path
        self.conn = None
        self.connecter_db()
        
    def connecter_db(self):
        """Établir la connexion à la base Access"""
        try:
            # Pour Access (.accdb)
            conn_str = (
                r'DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};'
                rf'DBQ={self.db_path};'
            )
            self.conn = pyodbc.connect(conn_str)
            self.cursor = self.conn.cursor()
            print("Connexion à la base de données réussie!")
        except Exception as e:
            print(f"Erreur de connexion: {e}")
            raise
    
    def fermer_connexion(self):
        """Fermer la connexion à la base"""
        if self.conn:
            self.conn.close()
            print("Connexion fermée")
    
    # ===== GESTION CLIENTS =====
    
    def ajouter_client(self, nom, prenom, adresse, telephone, email):
        """Ajouter un nouveau client"""
        try:
            query = """
            INSERT INTO Clients (nom, prenom, adresse, telephone, email)
            VALUES (?, ?, ?, ?, ?)
            """
            self.cursor.execute(query, (nom, prenom, adresse, telephone, email))
            self.conn.commit()
            print(f"Client {nom} {prenom} ajouté avec succès!")
            return self.cursor.execute("SELECT @@IDENTITY").fetchone()[0]
        except Exception as e:
            print(f"Erreur: {e}")
            return None
    
    def lister_clients(self):
        """Lister tous les clients"""
        try:
            query = "SELECT * FROM Clients ORDER BY nom"
            self.cursor.execute(query)
            clients = self.cursor.fetchall()
            
            print("\n=== LISTE DES CLIENTS ===")
            print(f"{'ID':<5} {'Nom':<20} {'Prénom':<15} {'Téléphone':<15} {'Email':<30}")
            print("-" * 90)
            
            for client in clients:
                print(f"{client.id_client:<5} {client.nom:<20} {client.prenom:<15} "
                      f"{client.telephone:<15} {client.email:<30}")
            return clients
        except Exception as e:
            print(f"Erreur: {e}")
            return []
    
    # ===== GESTION PRODUITS =====
    
    def ajouter_produit(self, designation, prix_ht, tva=20, stock=0):
        """Ajouter un nouveau produit"""
        try:
            query = """
            INSERT INTO Produits (designation, prix_ht, tva, stock)
            VALUES (?, ?, ?, ?)
            """
            self.cursor.execute(query, (designation, float(prix_ht), float(tva), int(stock)))
            self.conn.commit()
            print(f"Produit '{designation}' ajouté avec succès!")
            return self.cursor.execute("SELECT @@IDENTITY").fetchone()[0]
        except Exception as e:
            print(f"Erreur: {e}")
            return None
    
    def lister_produits(self):
        """Lister tous les produits"""
        try:
            query = """
            SELECT id_produit, designation, prix_ht, tva, stock, 
                   prix_ht * (1 + tva/100) as prix_ttc
            FROM Produits 
            ORDER BY designation
            """
            self.cursor.execute(query)
            produits = self.cursor.fetchall()
            
            print("\n=== LISTE DES PRODUITS ===")
            print(f"{'ID':<5} {'Désignation':<30} {'Prix HT':<10} {'TVA %':<8} "
                  f"{'Prix TTC':<10} {'Stock':<6}")
            print("-" * 80)
            
            for prod in produits:
                print(f"{prod.id_produit:<5} {prod.designation:<30} {prod.prix_ht:<10.2f} "
                      f"{prod.tva:<8.1f} {prod.prix_ttc:<10.2f} {prod.stock:<6}")
            return produits
        except Exception as e:
            print(f"Erreur: {e}")
            return []
    
    def verifier_stock(self, id_produit, quantite):
        """Vérifier si le stock est suffisant"""
        try:
            query = "SELECT stock FROM Produits WHERE id_produit = ?"
            self.cursor.execute(query, (id_produit,))
            result = self.cursor.fetchone()
            
            if result and result.stock >= quantite:
                return True
            return False
        except Exception as e:
            print(f"Erreur: {e}")
            return False
    
    def mettre_a_jour_stock(self, id_produit, quantite):
        """Mettre à jour le stock après vente"""
        try:
            query = "UPDATE Produits SET stock = stock - ? WHERE id_produit = ?"
            self.cursor.execute(query, (quantite, id_produit))
            self.conn.commit()
            return True
        except Exception as e:
            print(f"Erreur de mise à jour stock: {e}")
            return False
    
    # ===== GESTION FACTURES =====
    
    def creer_facture(self, id_client):
        """Créer une nouvelle facture"""
        try:
            date_facture = datetime.datetime.now()
            query = """
            INSERT INTO Factures (id_client, date_facture, total_ht, total_ttc)
            VALUES (?, ?, 0, 0)
            """
            self.cursor.execute(query, (id_client, date_facture))
            self.conn.commit()
            id_facture = self.cursor.execute("SELECT @@IDENTITY").fetchone()[0]
            print(f"Facture #{id_facture} créée pour le client {id_client}")
            return id_facture
        except Exception as e:
            print(f"Erreur création facture: {e}")
            return None
    
    def ajouter_ligne_facture(self, id_facture, id_produit, quantite):
        """Ajouter une ligne à une facture"""
        try:
            # Récupérer le prix du produit
            query_prix = "SELECT prix_ht, tva FROM Produits WHERE id_produit = ?"
            self.cursor.execute(query_prix, (id_produit,))
            produit = self.cursor.fetchone()
            
            if not produit:
                print("Produit non trouvé!")
                return False
            
            prix_unitaire_ht = produit.prix_ht
            
            # Ajouter la ligne
            query = """
            INSERT INTO Lignes_Facture (id_facture, id_produit, quantite, prix_unitaire_ht)
            VALUES (?, ?, ?, ?)
            """
            self.cursor.execute(query, (id_facture, id_produit, quantite, prix_unitaire_ht))
            
            # Mettre à jour les totaux de la facture
            self.mettre_a_jour_total_facture(id_facture)
            
            # Mettre à jour le stock
            self.mettre_a_jour_stock(id_produit, quantite)
            
            self.conn.commit()
            print(f"Ligne ajoutée à la facture #{id_facture}")
            return True
        except Exception as e:
            print(f"Erreur ajout ligne facture: {e}")
            return False
    
    def mettre_a_jour_total_facture(self, id_facture):
        """Recalculer les totaux d'une facture"""
        try:
            # Calculer le total HT
            query_total = """
            SELECT SUM(l.quantite * l.prix_unitaire_ht) as total_ht,
                   SUM(l.quantite * l.prix_unitaire_ht * (1 + p.tva/100)) as total_ttc
            FROM Lignes_Facture l
            JOIN Produits p ON l.id_produit = p.id_produit
            WHERE l.id_facture = ?
            """
            self.cursor.execute(query_total, (id_facture,))
            totals = self.cursor.fetchone()
            
            total_ht = totals.total_ht if totals.total_ht else 0
            total_ttc = totals.total_ttc if totals.total_ttc else 0
            
            # Mettre à jour la facture
            query_update = """
            UPDATE Factures 
            SET total_ht = ?, total_ttc = ?
            WHERE id_facture = ?
            """
            self.cursor.execute(query_update, (float(total_ht), float(total_ttc), id_facture))
            return True
        except Exception as e:
            print(f"Erreur mise à jour total: {e}")
            return False
    
    def generer_facture_html(self, id_facture, fichier_sortie="facture.html"):
        """Générer une facture au format HTML"""
        try:
            # Récupérer les informations de la facture
            query_facture = """
            SELECT f.id_facture, f.date_facture, f.total_ht, f.total_ttc,
                   c.nom, c.prenom, c.adresse, c.telephone, c.email
            FROM Factures f
            JOIN Clients c ON f.id_client = c.id_client
            WHERE f.id_facture = ?
            """
            self.cursor.execute(query_facture, (id_facture,))
            facture = self.cursor.fetchone()
            
            if not facture:
                print("Facture non trouvée!")
                return False
            
            # Récupérer les lignes de la facture
            query_lignes = """
            SELECT l.id_ligne, p.designation, l.quantite, l.prix_unitaire_ht,
                   p.tva, (l.quantite * l.prix_unitaire_ht) as montant_ht,
                   (l.quantite * l.prix_unitaire_ht * (1 + p.tva/100)) as montant_ttc
            FROM Lignes_Facture l
            JOIN Produits p ON l.id_produit = p.id_produit
            WHERE l.id_facture = ?
            """
            self.cursor.execute(query_lignes, (id_facture,))
            lignes = self.cursor.fetchall()
            
            # Générer le HTML
            html = f"""
            <!DOCTYPE html>
            <html>
            <head>
                <meta charset="UTF-8">
                <title>Facture #{facture.id_facture}</title>
                <style>
                    body {{ font-family: Arial, sans-serif; margin: 40px; }}
                    .header {{ display: flex; justify-content: space-between; margin-bottom: 30px; }}
                    .infos {{ border: 1px solid #ccc; padding: 15px; }}
                    table {{ width: 100%; border-collapse: collapse; margin: 20px 0; }}
                    th, td {{ border: 1px solid #ddd; padding: 8px; text-align: left; }}
                    th {{ background-color: #f2f2f2; }}
                    .total {{ text-align: right; font-weight: bold; margin-top: 20px; }}
                    .footer {{ margin-top: 50px; font-size: 0.9em; color: #666; }}
                </style>
            </head>
            <body>
                <div class="header">
                    <div>
                        <h1>FACTURE</h1>
                        <p>N° {facture.id_facture}</p>
                        <p>Date: {facture.date_facture.strftime('%d/%m/%Y')}</p>
                    </div>
                    <div class="infos">
                        <h3>CLIENT</h3>
                        <p>{facture.nom} {facture.prenom}</p>
                        <p>{facture.adresse}</p>
                        <p>Tél: {facture.telephone}</p>
                        <p>Email: {facture.email}</p>
                    </div>
                </div>
                
                <table>
                    <thead>
                        <tr>
                            <th>Produit</th>
                            <th>Quantité</th>
                            <th>Prix HT unitaire</th>
                            <th>TVA %</th>
                            <th>Montant HT</th>
                            <th>Montant TTC</th>
                        </tr>
                    </thead>
                    <tbody>
            """
            
            for ligne in lignes:
                html += f"""
                        <tr>
                            <td>{ligne.designation}</td>
                            <td>{ligne.quantite}</td>
                            <td>{ligne.prix_unitaire_ht:.2f} €</td>
                            <td>{ligne.tva:.1f}%</td>
                            <td>{ligne.montant_ht:.2f} €</td>
                            <td>{ligne.montant_ttc:.2f} €</td>
                        </tr>
                """
            
            html += f"""
                    </tbody>
                </table>
                
                <div class="total">
                    <p>TOTAL HT: {facture.total_ht:.2f} €</p>
                    <p>TOTAL TTC: {facture.total_ttc:.2f} €</p>
                    <p>Montant de la TVA: {(facture.total_ttc - facture.total_ht):.2f} €</p>
                </div>
                
                <div class="footer">
                    <p>Merci de votre confiance !</p>
                    <p>Facture générée le {datetime.datetime.now().strftime('%d/%m/%Y à %H:%M')}</p>
                </div>
            </body>
            </html>
            """
            
            # Écrire le fichier HTML
            with open(fichier_sortie, 'w', encoding='utf-8') as f:
                f.write(html)
            
            print(f"Facture générée: {fichier_sortie}")
            return fichier_sortie
            
        except Exception as e:
            print(f"Erreur génération facture: {e}")
            return False
    
    def lister_factures(self):
        """Lister toutes les factures"""
        try:
            query = """
            SELECT f.id_facture, f.date_facture, c.nom, c.prenom, 
                   f.total_ht, f.total_ttc
            FROM Factures f
            JOIN Clients c ON f.id_client = c.id_client
            ORDER BY f.date_facture DESC
            """
            self.cursor.execute(query)
            factures = self.cursor.fetchall()
            
            print("\n=== LISTE DES FACTURES ===")
            print(f"{'N°':<6} {'Date':<12} {'Client':<30} {'Total HT':<10} {'Total TTC':<10}")
            print("-" * 80)
            
            for fact in factures:
                print(f"{fact.id_facture:<6} {fact.date_facture.strftime('%d/%m/%Y'):<12} "
                      f"{fact.nom} {fact.prenom:<20} {fact.total_ht:<10.2f} {fact.total_ttc:<10.2f}")
            return factures
        except Exception as e:
            print(f"Erreur: {e}")
            return []

# ===== FONCTIONS UTILITAIRES =====

def creer_tables_si_inexistantes(db_path):
    """Créer les tables si elles n'existent pas (version simplifiée)"""
    print("Cette fonction nécessite que les tables existent déjà dans Access.")
    print("Veuillez créer les tables manuellement dans Access ou utiliser le script SQL ci-dessous.")
    
    # Instructions SQL pour créer les tables (à exécuter dans Access)
    sql_instructions = """
    -- Table Clients
    CREATE TABLE Clients (
        id_client AUTOINCREMENT PRIMARY KEY,
        nom VARCHAR(50),
        prenom VARCHAR(50),
        adresse VARCHAR(200),
        telephone VARCHAR(20),
        email VARCHAR(100)
    );
    
    -- Table Produits
    CREATE TABLE Produits (
        id_produit AUTOINCREMENT PRIMARY KEY,
        designation VARCHAR(100),
        prix_ht DECIMAL(10,2),
        tva DECIMAL(5,2),
        stock INTEGER
    );
    
    -- Table Factures
    CREATE TABLE Factures (
        id_facture AUTOINCREMENT PRIMARY KEY,
        id_client INTEGER,
        date_facture DATETIME,
        total_ht DECIMAL(10,2),
        total_ttc DECIMAL(10,2),
        FOREIGN KEY (id_client) REFERENCES Clients(id_client)
    );
    
    -- Table Lignes_Facture
    CREATE TABLE Lignes_Facture (
        id_ligne AUTOINCREMENT PRIMARY KEY,
        id_facture INTEGER,
        id_produit INTEGER,
        quantite INTEGER,
        prix_unitaire_ht DECIMAL(10,2),
        FOREIGN KEY (id_facture) REFERENCES Factures(id_facture),
        FOREIGN KEY (id_produit) REFERENCES Produits(id_produit)
    );
    """
    
    print("\nInstructions SQL pour créer les tables:")
    print(sql_instructions)

# ===== INTERFACE UTILISATEUR =====

def menu_principal():
    """Menu principal de l'application"""
    print("\n" + "="*50)
    print("SYSTÈME DE GESTION COMMERCIALE")
    print("="*50)
    print("1. Gestion des clients")
    print("2. Gestion des produits")
    print("3. Créer une facture")
    print("4. Lister les factures")
    print("5. Générer une facture HTML")
    print("6. Quitter")
    print("="*50)
    
    choix = input("Votre choix (1-6): ")
    return choix

def menu_clients(gestion):
    """Menu gestion clients"""
    while True:
        print("\n--- GESTION DES CLIENTS ---")
        print("1. Ajouter un client")
        print("2. Lister tous les clients")
        print("3. Retour au menu principal")
        
        choix = input("Votre choix (1-3): ")
        
        if choix == "1":
            print("\n--- NOUVEAU CLIENT ---")
            nom = input("Nom: ")
            prenom = input("Prénom: ")
            adresse = input("Adresse: ")
            telephone = input("Téléphone: ")
            email = input("Email: ")
            gestion.ajouter_client(nom, prenom, adresse, telephone, email)
        
        elif choix == "2":
            gestion.lister_clients()
        
        elif choix == "3":
            break

def menu_produits(gestion):
    """Menu gestion produits"""
    while True:
        print("\n--- GESTION DES PRODUITS ---")
        print("1. Ajouter un produit")
        print("2. Lister tous les produits")
        print("3. Retour au menu principal")
        
        choix = input("Votre choix (1-3): ")
        
        if choix == "1":
            print("\n--- NOUVEAU PRODUIT ---")
            designation = input("Désignation: ")
            prix_ht = float(input("Prix HT: "))
            tva = float(input("TVA (%): "))
            stock = int(input("Stock initial: "))
            gestion.ajouter_produit(designation, prix_ht, tva, stock)
        
        elif choix == "2":
            gestion.lister_produits()
        
        elif choix == "3":
            break

def creer_nouvelle_facture(gestion):
    """Créer une nouvelle facture"""
    print("\n--- CRÉATION D'UNE FACTURE ---")
    
    # Afficher les clients
    gestion.lister_clients()
    id_client = int(input("\nID du client: "))
    
    # Créer la facture
    id_facture = gestion.creer_facture(id_client)
    
    if not id_facture:
        print("Erreur lors de la création de la facture")
        return
    
    # Ajouter des lignes
    while True:
        print("\n--- AJOUTER UN PRODUIT ---")
        gestion.lister_produits()
        
        id_produit = int(input("ID du produit (0 pour terminer): "))
        if id_produit == 0:
            break
        
        quantite = int(input("Quantité: "))
        
        # Vérifier le stock
        if not gestion.verifier_stock(id_produit, quantite):
            print("Stock insuffisant!")
            continue
        
        # Ajouter la ligne
        gestion.ajouter_ligne_facture(id_facture, id_produit, quantite)
    
    print(f"\nFacture #{id_facture} créée avec succès!")

# ===== POINT D'ENTRÉE PRINCIPAL =====

def main():
    """Fonction principale"""
    # Chemin vers la base de données Access
    db_path = r"C:\chemin\vers\votre\base\gestion_commerce.accdb"
    
    # Vérifier si le fichier existe
    if not os.path.exists(db_path):
        print(f"Base de données non trouvée: {db_path}")
        print("Voulez-vous créer les tables? (o/n)")
        reponse = input().lower()
        if reponse == 'o':
            creer_tables_si_inexistantes(db_path)
        return
    
    # Initialiser le système
    try:
        gestion = GestionCommerce(db_path)
        
        while True:
            choix = menu_principal()
            
            if choix == "1":
                menu_clients(gestion)
            
            elif choix == "2":
                menu_produits(gestion)
            
            elif choix == "3":
                creer_nouvelle_facture(gestion)
            
            elif choix == "4":
                gestion.lister_factures()
            
            elif choix == "5":
                id_facture = int(input("ID de la facture à générer: "))
                nom_fichier = input("Nom du fichier HTML (par défaut: facture.html): ")
                if not nom_fichier:
                    nom_fichier = f"facture_{id_facture}.html"
                gestion.generer_facture_html(id_facture, nom_fichier)
            
            elif choix == "6":
                print("Au revoir!")
                gestion.fermer_connexion()
                break
            
            else:
                print("Choix invalide!")
    
    except Exception as e:
        print(f"Erreur: {e}")
        print("Assurez-vous que:")
        print("1. Le pilote ODBC Access est installé")
        print("2. Le chemin de la base est correct")
        print("3. Les tables existent dans la base")

if __name__ == "__main__":
    main()