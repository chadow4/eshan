# =============================================================
# Script Python - Analyse financière de l'inventaire
# Projet : Programmation et Finance de Marché - Session 2
# Description : Lecture du fichier Excel, calcul de la
#               valorisation des stocks et visualisation
#               des données avec matplotlib.
# =============================================================

import sys
import pandas as pd
import matplotlib.pyplot as plt
import matplotlib.ticker as mticker

# Nom du fichier Excel d'inventaire à charger
# Adapter ce chemin si nécessaire
FICHIER_INVENTAIRE = "inventaire.xlsx"
NOM_FEUILLE        = "Inventaire"

# Noms des colonnes attendues dans le fichier Excel
COL_NOM    = "Nom du produit"
COL_QTY    = "Quantité en stock"
COL_SEUIL  = "Seuil de réapprovisionnement"
COL_COUT   = "Coût unitaire d'achat (€)"
COL_PVENTE = "Prix de vente estimé (€)"


def charger_inventaire(chemin_fichier: str, nom_feuille: str) -> pd.DataFrame:
    """
    Charge le tableau d'inventaire depuis un fichier Excel.
    - Seules les colonnes utiles sont conservées.
    - Les lignes avec un nom de produit vide sont supprimées.
    - Les valeurs numériques manquantes sont remplacées par 0.

    Paramètres
    ----------
    chemin_fichier : str
        Chemin vers le fichier Excel (ex: "inventaire.xlsx").
    nom_feuille : str
        Nom de la feuille contenant le tableau d'inventaire.

    Retourne
    --------
    pd.DataFrame contenant les données nettoyées.
    """
    try:
        # Lecture du fichier en ignorant la ligne de valorisation totale (ligne 0)
        # Le tableau d'inventaire commence à la ligne d'en-tête (ligne 1 Excel = header)
        df = pd.read_excel(
            chemin_fichier,
            sheet_name=nom_feuille,
            header=1,          # La ligne 2 d'Excel (index 1) contient les en-têtes
            usecols=[COL_NOM, COL_QTY, COL_SEUIL, COL_COUT, COL_PVENTE]
        )
    except FileNotFoundError:
        print(f"[ERREUR] Fichier introuvable : {chemin_fichier}")
        sys.exit(1)
    except ValueError as e:
        print(f"[ERREUR] Problème de lecture du fichier : {e}")
        sys.exit(1)

    # Supprimer les lignes dont le nom du produit est vide
    df = df.dropna(subset=[COL_NOM])
    df = df[df[COL_NOM].astype(str).str.strip() != ""]

    # Remplacer les valeurs numériques manquantes par 0
    colonnes_numeriques = [COL_QTY, COL_SEUIL, COL_COUT, COL_PVENTE]
    df[colonnes_numeriques] = df[colonnes_numeriques].fillna(0)

    # S'assurer que les types sont bien numériques
    df[COL_QTY]    = pd.to_numeric(df[COL_QTY],    errors="coerce").fillna(0).astype(int)
    df[COL_SEUIL]  = pd.to_numeric(df[COL_SEUIL],  errors="coerce").fillna(0).astype(int)
    df[COL_COUT]   = pd.to_numeric(df[COL_COUT],   errors="coerce").fillna(0.0)
    df[COL_PVENTE] = pd.to_numeric(df[COL_PVENTE], errors="coerce").fillna(0.0)

    return df


def calculer_valorisation(df: pd.DataFrame) -> pd.DataFrame:
    """
    Ajoute une colonne 'Valorisation (€)' = quantité × coût unitaire.

    Paramètres
    ----------
    df : pd.DataFrame
        Tableau d'inventaire chargé.

    Retourne
    --------
    pd.DataFrame enrichi de la colonne de valorisation.
    """
    df["Valorisation (€)"] = df[COL_QTY] * df[COL_COUT]
    return df


def calculer_manque_a_gagner(df: pd.DataFrame) -> pd.DataFrame:
    """
    Ajoute une colonne 'Manque à gagner (€)'.
    Le manque à gagner = (seuil - stock) × prix de vente
    uniquement pour les produits dont le stock < seuil.

    Paramètres
    ----------
    df : pd.DataFrame
        Tableau d'inventaire avec les colonnes de base.

    Retourne
    --------
    pd.DataFrame enrichi de la colonne manque à gagner.
    """
    # Calcul des unités manquantes (0 si stock suffisant)
    unites_manquantes = (df[COL_SEUIL] - df[COL_QTY]).clip(lower=0)
    df["Manque à gagner (€)"] = unites_manquantes * df[COL_PVENTE]
    return df


def afficher_resultats(df: pd.DataFrame) -> None:
    """
    Affiche dans le terminal :
    - La valorisation par produit
    - La valorisation totale du stock
    - Les produits en alerte avec leur manque à gagner

    Paramètres
    ----------
    df : pd.DataFrame
        Tableau d'inventaire complété.
    """
    print("\n" + "=" * 60)
    print("  ANALYSE DE L'INVENTAIRE")
    print("=" * 60)

    # Valorisation par produit
    print("\n📦 Valorisation des stocks par produit :")
    print("-" * 45)
    for _, row in df.iterrows():
        print(f"  {row[COL_NOM]:<25} : {row['Valorisation (€)']:>10,.2f} €")

    # Valorisation totale
    total_valo = df["Valorisation (€)"].sum()
    print("-" * 45)
    print(f"  {'TOTAL':<25} : {total_valo:>10,.2f} €")

    # Vérification par rapport à la macro Excel (même formule, même résultat)
    print(f"\n✅ Valorisation totale (Python) : {total_valo:,.2f} €")
    print("   → Ce résultat doit correspondre à la cellule G1 du fichier Excel.")

    # Produits en alerte
    df_alerte = df[df[COL_QTY] < df[COL_SEUIL]]
    if df_alerte.empty:
        print("\n✅ Aucun produit en dessous du seuil de réapprovisionnement.")
    else:
        print("\n⚠️  Produits en alerte (stock < seuil) :")
        print("-" * 55)
        for _, row in df_alerte.iterrows():
            print(f"  {row[COL_NOM]:<25} stock={row[COL_QTY]:>4} "
                  f"seuil={row[COL_SEUIL]:>4}  "
                  f"manque à gagner={row['Manque à gagner (€)']:>8,.2f} €")

    print("=" * 60 + "\n")


def graphique_valorisation(df: pd.DataFrame) -> None:
    """
    Génère un graphique à barres de la valorisation des stocks par produit
    et sauvegarde l'image 'graphique_valorisation.png'.

    Paramètres
    ----------
    df : pd.DataFrame
        Tableau d'inventaire avec la colonne 'Valorisation (€)'.
    """
    fig, ax = plt.subplots(figsize=(10, 5))

    # Trier par valorisation décroissante pour la lisibilité
    df_tri = df.sort_values("Valorisation (€)", ascending=False)

    barres = ax.bar(
        df_tri[COL_NOM],
        df_tri["Valorisation (€)"],
        color="#2E86AB",
        edgecolor="white",
        linewidth=0.8
    )

    # Afficher la valeur au-dessus de chaque barre
    for barre in barres:
        hauteur = barre.get_height()
        ax.text(
            barre.get_x() + barre.get_width() / 2.0,
            hauteur + max(df_tri["Valorisation (€)"]) * 0.01,
            f"{hauteur:,.0f} €",
            ha="center", va="bottom", fontsize=9, color="#333333"
        )

    ax.set_title("Valorisation des stocks par produit", fontsize=14, fontweight="bold", pad=15)
    ax.set_xlabel("Produit", fontsize=11)
    ax.set_ylabel("Valorisation (€)", fontsize=11)
    ax.yaxis.set_major_formatter(mticker.FuncFormatter(lambda x, _: f"{x:,.0f} €"))
    ax.tick_params(axis="x", rotation=20)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    plt.tight_layout()

    fichier_sortie = "graphique_valorisation.png"
    plt.savefig(fichier_sortie, dpi=150)
    print(f"📊 Graphique sauvegardé : {fichier_sortie}")
    plt.show()
    plt.close()


def graphique_manque_a_gagner(df: pd.DataFrame) -> None:
    """
    Génère un graphique à barres horizontales du manque à gagner
    pour les produits dont le stock est inférieur au seuil.
    Sauvegarde l'image 'graphique_manque_a_gagner.png'.

    Paramètres
    ----------
    df : pd.DataFrame
        Tableau d'inventaire avec la colonne 'Manque à gagner (€)'.
    """
    # Filtrer uniquement les produits en dessous du seuil
    df_alerte = df[df["Manque à gagner (€)"] > 0].sort_values(
        "Manque à gagner (€)", ascending=True
    )

    if df_alerte.empty:
        print("ℹ️  Aucun produit en rupture : pas de graphique manque à gagner généré.")
        return

    fig, ax = plt.subplots(figsize=(10, max(4, len(df_alerte) * 0.8)))

    barres = ax.barh(
        df_alerte[COL_NOM],
        df_alerte["Manque à gagner (€)"],
        color="#E63946",
        edgecolor="white",
        linewidth=0.8
    )

    # Afficher la valeur à droite de chaque barre
    for barre in barres:
        largeur = barre.get_width()
        ax.text(
            largeur + max(df_alerte["Manque à gagner (€)"]) * 0.01,
            barre.get_y() + barre.get_height() / 2.0,
            f"{largeur:,.0f} €",
            ha="left", va="center", fontsize=9, color="#333333"
        )

    ax.set_title("Manque à gagner potentiel par produit\n(stock < seuil de réapprovisionnement)",
                 fontsize=13, fontweight="bold", pad=12)
    ax.set_xlabel("Manque à gagner (€)", fontsize=11)
    ax.xaxis.set_major_formatter(mticker.FuncFormatter(lambda x, _: f"{x:,.0f} €"))
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    plt.tight_layout()

    fichier_sortie = "graphique_manque_a_gagner.png"
    plt.savefig(fichier_sortie, dpi=150)
    print(f"📊 Graphique sauvegardé : {fichier_sortie}")
    plt.show()
    plt.close()


# =============================================================
# POINT D'ENTRÉE DU SCRIPT
# =============================================================
if __name__ == "__main__":
    # 1. Charger les données depuis le fichier Excel
    print(f"📂 Chargement du fichier : {FICHIER_INVENTAIRE}")
    inventaire = charger_inventaire(FICHIER_INVENTAIRE, NOM_FEUILLE)

    # 2. Calculer la valorisation et le manque à gagner
    inventaire = calculer_valorisation(inventaire)
    inventaire = calculer_manque_a_gagner(inventaire)

    # 3. Afficher les résultats dans le terminal
    afficher_resultats(inventaire)

    # 4. Générer les graphiques
    graphique_valorisation(inventaire)
    graphique_manque_a_gagner(inventaire)
