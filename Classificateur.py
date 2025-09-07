import ttkbootstrap as ttk
from ttkbootstrap.constants import *
from tkinter import filedialog, simpledialog, messagebox
from tkinterdnd2 import TkinterDnD
import pandas as pd
import sys
import os
import json
import subprocess

from PIL import Image, ImageTk
from tkinter import font



# ================================================== Données =======================================================================
CATEGORIES = ["Liste de personnes", "Tableau financier", "Inconnu"]

categories_fichiers = {
    "Réclamations": {
        "Assurance": {
            "Auto": {"Fichiers": []},
            "Habitation": {"Fichiers": []}
        },
        "Banque": {"Fichiers": []}
    },
    "Autres": {
        "Liste de personnes": {"Fichiers": []},
        "Tableau financier": {"Fichiers": []},
        "Inconnu": {"Fichiers": []}
    }
}


CATEGORIE_PAR_DEFAUT = ["Autres", "Inconnu"]

categories_personnalisees = []
FICHIER_SAUVEGARDE = "classement.json"
PLACEHOLDER_TEXT = "🔍 Rechercher un fichier..."

fichier_en_deplacement = {"path": None, "chemin": None}
cible_surlignee = None  # pour savoir quoi surligner pendant le drag


# =========================================== Fonctions Utilitaires ======================================================================

def sauvegarder_classement():
    with open(FICHIER_SAUVEGARDE, "w", encoding="utf-8") as f:
        json.dump(categories_fichiers, f, ensure_ascii=False, indent=2)

def charger_classement():
    global categories_fichiers
    if os.path.exists(FICHIER_SAUVEGARDE):
        with open(FICHIER_SAUVEGARDE, "r", encoding="utf-8") as f:
            categories_fichiers = json.load(f)


def detecter_categorie(df):
    if "Nom" in df.columns and "Prénom" in df.columns:
        return "Liste de personnes"
    elif "Montant" in df.columns:
        return "Tableau financier"
    return "Inconnu"

def ouvrir_dans_excel(filepath):
    try:
        subprocess.Popen(["start", "", filepath], shell=True)
    except Exception as e:
        messagebox.showerror("Erreur", f"Impossible d'ouvrir :\n{e}")


def afficher_apercu(filepath):
    try:
        ext = os.path.splitext(filepath)[1].lower()
        if ext == ".xlsx":
            df = pd.read_excel(filepath, engine="openpyxl")
        elif ext == ".xls":
            df = pd.read_excel(filepath, engine="xlrd")
        else:
            raise ValueError("Format non supporté")

        popup = ttk.Toplevel(root)
        popup.title(f"Aperçu - {os.path.basename(filepath)}")
        popup.geometry("800x400")

        # Créer un Treeview pour afficher les données
        table = ttk.Treeview(popup, show="headings")
        table.pack(fill="both", expand=True)

        # Ajouter les colonnes
        table["columns"] = list(df.columns)
        for col in df.columns:
            table.heading(col, text=col)
            table.column(col, anchor="center")

        # Ajouter les 20 premières lignes
        for _, row in df.head(20).iterrows():
            table.insert("", "end", values=list(row))

        # Scroll vertical
        yscroll = ttk.Scrollbar(popup, orient="vertical", command=table.yview)
        table.configure(yscrollcommand=yscroll.set)
        yscroll.pack(side="right", fill="y")

    except Exception as e:
        messagebox.showerror("Erreur", f"Erreur d'ouverture :\n{e}")




def ouvrir_fichier_depuis_tree(event):
    item_id = tree.identify_row(event.y)
    if not item_id:
        return

    parent_id = tree.parent(item_id)
    if parent_id:  # donc c’est un fichier (enfant d'une catégorie)
        filepath = tree.item(item_id).get("values", [None])[0]
        if filepath and os.path.exists(filepath):
            ouvrir_dans_excel(filepath)
        else:
            messagebox.showerror("Erreur", "Fichier introuvable.")



def renommer_categorie():
    selected = tree.selection()
    if selected:
        cat_id = selected[0]
        if not tree.parent(cat_id):  # c’est bien une catégorie
            old_name = tree.item(cat_id, "text")
            new_name = simpledialog.askstring("Renommer", "Nouveau nom de la catégorie :", initialvalue=old_name)
            if new_name and new_name != old_name:
                categories_fichiers[new_name] = categories_fichiers.pop(old_name)
                maj_arborescence()
                sauvegarder_classement()


def renommer_fichier(filepath, categorie):
    nouveau_nom = simpledialog.askstring("Renommer fichier", "Nouveau nom :", initialvalue=os.path.basename(filepath))
    if nouveau_nom:
        dossier = os.path.dirname(filepath)
        nouveau_path = os.path.join(dossier, nouveau_nom)
        try:
            os.rename(filepath, nouveau_path)

            # Corriger ici :
            for fichier in obtenir_liste_fichiers_depuis_chemin(categories_fichiers, chemin):
                if isinstance(fichier, dict) and fichier["path"] == filepath:
                    fichier["path"] = nouveau_path
                    break

            sauvegarder_classement()
            maj_arborescence()
            afficher_fichiers_dans_categorie()
        except Exception as e:
            messagebox.showerror("Erreur", f"Impossible de renommer :\n{e}")




def supprimer_fichier(filepath, categorie):
    if messagebox.askyesno("Confirmation", "Supprimer ce fichier de la catégorie ?"):
        obtenir_liste_fichiers_depuis_chemin(categories_fichiers, chemin).remove(filepath)
        sauvegarder_classement()
        maj_arborescence()
        afficher_fichiers_dans_categorie()



from collections import OrderedDict  # à mettre tout en haut de ton script si pas encore fait

def renommer_categorie_contextuel(old_name):
    new_name = simpledialog.askstring("Renommer", "Nouveau nom de la catégorie :", initialvalue=old_name)
    if not new_name or new_name.strip() == "":
        messagebox.showwarning("Nom invalide", "Le nom ne peut pas être vide.")
        return
    new_name = new_name.strip()

    selection = tree.selection()
    if not selection:
        return

    item_id = selection[0]
    chemin = []
    while item_id:
        chemin.insert(0, tree.item(item_id)["text"])
        item_id = tree.parent(item_id)

    if not chemin or chemin[-1] != old_name:
        return
    chemin_parent = chemin[:-1]

    parent_dict = categories_fichiers
    for niveau in chemin_parent:
        parent_dict = parent_dict.get(niveau, {})

    if new_name in parent_dict:
        messagebox.showwarning("Attention", f"La catégorie « {new_name} » existe déjà.")
        return

    try:
        # 🔄 Recréer le dict en conservant la position
        nouveau_parent = OrderedDict()
        for k, v in parent_dict.items():
            if k == old_name:
                nouveau_parent[new_name] = v
            else:
                nouveau_parent[k] = v

        # 🔁 Réinjecter le dict modifié dans la structure
        if not chemin_parent:
            categories_fichiers.clear()
            categories_fichiers.update(nouveau_parent)
        else:
            grand_parent = categories_fichiers
            for niveau in chemin_parent[:-1]:
                grand_parent = grand_parent[niveau]
            grand_parent[chemin_parent[-1]] = nouveau_parent

    except Exception as e:
        messagebox.showerror("Erreur", f"Impossible de renommer :\n{e}")
        return

    if old_name in categories_personnalisees:
        categories_personnalisees.remove(old_name)
        categories_personnalisees.append(new_name)

    sauvegarder_classement()
    maj_arborescence()

    # 🔁 Re-sélection visuelle après mise à jour
    def retrouver_item_par_chemin(chemin):
        enfants = tree.get_children("")
        current_id = ""
        for nom in chemin:
            found = False
            for cid in enfants:
                if tree.item(cid, "text") == nom:
                    current_id = cid
                    enfants = tree.get_children(cid)
                    found = True
                    break
            if not found:
                return None
        return current_id

    nouveau_chemin = chemin_parent + [new_name]
    nouvel_item_id = retrouver_item_par_chemin(nouveau_chemin)

    if nouvel_item_id:
        def reselection_apres_maj():
            tree.selection_set(nouvel_item_id)
            tree.see(nouvel_item_id)
            afficher_fichiers_dans_categorie()
        root.after(100, reselection_apres_maj)








#Fonction pour afficher les fichiers de la catégorie sélectionnée

def afficher_fichiers_dans_categorie(event=None):
    for widget in file_list.winfo_children():
        widget.destroy()

    selection = tree.selection()
    if not selection:
        return

    item_id = selection[0]
    item = tree.item(item_id)
    values = item.get("values", [])

    if values:  # 👉 C'est un fichier (il contient un chemin dans "values")
        filepath = values[0]
        parent_id = tree.parent(item_id)
        categorie = tree.item(parent_id)["text"] if parent_id else ""
        if filepath:
            afficher_apercu_dans_card(filepath, categorie)
    else:  # 👉 C'est une catégorie
        chemin = []
        while item_id:
            chemin.insert(0, tree.item(item_id)["text"])
            item_id = tree.parent(item_id)

        fichiers = obtenir_liste_fichiers_depuis_chemin(categories_fichiers, chemin)
        if not isinstance(fichiers, list):
            return

        recherche = champ_recherche.get().lower()
        if recherche == PLACEHOLDER_TEXT.lower():
            recherche = ""

        # 🔁 On applique le tri par favoris si activé
        fichiers_a_afficher = []
        for fichier in fichiers:
            if isinstance(fichier, str):
                fichier = {"path": fichier, "favori": False}

            fpath = fichier["path"]
            if recherche not in os.path.basename(fpath).lower():
                continue

            if affiche_favoris and not fichier.get("favori", False):
                continue

            fichiers_a_afficher.append((fichier, chemin))

        # 📌 Afficher les cartes
        for fichier, chemin_associe in fichiers_a_afficher:
            creer_carte_fichier(fichier["path"], chemin_associe)




def ajouter_categorie():
    nouvelle = simpledialog.askstring("Nouvelle catégorie", "Entrez un nom de catégorie :")
    if nouvelle:
        # 🔍 Trouver où l'ajouter (par défaut dans "Autres")
        parent = categories_fichiers.get("Autres", {})
        if nouvelle not in parent:
            parent[nouvelle] = {"Fichiers": []}
            categories_fichiers["Autres"] = parent
            categories_personnalisees.append(nouvelle)
            sauvegarder_classement()
            maj_arborescence()


#

def handle_drop(event):
    fichiers = root.tk.splitlist(event.data)
    fichiers_excel = [f for f in fichiers if f.endswith((".xlsx", ".xls"))]
    if fichiers_excel:
        for filepath in fichiers_excel:
            try:
                ext = os.path.splitext(filepath)[1].lower()
                if ext == ".xlsx":
                    df = pd.read_excel(filepath, engine="openpyxl")
                elif ext == ".xls":
                    df = pd.read_excel(filepath, engine="xlrd")
                else:
                    continue
                categorie = detecter_categorie(df)
                if filepath not in obtenir_liste_fichiers_depuis_chemin(categories_fichiers, chemin):
                    obtenir_liste_fichiers_depuis_chemin(categories_fichiers, chemin).append({"path": filepath, "favori": False})

            except Exception as e:
                messagebox.showerror("Erreur", f"Erreur avec {filepath} :\n{e}")
        sauvegarder_classement()
        maj_arborescence()
        afficher_fichiers_dans_categorie()

#Placeholder intelligent dans le champ de recherche

def effacer_placeholder(event):
    if champ_recherche.get() == PLACEHOLDER_TEXT:
        champ_recherche.delete(0, "end")
        champ_recherche.config(foreground="#e9edef")

def restaurer_placeholder(event):
    if champ_recherche.get() == "":
        champ_recherche.insert(0, PLACEHOLDER_TEXT)
        champ_recherche.config(foreground="#e9edef")



#image

def resource_path(relative_path):
    """Retourne le chemin absolu vers un fichier, compatible avec PyInstaller."""
    try:
        base_path = sys._MEIPASS
    except AttributeError:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)

def charger_image(path, size=(18, 18)):
    absolute_path = resource_path(path)
    image = Image.open(absolute_path)
    image = image.resize(size, Image.Resampling.LANCZOS)
    return ImageTk.PhotoImage(image)



# Fonction Favorie

def toggle_favori(event):
    item_id = tree.identify_row(event.y)
    if not item_id:
        return

    parent_id = tree.parent(item_id)
    if not parent_id:
        return  # ce n'est pas un fichier

    filepath = tree.item(item_id, "values")[0]
    categorie = tree.item(parent_id)["text"]

    for fichier in obtenir_liste_fichiers_depuis_chemin(categories_fichiers, chemin):
        if isinstance(fichier, dict) and fichier["path"] == filepath:
            fichier["favori"] = not fichier.get("favori", False)
            break

    sauvegarder_classement()
    maj_arborescence()



def toggle_favori_contextuel(filepath, chemin):
    fichiers = obtenir_liste_fichiers_depuis_chemin(categories_fichiers, chemin)
    for f in fichiers:
        if isinstance(f, dict) and f.get("path") == filepath:
            f["favori"] = not f.get("favori", False)
            break
    sauvegarder_classement()
    maj_arborescence()
    afficher_fichiers_dans_categorie()







#click droit



def afficher_menu_contextuel(event):
    item_id = tree.identify_row(event.y)
    if not item_id:
        return

    tree.selection_set(item_id)  # Sélectionner l’élément cliqué
    parent_id = tree.parent(item_id)
    menu_contextuel.delete(0, "end")  # Nettoie les anciennes options

    values = tree.item(item_id).get("values")
    filepath = values[0] if values and len(values) > 0 else None

    if filepath:  # 👉 C’est un fichier
        # On retrouve le chemin du fichier
        chemin = retrouver_chemin_du_fichier(filepath)

        # On cherche le statut favori
        favori = False
        fichiers = obtenir_liste_fichiers_depuis_chemin(categories_fichiers, chemin)
        for f in fichiers:
            if isinstance(f, dict) and f.get("path") == filepath:
                favori = f.get("favori", False)
                break

        menu_contextuel.add_command(label="📂 Ouvrir dans Excel", command=lambda: ouvrir_dans_excel(filepath))
        menu_contextuel.add_command(label="✏️ Renommer fichier", command=lambda: renommer_fichier(filepath, chemin))
        menu_contextuel.add_command(label="🗑️ Supprimer fichier", command=lambda: supprimer_fichier(filepath, chemin))

        texte_fav = "⭐ Retirer des favoris" if favori else "☆ Ajouter aux favoris"
        menu_contextuel.add_command(label=texte_fav, command=lambda: toggle_favori_contextuel(filepath, chemin))

    else:  # 👉 C’est une catégorie (même une sous-catégorie)
        cat_name = tree.item(item_id)["text"]
        menu_contextuel.add_command(label="✏️ Renommer catégorie", command=lambda: renommer_categorie_contextuel(cat_name))

    try:
        menu_contextuel.tk_popup(event.x_root, event.y_root)
    finally:
        menu_contextuel.grab_release()






#def


def importer_fichiers():
    fichiers = filedialog.askopenfilenames(filetypes=[("Fichiers Excel", "*.xlsx *.xls")])
    if not fichiers:
        return

    # 🔍 Récupère le chemin sélectionné dans l’arborescence
    chemin = get_chemin_selectionne()

    # S'il n'y a pas de sélection, on utilise la catégorie par défaut
    if not chemin:
        chemin = CATEGORIE_PAR_DEFAUT.copy()

    # 🔧 Créer dynamiquement le chemin s’il manque
    courant = categories_fichiers
    for niveau in chemin:
        if niveau not in courant:
            courant[niveau] = {}
        courant = courant[niveau]

    # 🔚 Créer la liste "Fichiers" s’il le faut
    if not isinstance(courant, dict):
        messagebox.showerror("Erreur", "Impossible d’importer dans cette catégorie.")
        return
    if "Fichiers" not in courant:
        courant["Fichiers"] = []

    fichiers_cible = courant["Fichiers"]

    for filepath in fichiers:
        try:
            ext = os.path.splitext(filepath)[1].lower()
            if ext == ".xlsx":
                df = pd.read_excel(filepath, engine="openpyxl")
            elif ext == ".xls":
                df = pd.read_excel(filepath, engine="xlrd")
            else:
                continue

            if filepath not in [f["path"] for f in fichiers_cible if isinstance(f, dict)]:
                fichiers_cible.append({"path": filepath, "favori": False})

        except Exception as e:
            messagebox.showerror("Erreur", f"Erreur avec {filepath} :\n{e}")

    sauvegarder_classement()
    maj_arborescence()
    afficher_fichiers_dans_categorie()








def changer_categorie(fichier_path, ancienne_chemin, nouveau_chemin):
    if ancienne_chemin == nouveau_chemin:
        return

    anciens_fichiers = obtenir_liste_fichiers_depuis_chemin(categories_fichiers, ancienne_chemin)
    for fichier in anciens_fichiers:
        if isinstance(fichier, dict) and fichier["path"] == fichier_path:
            anciens_fichiers.remove(fichier)
            break

    nouveaux_fichiers = obtenir_liste_fichiers_depuis_chemin(categories_fichiers, nouveau_chemin)
    if not any(f["path"] == fichier_path for f in nouveaux_fichiers if isinstance(f, dict)):
        nouveaux_fichiers.append({"path": fichier_path, "favori": False})

    sauvegarder_classement()
    maj_arborescence()
    afficher_fichiers_dans_categorie()




def handle_drop(event):
    fichiers = root.tk.splitlist(event.data)
    fichiers_excel = [f for f in fichiers if f.endswith((".xlsx", ".xls"))]

    if fichiers_excel:
        for filepath in fichiers_excel:
            try:
                ext = os.path.splitext(filepath)[1].lower()
                if ext == ".xlsx":
                    df = pd.read_excel(filepath, engine="openpyxl")
                elif ext == ".xls":
                    df = pd.read_excel(filepath, engine="xlrd")
                else:
                    continue
                categorie = detecter_categorie(df)
                if filepath not in obtenir_liste_fichiers_depuis_chemin(categories_fichiers, chemin):
                    obtenir_liste_fichiers_depuis_chemin(categories_fichiers, chemin).append({"path": filepath, "favori": False})

            except Exception as e:
                messagebox.showerror("Erreur", f"Erreur avec {filepath} :\n{e}")
        sauvegarder_classement()
        maj_arborescence()
        afficher_fichiers_dans_categorie()



# Gérer les catégories dans le Treeview

def afficher_noeud(donnees, parent=""):
    for nom, contenu in donnees.items():
        if isinstance(contenu, dict):
            # C'est un dossier ou une sous-catégorie
            noeud_id = tree.insert(
                parent, "end", text=nom, open=True,
                tags=("categorie",),
                image=icon_folder  # 🗂️ Affiche l’icône de dossier
            )
            afficher_noeud(contenu, noeud_id)
        elif isinstance(contenu, list):
            for fichier in contenu:
                path = fichier["path"] if isinstance(fichier, dict) else fichier
                favori = fichier.get("favori", False) if isinstance(fichier, dict) else False
                nom_fichier = ("⭐ " if favori else "") + os.path.basename(path)
                tree.insert(
                    parent, "end",
                    text=nom_fichier,
                    values=[path],
                    image=icon_file  # 📄 Affiche l’icône fichier
                )






def maj_arborescence():
    tree.delete(*tree.get_children())

    recherche = champ_recherche.get().strip().lower()
    if recherche == PLACEHOLDER_TEXT.lower():
        recherche = ""

    if affiche_favoris and recherche:
        filtrer_arborescence_favoris_et_recherche(categories_fichiers, recherche)
    elif affiche_favoris:
        filtrer_arborescence_favoris(categories_fichiers)
    elif recherche:
        filtrer_arborescence_recherche(categories_fichiers, recherche)
    else:
        afficher_noeud(categories_fichiers)






#Fonction pour afficher les fichiers de la catégorie sélectionnée

def afficher_fichiers_dans_categorie(event=None):
    for widget in file_list.winfo_children():
        widget.destroy()

    selection = tree.selection()
    if not selection:
        return

    item_id = selection[0]
    item = tree.item(item_id)
    values = item.get("values", [])

    if values:
        # 👉 C'est un fichier
        filepath = values[0]
        parent_id = tree.parent(item_id)
        categorie = tree.item(parent_id)["text"] if parent_id else ""
        if filepath:
            afficher_apercu_dans_card(filepath, categorie)
    else:
        # 👉 C'est un dossier ou une catégorie
        chemin = []
        while item_id:
            chemin.insert(0, tree.item(item_id)["text"])
            item_id = tree.parent(item_id)

        fichiers = obtenir_liste_fichiers_depuis_chemin(categories_fichiers, chemin)
        if not isinstance(fichiers, list):
            return

        recherche = champ_recherche.get().lower()
        if recherche == PLACEHOLDER_TEXT.lower():
            recherche = ""

        for fichier in fichiers:
            if isinstance(fichier, str):
                fichier = {"path": fichier, "favori": False}

            fpath = fichier["path"]
            is_favori = fichier.get("favori", False)

            if affiche_favoris and not is_favori:
                continue  # 🔁 On saute les non-favoris quand le mode favoris est activé

            if recherche not in os.path.basename(fpath).lower():
                continue  # 🔍 Appliquer le filtre de recherche aussi

            creer_carte_fichier(fpath, chemin)




#creer_carte_fichier

def propager_double_clic(widget, callback):
        widget.bind("<Double-Button-1>", callback)
        for child in widget.winfo_children():
            propager_double_clic(child, callback)



def creer_carte_fichier(fpath, chemin):
    def ouvrir_depuis_carte(event):
        ouvrir_dans_excel(fpath)

    def hover_on(event):
        card.configure(style="TFrame")

    def hover_off(event):
        card.configure(style="FileCard.TFrame")

    def toggle_favori_depuis_card():
        fichiers = obtenir_liste_fichiers_depuis_chemin(categories_fichiers, chemin)
        for fichier in fichiers:
            if isinstance(fichier, dict) and fichier["path"] == fpath:
                fichier["favori"] = not fichier.get("favori", False)
                break
        sauvegarder_classement()
        maj_arborescence()
        afficher_fichiers_dans_categorie()

    # Trouver l'état favori du fichier
    fichiers = obtenir_liste_fichiers_depuis_chemin(categories_fichiers, chemin)
    favori = False
    for fichier in fichiers:
        if isinstance(fichier, dict) and fichier["path"] == fpath:
            favori = fichier.get("favori", False)
            break

    # Carte principale
    card = ttk.Frame(file_list, style="FileCard.TFrame", padding=(12, 10))
    card.pack(fill="x", pady=10, padx=12)
    card.bind("<Enter>", hover_on)
    card.bind("<Leave>", hover_off)

    ligne = ttk.Frame(card)
    ligne.pack(fill="x")

    # ⭐ Bouton Favori à gauche
    btn_etoile = ttk.Button(
        ligne,
        text="⭐" if favori else "☆",
        style="Star.TButton",
        command=toggle_favori_depuis_card
    )
    btn_etoile.pack(side="left", padx=(0, 8))

    # 📄 Nom du fichier
    nom_lbl = ttk.Label(ligne, text=f"📄 {os.path.basename(fpath)}", font=("Segoe UI", 11, "bold"))
    nom_lbl.pack(side="left", anchor="w")



    # Double clic pour ouvrir
    propager_double_clic(card, ouvrir_depuis_carte)




# aperçu



def afficher_apercu_dans_card(filepath, categorie):
    try:
        ext = os.path.splitext(filepath)[1].lower()
        if ext == ".xlsx":
            df = pd.read_excel(filepath, engine="openpyxl")
        elif ext == ".xls":
            df = pd.read_excel(filepath, engine="xlrd")
        else:
            raise ValueError("Format non supporté")

        for widget in file_list.winfo_children():
            widget.destroy()

        card = ttk.Frame(file_list, style="FileCard.TFrame", padding=0)
        card.pack(fill="both", expand=False, padx=12, pady=10)

        # 💡 Bande supérieure : icône + nom du fichier (gros titre blanc sur fond noir)
        bande_titre = ttk.Frame(card, style="TitreApercu.TFrame", padding=(5, 4, 10, 20))

        bande_titre.pack(fill="x")

        icon_excel = Image.open("icons/excel.png").resize((24, 24))
        excel_icon = ImageTk.PhotoImage(icon_excel)
        bande_titre.image = excel_icon

        ligne_titre = ttk.Frame(bande_titre, style="TitreApercu.TFrame")
        ligne_titre.pack(anchor="center")

        icon_lbl = ttk.Label(ligne_titre, image=excel_icon, style="TitreApercu.TLabel")
        icon_lbl.pack(side="left", padx=(0, 8))

        titre_lbl = ttk.Label(
            ligne_titre,
            text=os.path.basename(filepath),
            style="TitreApercu.TLabel"
        )
        titre_lbl.pack(side="left")


        # 📊 Tableau
        table = ttk.Treeview(card, show="headings", height=12, style="Apercu.Treeview")
        table.pack(fill="x", expand=True)

        table["columns"] = list(df.columns)
        for col in df.columns:
            table.heading(col, text=col)
            table.column(col, anchor="center", width=120)

        for _, row in df.head(10).iterrows():
            table.insert("", "end", values=list(row))

        # 👇 Pied : chemin, date, bouton
        footer = ttk.Frame(card, style="FooterApercu.TFrame", padding=10)
        footer.pack(fill="x")

        chemin_et_date = ttk.Frame(footer, style="FooterApercu.TFrame")
        chemin_et_date.pack(side="left", fill="x", expand=True)

        chemin_lbl = ttk.Label(
            chemin_et_date,
            text=f"📁 {filepath}",
            style="FooterChemin.TLabel"
        )
        chemin_lbl.pack(anchor="w")

        modif = os.path.getmtime(filepath)
        date_str = pd.to_datetime(modif, unit='s').strftime("Modifié le : %d %B %Y à %H:%M")

        date_lbl = ttk.Label(
            chemin_et_date,
            text=f"🕒 {date_str}",

            style="Footer.TLabel"
        )
        date_lbl.pack(anchor="w")

        ouvrir_btn = ttk.Button(
            footer,
            text="📂 Ouvrir",
            bootstyle="success",
            command=lambda: ouvrir_dans_excel(filepath)
        )
        ouvrir_btn.pack(side="right")

    except Exception as e:
        messagebox.showerror("Erreur", f"Impossible d'afficher l'aperçu :\n{e}")



fichier_en_deplacement = {"path": None, "chemin": None}


def commencer_drag(event):
    item_id = tree.identify_row(event.y)
    if not item_id:
        return
    values = tree.item(item_id).get("values", [])
    if values:
        fichier_en_deplacement["path"] = values[0]
        fichier_en_deplacement["chemin"] = retrouver_chemin_du_fichier(values[0])
        tree.configure(cursor="fleur")  # 👈 curseur spécifique de déplacement



def survol_element_arborescence(event):
    item_id = tree.identify_row(event.y)

    # Supprime "hover" sur tous les éléments visibles
    def retirer_hover_recursif(iid):
        tree.item(iid, tags=tuple(tag for tag in tree.item(iid, "tags") if tag != "hover"))
        for child in tree.get_children(iid):
            retirer_hover_recursif(child)

    for root_item in tree.get_children():
        retirer_hover_recursif(root_item)

    if item_id:
        tags = tree.item(item_id, "tags")
        if isinstance(tags, str):
            tags = (tags,) if tags else ()
        if "hover" not in tags:
            tree.item(item_id, tags=tags + ("hover",))
        tree.configure(cursor="hand2")
    else:
        tree.configure(cursor="")



def deposer_fichier(event):
    global cible_surlignee
    tree.configure(cursor="hand2")  # ⬅️ Revenir au curseur normal

    if cible_surlignee:
        tags = tuple(tag for tag in tree.item(cible_surlignee, "tags") if tag != "hover-drop")
        tree.item(cible_surlignee, tags=tags)
        cible_surlignee = None

    if not fichier_en_deplacement["path"]:
        return

    item_id = tree.identify_row(event.y)
    if not item_id or tree.item(item_id).get("values"):
        return

    # ➤ Récupérer le nouveau chemin
    chemin_nouveau = []
    current_id = item_id
    while current_id:
        chemin_nouveau.insert(0, tree.item(current_id)["text"])
        current_id = tree.parent(current_id)

    # ✅ Corrige si on drop sur une catégorie sans "Fichiers"
    def trouver_chemin_avec_fichiers(donnees, chemin):
        courant = donnees
        for niveau in chemin:
            if niveau not in courant:
                return None
            courant = courant[niveau]

        # Si ce niveau a des fichiers, on garde
        if isinstance(courant, dict) and "Fichiers" in courant:
            return chemin

        # Sinon on cherche récursivement dans ses enfants
        def rechercher_enfant(chemin_base, contenu):
            if isinstance(contenu, dict):
                for sous_nom, sous_contenu in contenu.items():
                    sous_chemin = chemin_base + [sous_nom]
                    if isinstance(sous_contenu, dict) and "Fichiers" in sous_contenu:
                        return sous_chemin
                    elif isinstance(sous_contenu, dict):
                        trouv = rechercher_enfant(sous_chemin, sous_contenu)
                        if trouv:
                            return trouv
            return None

        return rechercher_enfant(chemin, courant)

    chemin_final = trouver_chemin_avec_fichiers(categories_fichiers, chemin_nouveau)

    if not chemin_final:
        messagebox.showwarning("Déplacement impossible", "Aucune sous-catégorie cible trouvée pour déposer ce fichier.")
    else:
        changer_categorie(
            fichier_en_deplacement["path"],
            fichier_en_deplacement["chemin"],
            chemin_final
        )

    fichier_en_deplacement["path"] = None
    fichier_en_deplacement["chemin"] = None






    fichier_en_deplacement["path"] = None
    fichier_en_deplacement["chemin"] = None







# ########################## Test Arborescence recursive

def obtenir_liste_fichiers_depuis_chemin(donnees, chemin):
    if not chemin:
        return []

    courant = donnees
    for niveau in chemin:
        if isinstance(courant, dict):
            courant = courant.get(niveau)
        else:
            return []

    # ✅ Si on arrive à un dict contenant "Fichiers", on retourne cette liste
    if isinstance(courant, dict) and "Fichiers" in courant:
        return courant["Fichiers"]
    return courant if isinstance(courant, list) else []


def ajouter_fichier(chemin, fichier):
    fichiers = obtenir_liste_fichiers_depuis_chemin(categories_fichiers, chemin)
    fichiers.append(fichier)



def supprimer_fichier_depuis_chemin(chemin, path):
    fichiers = obtenir_liste_fichiers_depuis_chemin(categories_fichiers, chemin)
    fichiers[:] = [f for f in fichiers if f.get("path") != path]



def basculer_favori(chemin, path):
    fichiers = obtenir_liste_fichiers_depuis_chemin(categories_fichiers, chemin)
    for f in fichiers:
        if f.get("path") == path:
            f["favori"] = not f.get("favori", False)
            return



def extraire_chemins(donnees, chemin_courant=None):
    if chemin_courant is None:
        chemin_courant = []

    chemins = []
    for nom, contenu in donnees.items():
        if isinstance(contenu, dict):
            chemins.extend(extraire_chemins(contenu, chemin_courant + [nom]))
        elif isinstance(contenu, list):
            chemins.append(chemin_courant + [nom])
    return chemins




def retrouver_chemin_du_fichier(fichier_path, donnees=None, chemin_courant=None):
    if donnees is None:
        donnees = categories_fichiers
    if chemin_courant is None:
        chemin_courant = []

    for nom, contenu in donnees.items():
        cont = contenu
        if isinstance(cont, dict):
            sous_chemin = retrouver_chemin_du_fichier(fichier_path, cont, chemin_courant + [nom])
            if sous_chemin:
                return sous_chemin
        elif isinstance(contenu, list):
            for f in contenu:
                if isinstance(f, dict) and f.get("path") == fichier_path:
                    return chemin_courant + [nom]
    return None


def get_chemin_selectionne():
    selection = tree.selection()
    if not selection:
        return []
    chemin = []
    item_id = selection[0]
    while item_id:
        chemin.insert(0, tree.item(item_id)["text"])
        item_id = tree.parent(item_id)
    return chemin






def handle_drop(event):
    fichiers = root.tk.splitlist(event.data)
    fichiers_excel = [f for f in fichiers if f.endswith((".xlsx", ".xls"))]

    if fichiers_excel:
        chemin = get_chemin_selectionne()
        if not chemin:
            messagebox.showwarning("Chemin requis", "Veuillez sélectionner une catégorie dans l'arborescence.")
            return
        for filepath in fichiers_excel:
            try:
                ext = os.path.splitext(filepath)[1].lower()
                if ext == ".xlsx":
                    df = pd.read_excel(filepath, engine="openpyxl")
                elif ext == ".xls":
                    df = pd.read_excel(filepath, engine="xlrd")
                else:
                    continue
                if filepath not in obtenir_liste_fichiers_depuis_chemin(categories_fichiers, chemin):
                    obtenir_liste_fichiers_depuis_chemin(categories_fichiers, chemin).append({"path": filepath, "favori": False})
            except Exception as e:
                messagebox.showerror("Erreur", f"Erreur avec {filepath} :\n{e}")
        sauvegarder_classement()
        maj_arborescence()
        afficher_fichiers_dans_categorie()






dernier_item_survole = [None]  # Utilisé comme variable globale mutable

def survol_element_arborescence(event):
    item_id = tree.identify_row(event.y)

    # ➤ Supprime "hover" de tous les éléments visibles
    def retirer_hover_recursif(iid):
        tree.item(iid, tags=tuple(tag for tag in tree.item(iid, "tags") if tag != "hover"))
        for child in tree.get_children(iid):
            retirer_hover_recursif(child)

    for root_item in tree.get_children():
        retirer_hover_recursif(root_item)

    # ➤ Applique "hover" + change le curseur si l’élément existe
    if item_id:
        tags = tree.item(item_id, "tags")
        if isinstance(tags, str):
            tags = (tags,)  # transforme en tuple
        elif tags is None:
            tags = ()
        if "hover" not in tags:
            tree.item(item_id, tags=tags + ("hover",))

        tree.configure(cursor="hand2")  # 👈 Curseur main activé
    else:
        tree.configure(cursor="")  # 👈 Curseur normal si hors élément



def filtrer_arborescence_favoris(donnees, parent=""):
    for nom, contenu in donnees.items():
        if isinstance(contenu, dict):
            # Vérifier si des favoris existent dans la branche
            if contient_favoris(contenu):
                noeud_id = tree.insert(parent, "end", text=nom, open=True, tags=("categorie",), image=icon_folder)
                filtrer_arborescence_favoris(contenu, noeud_id)
        elif isinstance(contenu, list):
            for fichier in contenu:
                if isinstance(fichier, dict) and fichier.get("favori", False):
                    nom_fichier = "⭐ " + os.path.basename(fichier["path"])
                    tree.insert(parent, "end", text=nom_fichier, values=[fichier["path"]], image=icon_file)

def contient_favoris(donnees):
    if isinstance(donnees, dict):
        for v in donnees.values():
            if contient_favoris(v):
                return True
    elif isinstance(donnees, list):
        return any(isinstance(f, dict) and f.get("favori", False) for f in donnees)
    return False


#recherche

def filtrer_arborescence_recherche(donnees, recherche, parent=""):
    recherche = recherche.lower()
    for nom, contenu in donnees.items():
        if isinstance(contenu, dict):
            if contient_fichier_recherche(contenu, recherche):
                noeud_id = tree.insert(parent, "end", text=nom, open=True, tags=("categorie",), image=icon_folder)
                filtrer_arborescence_recherche(contenu, recherche, noeud_id)
        elif isinstance(contenu, list):
            for fichier in contenu:
                if isinstance(fichier, dict):
                    fpath = fichier.get("path", "")
                    if recherche in os.path.basename(fpath).lower():
                        nom_fichier = ("⭐ " if fichier.get("favori", False) else "") + os.path.basename(fpath)
                        tree.insert(parent, "end", text=nom_fichier, values=[fpath], image=icon_file)



def contient_fichier_recherche(donnees, recherche):
    if isinstance(donnees, dict):
        return any(contient_fichier_recherche(v, recherche) for v in donnees.values())
    elif isinstance(donnees, list):
        return any(recherche in os.path.basename(f.get("path", "")).lower() for f in donnees if isinstance(f, dict))

    return False


def contient_fichier_recherche(donnees, recherche):
    if isinstance(donnees, dict):
        return any(contient_fichier_recherche(v, recherche) for v in donnees.values())
    elif isinstance(donnees, list):
        return any(recherche in os.path.basename(f.get("path", "")).lower() for f in donnees if isinstance(f, dict))
    return False


#recherche + favoris

def filtrer_arborescence_favoris_et_recherche(donnees, recherche, parent=""):
    recherche = recherche.lower()
    for nom, contenu in donnees.items():
        if isinstance(contenu, dict):
            if contient_favori_et_recherche(contenu, recherche):
                noeud_id = tree.insert(parent, "end", text=nom, open=True, tags=("categorie",), image=icon_folder)
                filtrer_arborescence_favoris_et_recherche(contenu, recherche, noeud_id)
        elif isinstance(contenu, list):
            for fichier in contenu:
                if isinstance(fichier, dict) and fichier.get("favori", False):
                    fpath = fichier.get("path", "")
                    if recherche in os.path.basename(fpath).lower():
                        nom_fichier = "⭐ " + os.path.basename(fpath)
                        tree.insert(parent, "end", text=nom_fichier, values=[fpath], image=icon_file)

def contient_favori_et_recherche(donnees, recherche):
    if isinstance(donnees, dict):
        return any(contient_favori_et_recherche(v, recherche) for v in donnees.values())
    elif isinstance(donnees, list):
        return any(
            isinstance(f, dict) and
            f.get("favori", False) and
            recherche in os.path.basename(f.get("path", "")).lower()
            for f in donnees
        )
    return False








# =========================================================== Interface ======================================================

from ttkbootstrap import Style

# Création de la fenêtre principale
root = TkinterDnD.Tk()
style = Style("darkly")


# Style général - cohérence WhatsApp Web
style.configure("TFrame", background="#161817")
style.configure("TLabel", background="#161817", foreground="#e9edef")

# Boutons principaux
style.configure("TButton", font=("Segoe UI", 10, "bold"), padding=6, relief="flat", borderwidth=0)
style.map("TButton", background=[("active", "#495057")], foreground=[("active", "white")])

# Bouton étoile
style.configure("Star.TButton", font=("Segoe UI", 10, "bold"), padding=2)

# Bouton d'import et ajout
style.configure("success.TButton", font=("Segoe UI", 10, "bold"))
style.configure("secondary.TButton", font=("Segoe UI", 10, "bold"))

# Entry (champ de recherche)
style.configure("Recherche.TEntry", font=("Segoe UI", 10), padding=8, relief="flat", borderwidth=1, fieldbackground="#1c1c1c", foreground="#e9edef")

# Treeview (arborescence)
style.configure("Treeview", font=("Segoe UI", 10), rowheight=30, background="#161817", fieldbackground="#161817", foreground="#e9edef", borderwidth=0)
style.configure("Treeview.Heading", font=("Segoe UI", 10, "bold"), background="#161817", foreground="#e9edef")
style.map("Treeview", background=[("selected", "#4c566a")])

# Scrollbar

style.layout("ModernScrollbar.Vertical.TScrollbar", [
    ('Vertical.Scrollbar.trough', {
        'children': [
            ('Vertical.Scrollbar.thumb', {'unit': '1', 'sticky': 'nswe'})
        ],
        'sticky': 'ns'
    })
])



style.configure("ModernScrollbar.Vertical.TScrollbar",
    troughcolor="#1c1c1c",
    background="#00ff99",       # ← couleur du "thumb"
    bordercolor="#1c1c1c",
    lightcolor="#1c1c1c",
    darkcolor="#1c1c1c",
    arrowcolor="#1c1c1c",
    relief="flat"
)

style.map("ModernScrollbar.Vertical.TScrollbar",
    background=[("active", "#666")],
    arrowcolor=[("active", "#fff"), ("!disabled", "#bbb")]
)

style.map("Vertical.TScrollbar", background=[("active", "#5a5f66")], arrowcolor=[("active", "white"), ("!disabled", "#adb5bd")])

# Cartes fichiers
style.configure("FileCard.TFrame", background="#3a3e44", relief="flat", borderwidth=1)
style.configure("FileCard.Hover.TFrame", background="#5a5f66", relief="solid", borderwidth=2)
style.configure("ZoneDroite.TFrame", background="#161817")
style.configure("secondary.TFrame", relief="groove", borderwidth=1)

# Font personnalisée catégorie
categorie_font = font.Font(family="Segoe UI", size=11, weight="bold")



# --- Style de l’aperçu à droite ---
style.configure("TitreApercu.TFrame", background="#161817")
style.configure("TitreApercu.TLabel", background="#161817", foreground="white", font=("Segoe UI", 13, "bold"))

style.configure("Apercu.Treeview", font=("Segoe UI", 10), background="#1e1e1e", fieldbackground="#1e1e1e", foreground="white", rowheight=28)
style.configure("Apercu.Treeview.Heading", font=("Segoe UI", 10, "bold"), background="#333333", foreground="white")

style.configure("FooterApercu.TFrame", background="#161817")
style.configure("FooterChemin.TLabel", background="#161817", foreground="#c0c0c0", font=("Segoe UI", 9, "italic"))
style.configure("Footer.TLabel", background="#161817", foreground="#a0a0a0", font=("Segoe UI", 9))











# --- Composants ---

icon_folder = charger_image("icons/folder.png")
icon_file = charger_image("icons/excel.png")
tree_images = [icon_folder, icon_file]

menu_contextuel = ttk.Menu(root, tearoff=0)

root.drop_target_register("DND_Files")
root.dnd_bind("<<Drop>>", handle_drop)

root.title("📊 Classificateur Excel - Explorateur")
root.geometry("950x600")

main_pane = ttk.PanedWindow(root, orient="horizontal")
main_pane.pack(fill="both", expand=True)

# --- Arborescence gauche ---
tree_frame = ttk.Frame(main_pane, padding=5, style="TFrame")
top_gauche = ttk.Frame(tree_frame, style="TFrame")
top_gauche.pack(fill="x", pady=(0, 5))

champ_recherche = ttk.Entry(top_gauche, width=30, style="Recherche.TEntry")
champ_recherche.insert(0, PLACEHOLDER_TEXT)
champ_recherche.pack(side="left", padx=(0, 5), fill="x", expand=True)
champ_recherche.bind("<FocusIn>", effacer_placeholder)
champ_recherche.bind("<FocusOut>", restaurer_placeholder)
champ_recherche.bind("<KeyRelease>", lambda e: [maj_arborescence(), afficher_fichiers_dans_categorie()])

affiche_favoris = False

def toggle_affichage_favoris():
    global affiche_favoris
    affiche_favoris = not affiche_favoris
    nb = sum(1 for c in extraire_chemins(categories_fichiers) for f in obtenir_liste_fichiers_depuis_chemin(categories_fichiers, c) if isinstance(f, dict) and f.get("favori", False))
    txt = f"⭐ Favoris ({nb})" if affiche_favoris else "⭐ Favoris"
    btn_favoris.config(text=txt, bootstyle="warning" if affiche_favoris else "warning-outline")
    maj_arborescence()
    afficher_fichiers_dans_categorie()

btn_favoris = ttk.Button(top_gauche, text="⭐ Favoris", bootstyle="warning-outline", command=toggle_affichage_favoris)
btn_favoris.pack(side="left")

tree = ttk.Treeview(tree_frame, show="tree")
tree.tag_configure("categorie", font=categorie_font, foreground="lightblue")
tree.tag_configure("hover", background="#1e1e1e", foreground="#66ff99", font=("Segoe UI", 10, "bold"))
tree.tag_configure("hover-drop", background="#4c5c68", font=("Segoe UI", 10, "bold"))

tree.bind("<Motion>", survol_element_arborescence)
tree.bind("<ButtonPress-1>", commencer_drag)
tree.bind("<ButtonRelease-1>", deposer_fichier)
tree.bind("<<TreeviewSelect>>", afficher_fichiers_dans_categorie)
tree.bind("<Button-3>", afficher_menu_contextuel)
tree.bind("<Double-1>", ouvrir_fichier_depuis_tree)

tree.pack(fill="both", expand=True, side="left")
tree_scroll = ttk.Scrollbar(
    tree_frame,
    orient="vertical",
    command=tree.yview,
    style="ModernScrollbar.Vertical.TScrollbar"
)


tree.configure(yscroll=tree_scroll.set)
tree_scroll.pack(side="right", fill="y")
main_pane.add(tree_frame, weight=1)

# --- Zone de droite ---
file_frame = ttk.Frame(main_pane, padding=10, style="ZoneDroite.TFrame")
file_list = ttk.Frame(file_frame, style="ZoneDroite.TFrame")
file_list.pack(fill="both", expand=True)
main_pane.add(file_frame, weight=3)

# --- TopBar boutons ---
topbar = ttk.Frame(root)
topbar.pack(side="top", fill="x", pady=5)

btn_importer = ttk.Button(topbar, text="📁 Importer fichiers Excel", bootstyle="success", command=importer_fichiers)
btn_ajouter_categorie = ttk.Button(topbar, text="➕ Ajouter une catégorie", bootstyle="secondary", command=ajouter_categorie)
btn_importer.pack(side="left", padx=5)
btn_ajouter_categorie.pack(side="left")




root.mainloop()
