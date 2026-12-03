# Sagemapli — Extraction d’un cahier de tests PDF vers Excel

J’ai développé Sagemapli pendant mon stage chez Sagemcom en Tunisie pour automatiser la reprise de spécifications de test dans Excel. À partir d’un cahier de tests au format PDF, l’application retrouve les tableaux Bluetooth, Wi-Fi et ICT, puis reporte leurs valeurs dans les cellules prévues d’un classeur modèle.

## Données extraites

| Famille de tests | Données prises en charge | Feuille Excel |
|---|---|---|
| Bluetooth | Émission (TX) et réception (RX) | `BWC` |
| Wi-Fi 2,4 GHz | Émission et réception | `BWC` |
| Wi-Fi 5 GHz | Émission | `BWC` |
| ICT (tests en circuit) | Trois colonnes du tableau de spécifications, recopiées à partir de la cellule `A3` | `ICT` |

## Du PDF au classeur

1. **Préparer le classeur.** L’application copie le modèle `icttemplate.xlsx` vers `icp.xlsx`. Chaque extraction repart du modèle et remplace le fichier de sortie précédent.
2. **Localiser les tableaux.** Chaque famille de tests dispose de son propre script. Celui-ci parcourt le texte de `icp.pdf` avec PyPDF2 et cherche un repère propre à sa section. Par exemple, `test2grx.py` recherche `Test RX_2G_1` pour retrouver les spécifications de réception Wi-Fi 2,4 GHz.
3. **Reporter les valeurs.** Une fois la page localisée, `tabula-py` en extrait les tableaux. Le script sélectionne les colonnes utiles, puis `openpyxl` écrit les valeurs dans le classeur. Pour les tests radio, les seuils minimum et maximum occupent les colonnes `D` et `E` de la feuille `BWC`.

Les scripts s’appuient sur la structure du cahier de tests fourni. Si les titres de section, la disposition des tableaux ou le modèle Excel changent, les repères et les cellules de destination doivent être adaptés.

## Lancer l’application

L’interface graphique se trouve dans `testtk.py`. Elle utilise Python, Tkinter et CustomTkinter. L’extraction des tableaux PDF nécessite également Java.

**Deux ressources graphiques sont absentes du dépôt** : `bg.png` et `LogoSagem.ico`. Pour lancer l’interface, il faut les placer dans le répertoire du projet ou retirer de `testtk.py` les appels qui les chargent.

Depuis la racine du dépôt, avec Python, Tkinter et Java disponibles :

```sh
python -m pip install PyPDF2 tabula-py openpyxl customtkinter Pillow
python testtk.py
```

Le premier bouton **START** ouvre la fenêtre d’extraction. Le second lance le traitement de `icp.pdf`. Dans cette version, le champ **Product ID** ne change pas le fichier utilisé.

Le résultat se trouve dans **`icp.xlsx`**. Après l’extraction, vérifier les feuilles `BWC` et `ICT` : certains scripts peuvent signaler une réussite même si le repère recherché est absent du PDF.
