# Demarrage Rapide - LiveWebNQ v2.1.0

## Installation (deja faite)

Le plugin est compile et installe :
- Fichier : `build\LiveWebNQ.ppam`
- Emplacement : `%APPDATA%\Microsoft\PowerPoint\XLSTART\LiveWebNQ.ppam`

---

## Utilisation

1. **Ouvrir PowerPoint** (le plugin se charge automatiquement)
2. Ouvrir ou creer une presentation avec au moins une diapositive
3. Aller dans l'onglet **Complements** du ruban
4. Cliquer **Inserer Page Web**
5. Saisir l'URL (ex: `https://www.google.com`)
6. La page web s'affiche dans la diapositive
7. Lancer le **Diaporama** pour interagir avec la page

---

## Boutons disponibles (onglet Complements)

| Bouton | Action |
|---|---|
| Inserer Page Web | Insere un navigateur dans la slide |
| Changer URL | Change l'URL du navigateur existant |
| Actualiser | Rafraichit la page |
| Supprimer Web | Retire le navigateur de la slide |
| A propos | Info du plugin |

---

## Compilation (si besoin de recompiler)

```powershell
cd X:\LiveWebPPTX
C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe -ExecutionPolicy Bypass -File compile_winps.ps1
```

Necessite Windows PowerShell 5.1 (pas pwsh) et PowerPoint 2019+.

---

## Structure

```
LiveWebPPTX/
+-- src/
|   +-- ModuleUtils.bas
|   +-- ThisPresentation.bas
|   +-- ModuleWebForm.bas
+-- build/
|   +-- LiveWebNQ.ppam
+-- compile_winps.ps1
+-- README.md
+-- QUICKSTART.md
```

---

## Si ca ne marche pas

### Barre LiveWeb absente
- Verifier : `%APPDATA%\Microsoft\PowerPoint\XLSTART\LiveWebNQ.ppam` existe
- Activer les macros : Fichier > Options > Centre de gestion de la confidentialite > Macros
- Redemarrer PowerPoint

### Erreur WebBrowser
- Fichier > Options > Centre de gestion de la confidentialite > ActiveX
- Choisir : M'avertir avant d'activer tous les controles
- Verifier fonctionnalite IE dans Windows

### Logs
```
Win+R > %APPDATA%\LiveWebNQ\log.txt
```

---

**Version:** 2.1.0 | **Documentation complete :** [README.md](README.md)
