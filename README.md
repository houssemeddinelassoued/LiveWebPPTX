# LiveWebNQ - Navigateur Web integre pour PowerPoint

Plugin PowerPoint qui insere des pages web directement dans les diapositives. Le navigateur est interactif en mode Diaporama.

**Version:** 2.1.0 | **Format:** LiveWebNQ.ppam | **Compatibilite:** PowerPoint 2019+

---

## Fonctionnalites

- Insere une page web directement dans la diapositive courante (controle WebBrowser ActiveX)
- Page interactive en mode Diaporama (clics, scroll, liens)
- Barre d'outils **LiveWeb** dans l'onglet **Complements** du ruban
- Navigation, changement d'URL, actualisation, suppression
- Logs de diagnostic dans `%APPDATA%\LiveWebNQ\log.txt`

---

## Structure du Projet

```
LiveWebPPTX/
+-- src/
|   +-- ModuleUtils.bas        # Utilitaires (logs, validation, registre)
|   +-- ThisPresentation.bas   # Module principal (menu, demarrage)
|   +-- ModuleWebForm.bas      # Navigateur web integre
+-- build/
|   +-- LiveWebNQ.ppam         # Plugin compile
+-- compile_winps.ps1          # Script de compilation (Windows PS 5.1)
+-- README.md                  # Cette documentation
+-- QUICKSTART.md              # Demarrage rapide
```

---

## Installation

### Option A : Automatique (deja fait)

Le plugin est compile et installe automatiquement dans :
```
%APPDATA%\Microsoft\PowerPoint\XLSTART\LiveWebNQ.ppam
```

Redemarrez PowerPoint et l'onglet **Complements** affichera la barre **LiveWeb**.

### Option B : Manuelle

1. Copier `build\LiveWebNQ.ppam` vers `%APPDATA%\Microsoft\PowerPoint\XLSTART\`
2. Redemarrer PowerPoint
3. L'onglet **Complements** affiche les boutons LiveWeb

### Option C : Via le gestionnaire de complements

1. **Fichier** > **Options** > **Complements**
2. En bas : **Gerer** > **Complements PowerPoint** > **Atteindre...**
3. **Ajouter un nouveau...** > Naviguer vers `build\LiveWebNQ.ppam`
4. Cocher et valider

---

## Configuration requise

### Activer les macros
1. **Fichier** > **Options** > **Centre de gestion de la confidentialite**
2. **Parametres du Centre...** > **Parametres des macros**
3. Selectionner : **Activer toutes les macros**

### Activer l'acces VBA
1. **Fichier** > **Options** > **Centre de gestion de la confidentialite**
2. **Parametres du Centre...** > **Editeur Visual Basic**
3. Cocher : **Approuver l'acces au modele objet VBA**

### ActiveX (si erreur d'insertion)
1. **Fichier** > **Options** > **Centre de gestion de la confidentialite**
2. **Parametres du Centre...** > **Parametres ActiveX**
3. Choisir : **M'avertir avant d'activer tous les controles**

---

## Utilisation

### Via la barre d'outils (recommande)

Apres installation, l'onglet **Complements** du ruban affiche :

| Bouton | Action |
|---|---|
| **Inserer Page Web** | Demande l'URL et insere le navigateur dans la diapositive |
| **Changer URL** | Change l'URL du navigateur existant |
| **Actualiser** | Rafraichit la page web |
| **Supprimer Web** | Supprime le navigateur de la diapositive |
| **A propos** | Informations sur le plugin |

### Workflow typique

1. Ouvrir une presentation avec au moins une diapositive
2. Onglet **Complements** > **Inserer Page Web**
3. Saisir l'URL (ex: `https://www.google.com`)
4. Le navigateur occupe toute la diapositive
5. Lancer le **Diaporama** pour interagir avec la page

---

## Compilation

### Prerequis
- Windows PowerShell 5.1 (pas PowerShell 7/pwsh)
- PowerPoint 2019+ installe
- Acces VBA active (voir Configuration ci-dessus)

### Compiler
```powershell
cd X:\LiveWebPPTX
C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe -ExecutionPolicy Bypass -File compile_winps.ps1
```

Le script :
1. Lance PowerPoint en arriere-plan
2. Cree une presentation vide
3. Importe les 3 modules .bas
4. Sauvegarde en .pptm
5. Convertit en .ppam (patch du Content-Type dans le ZIP)
6. Installe dans XLSTART

---

## Architecture Technique

### ModuleWebForm.bas
- Point d'entree : `ShowLiveWebForm()`
- Insere un controle OLE `Shell.Explorer.2` (WebBrowser ActiveX) dans la diapositive
- Fallback sur `Shell.Explorer` si la version 2 n'est pas disponible
- Verifie la disponibilite du controle avant insertion
- Gere la navigation, l'actualisation et la suppression

### ThisPresentation.bas
- `AutoExec()` / `AutoOpen()` : cree la barre d'outils CommandBar "LiveWeb"
- `AutoExit()` : nettoie la barre et ferme les navigateurs
- La barre apparait dans l'onglet Complements du ruban PowerPoint

### ModuleUtils.bas
- `LogEvent()` : journalisation dans `%APPDATA%\LiveWebNQ\log.txt`
- `IsValidURL()` : validation basique d'URL
- Fonctions registre, fichiers, version

---

## Depannage

### La barre LiveWeb n'apparait pas
1. Verifier que `LiveWebNQ.ppam` est dans `%APPDATA%\Microsoft\PowerPoint\XLSTART\`
2. Verifier que les macros sont activees
3. Redemarrer PowerPoint
4. Verifier l'onglet **Complements** (pas Insertion > Mes complements)

### Erreur d'insertion du navigateur
1. Verifier les parametres ActiveX (voir Configuration)
2. Verifier que Internet Explorer / mode IE est active dans les fonctionnalites Windows
3. Consulter les logs : `%APPDATA%\LiveWebNQ\log.txt`

### Le navigateur ne charge pas la page
1. Verifier la connexion Internet
2. Verifier l'URL (doit inclure `https://`)
3. Verifier le pare-feu (PowerPoint doit etre autorise)

### Logs de diagnostic
```
Win+R > %APPDATA%\LiveWebNQ\log.txt
```

---

## Historique des versions

### v2.1.0 (Actuelle)
- Navigateur web integre dans les diapositives (WebBrowser ActiveX OLE)
- Barre d'outils LiveWeb dans l'onglet Complements
- Format .ppam (compilation automatisee)
- Verification de disponibilite du controle WebBrowser
- Plus besoin de lancer via VBA (Alt+F11)

### v1.0.3
- Fallback navigateur 3 niveaux (IE, Shell, WScript)
- Ouverture dans navigateur externe
- Correction logs et variables dupliquees

### v1.0.2
- Elimination des fichiers .frm
- Approche 100% modules .bas

### v1.0.0
- Version initiale

---

**Version:** 2.1.0 | **Format:** .ppam | **Logs:** `%APPDATA%\LiveWebNQ\log.txt`
