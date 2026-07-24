# Microsoft Office 2021 Professional Plus LTSC Installer — Documentation de Production

Ce répertoire contient les scripts et configurations requis pour assembler les deux versions de production de l'installeur hybride pour **Microsoft Office 2021 Professional Plus LTSC (Volume)**.

---

## 📁 Structure du Projet
* **📁 Office/** : Dossier contenant les fichiers d'installation hors-ligne français pré-téléchargés depuis le CDN Microsoft.
* **📄 setup.exe** : Utilitaire officiel Office Deployment Tool (ODT) de Microsoft.
* **📄 download-fr.xml** : Configuration XML ODT utilisée pour pré-télécharger le pack de fichiers français.
* **📄 installer.iss** : Script Inno Setup de la version **FR Offline** (~3,2 Go).
* **📄 installer_online.iss** : Script Inno Setup de la version **Multilingual Online** (~4 Mo).
* **📄 build.ps1** : Script PowerShell pour compiler la version FR Offline.
* **📄 build_online.ps1** : Script PowerShell pour compiler la version Multilingual Online.
* **📁 Output/** : Dossier de sortie contenant les exécutables de production finaux.

---

## ⚙️ Logique Technique & Règles Système Implémentées

### 1. Modèle Hybride de Langues
* **Français (FR) :** Les fichiers d'installation sont embarqués directement dans le binaire d'installation. L'utilisateur peut installer Office 2021 en français sans aucune connexion Internet (les fichiers sont extraits dans `{tmp}`).
* **Autres langues (EN, ES, PT, DE) :** L'extraction des fichiers locaux français est ignorée. L'installeur vérifie la connexion Internet active et ordonne à `setup.exe` de télécharger les fichiers de la langue sélectionnée en temps réel depuis le CDN Microsoft.

### 2. Masquage de la Console Noire de Commande
Afin de fluidifier l'expérience client et d'éviter d'effrayer l'utilisateur non-technique, l'exécution d'ODT s'effectue avec le drapeau d'Inno Setup :
👉 `runminimized waituntilterminated`
La console CMD noire s'exécute ainsi réduite dans la barre des tâches. L'utilisateur ne voit sur son écran principal que le logo orange et la barre d'avancement graphique officielle de Microsoft Office.

### 3. Algorithme de Détection de Conflit Intelligent (Pascal `[Code]`)
* L'installeur interroge la clé de registre `ProductReleaseIds` sous :
  `HKLM\SOFTWARE\Microsoft\Office\ClickToRun\Configuration`
* **Si une suite Office complète est présente :** L'installeur affiche un avertissement critique recommandant fortement une désinstallation préalable pour éviter les erreurs d'activation et de base de registre.
* **Si seuls Microsoft Project ou Microsoft Visio autonomes sont présents :** L'algorithme ignore le conflit et laisse l'installation se dérouler sans aucun avertissement bloquant (exclusion des standalones).

### 4. Forçage de Redirection Presellia.com
Si le système requiert un redémarrage à la fin de l'installation et que l'utilisateur clique sur le choix par défaut de Windows : **"Non, je préfère redémarrer mon ordinateur plus tard"** puis ferme l'installeur :
* L'événement de fermeture `DeinitializeSetup` intercepte ce choix et lance automatiquement le navigateur par défaut de l'utilisateur sur le site :
  👉 **`https://presellia.com`** pour présenter d'autres licences ou solutions d'activation.

---

## 🛠️ Instructions de Compilation

### Prérequis
* Avoir installé **Inno Setup 6** dans son répertoire par défaut (`C:\Users\THINKPAD L15\AppData\Local\Programs\Inno Setup 6`).

### Compilation de la version Hors-Ligne (Français Offline)
1. Ouvrez une console PowerShell dans ce dossier.
2. Exécutez le script :
   ```powershell
   .\build.ps1
   ```
3. Le fichier final de production sera généré sous :
   👉 `Output\Microsoft_Office_2021_Professional_Plus_LTSC_FR_Offline_x64.exe`

### Compilation de la version En Ligne (Multilingue Online)
1. Ouvrez une console PowerShell dans ce dossier.
2. Exécutez le script :
   ```powershell
   .\build_online.ps1
   ```
3. Le fichier final de production sera généré sous :
   👉 `Output\Microsoft_Office_2021_Professional_Plus_LTSC_Multilingual_Online_x64.exe`
