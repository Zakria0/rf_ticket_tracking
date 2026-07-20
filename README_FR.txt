RF Ticket Tracker — Guide d'utilisation
========================================
Orange Maroc | Réseau Radio SD


PRÉREQUIS
---------
Aucun.  L'outil est autonome (aucune installation Python nécessaire).


STRUCTURE DES DOSSIERS
-----------------------
Après avoir extrait le fichier .zip, vous devez avoir :

  rf_ticket_tracker_windows/
    rf_ticket_tracker.exe     ← Programme principal
    rf_config.json            ← Configuration (ne pas modifier)
    LANCER.bat                ← Alternative : lancement en ligne de commande
    README_FR.txt             ← Ce fichier
    input/                    ← Déposez ici les fichiers hebdomadaires
    reference/                ← Fichiers de référence (voir ci-dessous)
    output/                   ← Les rapports générés apparaîtront ici
    backups/                  ← Sauvegardes automatiques (ne pas toucher)
    logs/                     ← Journaux d'erreurs (en cas de problème)


DÉMARRAGE RAPIDE
----------------
1. Copiez vos fichiers "TT en cours Orange maroc SD DD_MM_YYYY.xlsx"
   dans le dossier  →  input/

2. Assurez-vous que ces deux fichiers sont dans le dossier  →  reference/
     • Data SD_Plan d'été.xlsx
     • Alarm_Keywords_Matching.xlsx

3. Double-cliquez sur  rf_ticket_tracker.exe

4. La fenêtre s'ouvre.  Vérifiez les chemins (déjà pré-remplis par défaut)
   puis cliquez sur  ▶ Lancer l'analyse

5. Quand c'est terminé, les rapports se trouvent dans  output/ :
     • Update_Status_output.xlsx         → Rapport de backlog (toutes équipes)
     • output_presta/TT_BTScom.xlsx      → Tickets BTScom par semaine
     • output_presta/TT_Nomatis.xlsx     → Tickets Nomatis par semaine
     • output_presta/TT_Circet.xlsx      → Tickets Circet par semaine
     • output_charts/RF_Analytics_Report.xlsx → Dashboard graphiques


SAUVEGARDES AUTOMATIQUES
------------------------
À chaque exécution, le programme crée automatiquement des sauvegardes :

  backups/
    inputs/
      2026-07-20_10-15-00/    ← Copie de tous les fichiers d'entrée
    outputs/
      2026-07-20_10-15-30/    ← Copie de tous les rapports générés
    logs/
      rf_tracker_2026-07-20.log  ← Journal détaillé

Les 30 dernières sessions sont conservées.  Les plus anciennes sont supprimées
automatiquement.  VOS DONNÉES NE SONT JAMAIS ÉCRASÉES.


RÉSOLUTION DE PROBLÈMES
-----------------------
❌ "Fichier introuvable"
   → Vérifiez que le fichier mentionné est bien dans le bon dossier.

❌ "Fichier Excel invalide ou corrompu"
   → Ouvrez le fichier dans Excel, enregistrez-sous un nouveau nom,
     puis relancez l'analyse.

❌ "Aucun fichier hebdomadaire trouvé"
   → Les fichiers dans input/ doivent commencer par "TT en cours Orange maroc SD"
     et avoir l'extension .xlsx

❌ Erreur inattendue
   → Consultez le fichier journal dans backups/logs/
     et transmettez-le à votre responsable technique.


MISE À JOUR
-----------
Pour obtenir une nouvelle version :
  1. Téléchargez le nouveau fichier .zip depuis la page GitHub Releases
  2. Extrayez-le dans un nouveau dossier
  3. Copiez votre dossier "input/" et "reference/" dans le nouveau dossier
  4. Vos anciennes sauvegardes (backups/) restent dans l'ancien dossier


Support technique : transmettre le fichier backups/logs/rf_tracker_*.log
