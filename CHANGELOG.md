# Journal des modifications

Toutes les modifications notables de ce projet sont consignées dans ce fichier.

## 1.0.0 (2026-11-27)

### Ajouté

- Script `Get-HiBobReadiness.ps1` en lecture seule tiré de l’article.
- Inventaire des tâches de synchronisation des applications dont le nom correspond à `NamePattern`.
- Inventaire des flux de travail de cycle de vie avec leur catégorie et leur état.
- Couverture des attributs RH des comptes membres actifs avec détection des identifiants d’employé manquants ou en double.
- Objet de résumé retourné dans le pipeline et export de trois fichiers CSV.
- Rapport HTML facultatif avec `-HtmlReport`.
- Prise en charge de `-WhatIf` et de `-Confirm` pour les écritures locales.
- Paramètre `-KeepConnection` pour conserver la session Microsoft Graph.
- Aide basée sur les commentaires.
