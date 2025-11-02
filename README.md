
# CallPlanner PRO (lite)

Prototype fonctionnel **100% local** pour tester : import d’un planning Excel/CSV, saisie des besoins téléphoniques (T1..T5) et des souhaits collaborateurs, **calcul automatique** des affectations **TEL** selon contraintes (événements/chat/congés), **alertes** et **export Excel**.
Inclut un mini workflow de **demande d’échanges** (collaborateur -> manager).

## 🚀 Démarrage
```bash
npm install
npm start
```
Puis ouvrez: http://localhost:3000

## 📁 Structure
- `/public` : interface web (index = assistant de planification, manager = approbation échanges)
- `/server/server.js` : API Express (in-mémoire pour la démo)
- `/templates` : modèles (planning_template.csv)

## ⚙️ Fonctions clés
- **Import Excel/CSV** du planning vierge (ou partiellement rempli) d'une unité
- **Saisie besoins TEL** (T1..T5 par jour) & **souhaits collaborateurs**
- **Auto-assignation** TEL respectant indisponibilités (chat, congés, formation, réunion)
- **Alertes** : manques de couverture, conflits, doublons, souhaits non respectés
- **Export Excel** du planning complété
- **Échanges de plages** : demande (agent) -> approbation (manager) -> mise à jour planning

## 📌 Hypothèses de démo
- Données persistées **en mémoire** (réinitialisées au redémarrage)
- Import accepté: `.xlsx` ou `.csv` (format modèle fourni)
- Création d’unité libre + nombre d’agents libre

## 🔒 Vers la prod (pistes)
- Authentification (JWT) + rôles (owner/manager/collaborateur)
- Base Postgres + multi-entreprises (org_id)
- Webhooks Microsoft Teams
- Export PDF et dashboards avancés
