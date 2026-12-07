# Priorité Bonneville — complément Outlook

Complément Web pour Outlook qui ajoute un niveau de priorité, l'état Confidentiel et, au besoin, un numéro de projet au début de l'objet des courriels. Chez les destinataires de Bonneville, des règles de réception côté serveur appliquent les catégories de couleur correspondantes.

| Niveau | Objet sans projet | Objet avec projet | Catégorie chez le destinataire |
|---|---|---|---|
| Urgent | `🔴 URGENT - Objet` | `🔴 URGENT - R 20871 - Objet` | Priorité · Urgent (rouge) |
| P1 | `🟠 P1 - Objet` | `🟠 P1 - GP 12345 - Objet` | Priorité · P1 (orange) |
| P2 | `🟡 P2 - Objet` | `🟡 P2 - R 20871 - Objet` | Priorité · P2 (jaune) |
| P3 | `🟢 P3 - Objet` | `🟢 P3 - GP 12345 - Objet` | Priorité · P3 (vert) |
| Info | `🔵 INFO - Objet` | `🔵 INFO - GP 12345 - Objet` | Priorité · Info (bleu foncé) |

**Confidentiel est un état**, qui s'ajoute au niveau ou s'utilise seul ; le cadenas et le mot CONFIDENTIEL passent en avant de tout :

- `🔒 CONFIDENTIEL 🟠 P1 - GP 12345 - Objet` : catégories « Priorité · P1 » et « CONFIDENTIEL » (mauve)
- `🔒 CONFIDENTIEL - Objet` : catégorie « CONFIDENTIEL »

R = Résidentiel, GP = Grands Projets, suivis d'un espace et du numéro (chiffres seulement). Le type est facultatif : sans R ni GP, le numéro s'écrit seul, par exemple `🟠 P1 - 12345 - Objet`. Un nombre placé juste après le niveau est lu comme un numéro de projet. La balise est placée au début de l'objet, après RE: ou TR: dans une réponse ou un transfert. La pastille de couleur rend le niveau visible dans la liste des courriels de tous les destinataires, même externes.

**Priorité tapée à la main.** Le complément reconnaît une priorité écrite directement au début de l'objet, y compris après `RE:`, `RE :`, `TR:` ou `TR :` dans une réponse ou un transfert, en majuscules ou en minuscules. Après le niveau, après CONFIDENTIEL et après le numéro de projet, le séparateur peut être un tiret (court, long ou cadratin) ou des deux-points, avec ou sans espaces :

| Tapé à la main | Reconnu comme |
|---|---|
| `P3-Objet`, `P3 -Objet`, `P3- Objet`, `P3 - Objet`, `P3 – Objet` | P3 |
| `P3:Objet`, `P3 : Objet` | P3 |
| `p1-GP12345-Livraison`, `P1:R 20871:Livraison`, `p2 - 12345: x` | P1 projet GP 12345, P1 projet R 20871, P2 projet 12345 |
| `confidentiel p1:x`, `CONFIDENTIEL-P3-x`, `confidentiel:Dossier` | Confidentiel + P1, Confidentiel + P3, Confidentiel seul |

Il n'y a aucune exception : `Info-lettre de décembre` ou `P1-Fall Cottage Life Show` sont lus comme des priorités (Info, P1).

Quand une priorité est détectée, le complément ne demande rien (ni bannière de choix, ni rappel) et **ne réécrit jamais l'objet** : le courriel part exactement tel que l'auteur l'a écrit. Seule une action dans le panneau (clic sur un niveau, Confidentiel, projet ou Retirer) écrit la forme complète, `🔒 CONFIDENTIEL 🟠 P1 - GP 12345 - Livraison`.

Une réponse ou un transfert **sans** priorité est traité comme un nouveau courriel : bannière « Aucune priorité choisie » et rappel à l'envoi.

Le complément fonctionne dans l'Outlook classique et le nouvel Outlook pour Windows, et dans Outlook sur le Web, en rédaction. Sur Android et iPhone, la balise se tape à la main ; elle part telle quelle (sans pastille ni cadenas), et les règles de réception la reconnaissent quand même.

## Fonctionnement

À la création d'un courriel (nouveau, réponse, transfert), une bannière apparaît en haut du message avec le bouton « Choisir la priorité ». Il ouvre le panneau latéral, aussi accessible par le bouton « Priorité » du ruban (sous « Applications » dans Outlook sur le Web et le nouvel Outlook). Si l'objet a déjà une balise, la bannière l'affiche avec « Modifier ».

Dans le panneau :
- un clic sur un niveau (Urgent, P1, P2, P3, Info) écrit la balise dans l'objet tout de suite ; une balise existante est remplacée à sa place ;
- la case **Confidentiel** ajoute ou retire « 🔒 CONFIDENTIEL » au début ;
- la section **Projet** (Résidentiel ou Grands Projets, facultatif, puis le numéro) : après le choix du niveau, le curseur se place dans le numéro ; Entrée ou un clic ailleurs l'applique ;
- **Retirer** enlève toute la balise ;
- **Options**, en haut à droite, ouvre les options de l'utilisateur.

Si un courriel part sans priorité détectée, Outlook affiche un rappel au moment de l'envoi : on peut choisir une priorité ou envoyer quand même. L'envoi n'est jamais bloqué.

## Contenu du dépôt

```
manifest.template.xml   Gabarit du manifeste (jeton {{BASE_URL}})
manifest.xml            Manifeste généré pour GitHub Pages
config.json             Adresse d'hébergement (production et développement)
src/                    Panneau, gestionnaires d'événements, logique de balise
assets/                 Icônes
scripts/                Scripts PowerShell (manifeste, catégories, règles, mise en forme)
tests/tag.test.js       Tests de la logique de balise (node tests/tag.test.js)
GUIDE-TI.md             Procédure de déploiement pour les TI
```

Aucune étape de compilation : les fichiers de `src/` sont publiés tels quels. Office.js est chargé depuis le réseau de Microsoft.

## Essai personnel

Les étapes ci-dessous ne demandent aucun droit d'administrateur.

### 1. Publier sur GitHub Pages

1. Créer le dépôt public `PrioriteOutlook` sous le compte `EricGloutnez` et y pousser le contenu de ce dossier.
2. Dans le dépôt : Settings > Pages > Source « Deploy from a branch », branche `main`, dossier `/ (root)`.
3. Attendre la publication, puis vérifier que cette page s'ouvre dans un navigateur :
   `https://ericgloutnez.github.io/PrioriteOutlook/src/taskpane.html`

Avec GitHub CLI :

```powershell
gh repo create PrioriteOutlook --public --source . --push
gh api -X POST repos/EricGloutnez/PrioriteOutlook/pages -f "source[branch]=main" -f "source[path]=/"
```

### 2. Générer le manifeste

`manifest.xml` est déjà généré pour l'adresse ci-dessus. Pour une autre adresse, modifier `config.json`, puis :

```powershell
.\scripts\Generer-Manifeste.ps1
```

### 3. Charger le complément dans Outlook (chargement manuel)

1. Ouvrir `https://aka.ms/olksideload` dans un navigateur, connecté au compte Bonneville. La fenêtre des compléments d'Outlook sur le Web s'ouvre.
2. Mes compléments > Compléments personnalisés > Ajouter un complément personnalisé > À partir d'un fichier.
3. Choisir `manifest.xml`, puis confirmer.
4. Le complément apparaît aussi dans l'Outlook classique et le nouvel Outlook du même compte après quelques minutes (redémarrer Outlook au besoin).

### 4. Simuler le résultat chez le destinataire

Les couleurs viennent des catégories et des règles de réception. Pour l'essai, deux possibilités.

Dans Outlook : créer les catégories « Priorité · Urgent », « Priorité · P1 », « Priorité · P2 », « Priorité · P3 », « Priorité · Info » et « CONFIDENTIEL » avec leur couleur, puis une règle par niveau, « si l'objet contient `P1-`, `P1 -`, `P1:` ou `P1 :`, classer dans la catégorie Priorité · P1 » (pour Confidentiel : `CONFIDENTIEL-`, `CONFIDENTIEL -`, `CONFIDENTIEL:`, `CONFIDENTIEL P1`, etc.).

Par PowerShell, sur votre propre boîte, si votre compte le permet :

```powershell
.\scripts\Creer-Categories.ps1 -Boites votre.adresse@bonneville.ca -WhatIf
.\scripts\Creer-Categories.ps1 -Boites votre.adresse@bonneville.ca
.\scripts\Creer-ReglesReception.ps1 -Boites votre.adresse@bonneville.ca -WhatIf
.\scripts\Creer-ReglesReception.ps1 -Boites votre.adresse@bonneville.ca
```

Ensuite, s'envoyer des courriels avec chaque niveau et vérifier la couleur.

## Options de l'utilisateur

Le lien « Options » du panneau ouvre les options. Ils sont enregistrés dans la boîte aux lettres et suivent l'utilisateur d'un poste à l'autre.

| Option | Défaut | Effet |
|---|---|---|
| Bannière et rappel à l'envoi | Activé | Désactivé : ni bannière ni rappel ; le bouton du ruban reste disponible. |
| Demander un numéro de projet | Désactivé | Activé : la section Projet est toujours visible et le curseur s'y place après le choix du niveau. Désactivé : la section est masquée ; le lien « Ajouter un projet » l'affiche au besoin. |
| Type de projet par défaut | Aucun | Résidentiel ou Grands Projets est présélectionné, et reste modifiable. |

Si la balise du courriel contient déjà un projet (par exemple dans une réponse), la section Projet s'affiche toujours, préremplie.

## Retirer le complément (employé)

Une fois déployé par les TI en mode « Facultatif », chaque employé peut le retirer de son Outlook : dans Outlook, ouvrir Applications (ou Obtenir des compléments) > Mes compléments, puis retirer « Priorité Bonneville ». Le même écran permet de le réinstaller. Le retrait vaut pour le compte, donc pour tous les postes de l'employé.

Un employé qui retire le complément continue de recevoir les couleurs, qui viennent des règles du serveur.

## Mise en forme conditionnelle (optionnelle, Outlook classique)

Met en gras et en couleur les lignes des courriels balisés dans la boîte de réception. Outlook classique seulement ; à exécuter sur chaque poste, par l'employé ou par les TI.

```powershell
.\scripts\MiseEnFormeConditionnelle.ps1 -Activer -WhatIf
.\scripts\MiseEnFormeConditionnelle.ps1 -Activer
.\scripts\MiseEnFormeConditionnelle.ps1 -Desactiver
```

Outlook n'offre pas l'orange ni un jaune lisible dans cette fonction : P1 est en bordeaux, P2 en olive et Info en bleu marine.

## À valider à l'essai

Ces points n'ont pas pu être testés dans Outlook pendant le développement :

1. **Bannière avec bouton** (message de type InsightMessage avec action) dans l'Outlook classique et le nouvel Outlook. Si le bouton n'apparaît pas, le code affiche un message simple et le ruban reste disponible.
2. **Événements en chargement manuel** : la bannière et le rappel à l'envoi peuvent ne s'activer qu'une fois le complément déployé par un administrateur.
3. **Rappel à l'envoi** : bouton « Choisir la priorité » qui ouvre le panneau (exige Mailbox 1.14 ; sinon, rappel avec les boutons standards d'Outlook).
4. **Lecture des paramètres dans les événements** (roamingSettings) dans l'Outlook classique.
5. **Règles de réception** : reconnaissance de toutes les variantes (`P1-`, `P1 -`, `P1 –`, `P1:`, `P1 :`) par SubjectContainsWords, et double catégorie (niveau et CONFIDENTIEL) sur un courriel confidentiel. Limite connue : un objet qui contient « INFO: » ou « P1- » ailleurs qu'au début reçoit aussi la catégorie.
6. **Mise en forme conditionnelle** : traitement du tiret et des émojis dans le filtre `LIKE '%P1 -%'`.
8. **Tiret long automatique** : Outlook remplace parfois « - » par « – » en cours de frappe ; vérifier que les deux formes sont reconnues dans l'Outlook classique.
7. **Noms des cmdlets Graph** des catégories (module Microsoft.Graph.Users).

## Développement local (facultatif)

Pour tester des modifications sans publier sur GitHub, servir le dossier en HTTPS sur le port 3000 avec un certificat de développement Office, puis générer `manifest.dev.xml` :

```powershell
npx office-addin-dev-certs install
npx http-server -S -C "$env:USERPROFILE\.office-addin-dev-certs\localhost.crt" -K "$env:USERPROFILE\.office-addin-dev-certs\localhost.key" -p 3000
.\scripts\Generer-Manifeste.ps1 -Dev
```

Charger ensuite `manifest.dev.xml` comme à l'étape 3. Avec le retrait d'EWS pour Exchange Online, le débogage F5 de Visual Studio ne fonctionne plus pour ce type de complément : utiliser le chargement manuel.

## Tests

```powershell
node tests/tag.test.js
```
