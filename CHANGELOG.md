# Historique des versions

La dernière version se télécharge sur la page [Releases](https://github.com/CustomUI-Studio/CustomUI-Studio/releases/latest).

## 1.29.0

Des boutons bascule sans encadré et des noms anglais complétés. Le XML de vos projets existants ne change pas.

### Nouveautés

- **Bouton bascule sans encadré** : Excel garde un bouton bascule encadré tant qu'il est enfoncé. Pour un bouton à deux images, une case dans ses propriétés, « Encadrer le bouton quand il est enfoncé », permet de retirer cet encadré : seule l'image change. La case est cochée par défaut, et l'aperçu montre le résultat.

### Améliorations

- **Interface en anglais** : les commandes d'Excel des menus clic droit ont un nom anglais, et la commande « Annuler » s'affiche « Undo ».

### Corrections

- **Changement de langue** : les onglets d'Excel de l'aperçu suivent la nouvelle langue sans relancer l'application.

### Bon à savoir

- Sans encadré, le bouton est écrit comme un bouton simple et le code VBA mémorise son état. Réimportez `RibbonDESIGNER.bas` et `ImagesBascule.bas` dans le classeur. Votre code est gardé ; un message signale ce qui est à déplacer.
- Les boutons bascule qui partagent la même macro changent ensemble.
- Excel affiche toujours un cadre au survol et pendant le clic. Un lecteur d'écran n'annonce plus l'état du bouton.
- Un projet `.cuis` ou un composant `.cuic` qui utilise cette option ne s'ouvre pas avec une version antérieure à la 1.29.0. Les autres fichiers gardent leur format.

Bouton bascule sans encadré vérifié dans Excel réel (Microsoft 365).

## 1.28.2

Correctif des boutons bascule à images. Le XML de vos projets existants ne change pas.

### Corrections

- **Image du bouton bascule** : dans certains cas, elle ne changeait qu'après l'exécution de la macro. Elle change maintenant avant, y compris quand plusieurs boutons bascule partagent la même procédure ; votre macro reçoit alors l'identifiant du bouton cliqué (`idBouton`).
- **Code VBA relu puis exporté** : une procédure d'exemple que vous n'avez jamais modifiée est remplacée par la version corrigée, et le rapport l'indique. Une procédure qui contient votre code est gardée telle quelle ; un avertissement explique comment obtenir l'image avant la macro.

### Améliorations

- L'écran « Callbacks VBA » n'affiche plus le message général sur la sécurité des macros, déjà donné par Excel.

### Bon à savoir

- Pour corriger un classeur existant : ouvrez-le, lisez son code dans « Callbacks VBA », exportez `RibbonDESIGNER.bas`, puis remplacez le module dans Excel.

Vérifié dans Excel réel (Microsoft 365).

## 1.28.1

Correctif des images du ruban. Le XML de vos projets existants ne change pas.

### Corrections

- **Images SVG et WebP** : l'aperçu les affichait, mais Excel les refuse dans un ruban et laissait les boutons sans image. À l'import, elles sont maintenant converties en PNG transparent de 128 × 128 ; vos fichiers d'origine ne sont pas modifiés.
- **Projets et classeurs existants** : les contrôles dont Excel n'affichera pas l'image sont signalés dans « Problèmes ». Le bouton « Convertir en PNG » les corrige tous ; la conversion s'annule dans la bibliothèque d'images.
- **Enregistrement** : si des images SVG ou WebP restent dans le projet, un avertissement les nomme.

### Améliorations

- L'import d'images propose aussi le BMP, qu'Excel affiche.

### Bon à savoir

- Pour corriger un classeur existant : ouvrez-le, cliquez sur « Convertir en PNG », puis enregistrez-le.
- Pour un grand logo dans le Backstage, importez directement un PNG à la taille voulue.

Images vérifiées dans Excel réel (Microsoft 365).

## 1.28.0

Un réglage de valeur dans le ruban. Le XML de vos projets existants ne change pas.

### Nouveautés

- **Réglage de valeur dans le ruban** : une étiquette, un bouton « − », un champ et un bouton « + » pour régler un nombre par clics ou au clavier. Le format du ruban n'en prévoit pas : l'application le compose avec des contrôles ordinaires et le code VBA nécessaire. Dans les propriétés : minimum, maximum, pas, valeur de départ, unité affichée (%, px, km/h…), infobulles des boutons et macro appelée quand la valeur change.
- **Saisie contrôlée** : virgule ou point acceptés ; une valeur hors limites est ramenée à la limite, une saisie illisible rend l'ancienne valeur. Les boutons se grisent aux limites.
- **Cellule liée** : la valeur peut être lue et écrite dans une cellule du classeur. Sans cellule liée, elle est perdue à la fermeture du classeur.
- **Aperçu** : les boutons et la saisie fonctionnent comme dans Excel.

### Bon à savoir

- Un projet `.cuis` ou un composant `.cuic` qui contient un réglage de valeur ne s'ouvre pas avec une version antérieure à la 1.28.0. Les autres fichiers gardent leur format.
- Pour un grand écart, tapez la valeur : un bouton maintenu enfoncé n'avance que d'un pas.

Réglage de valeur vérifié dans Excel réel (Microsoft 365).

## 1.27.0

Un sélecteur de date dans le ruban. Le XML de vos projets existants ne change pas.

### Nouveautés

- **Sélecteur de date dans le ruban** : un champ à saisir, un calendrier à déplier, et deux flèches pour changer de mois. Le format du ruban n'en prévoit pas : l'application le compose avec des contrôles ordinaires et le code VBA nécessaire. Dans les propriétés : date de départ, format (JJ/MM/AAAA, MM/JJ/AAAA ou AAAA-MM-JJ), premier jour de la semaine, dates permises, boutons « Aujourd'hui » et « Effacer la date », et macro appelée quand la date change.
- **Cellule liée** : la date peut être lue et écrite dans une cellule du classeur, avec une vraie date Excel. Sans cellule liée, elle est perdue à la fermeture du classeur.
- **Aperçu** : le calendrier, les flèches et la saisie fonctionnent comme dans Excel.

### Corrections

- **Lecture du code VBA d'un classeur** : l'éditeur VBA change parfois les majuscules des noms. L'application y voyait à tort une modification de votre part, et ne mettait plus ces procédures à jour.
- **Boutons radio** : après l'ajout d'un bouton, la relecture du code VBA du classeur pouvait garder l'ancien code ; le nouveau bouton restait sans effet.
- **Composant `.cuic`** avec boutons radio ou propriétés pilotées par VBA : il pouvait être refusé à l'insertion. S'il a été enregistré avec une version antérieure, enregistrez-le de nouveau.

### Bon à savoir

- Un projet `.cuis` ou un composant `.cuic` qui contient un sélecteur de date ne s'ouvre pas avec une version antérieure à la 1.27.0. Les autres fichiers gardent leur format.
- Les noms des mois et des jours suivent la langue de Windows.

Sélecteur de date vérifié dans Excel réel (Microsoft 365).

## 1.26.1

Correctif des boutons radio, et écrans sans marges. Le XML de vos projets existants ne change pas.

### Corrections

- **Projet impossible à rouvrir** : un projet `.cuis` dont le choix de départ était le quatrième bouton radio ou un suivant était refusé à l'ouverture. Il s'ouvre maintenant, même s'il a été enregistré avec la 1.26.0.
- **Nombre de boutons radio** : plus de limite à trois. Excel range les boutons par colonnes de trois ; l'avertissement qui demandait de n'en garder que trois a disparu. Dans les propriétés, − et + retirent le dernier bouton ou en ajoutent un.

### Améliorations

- **Cercles des boutons radio** : même taille que la case à cocher d'Excel, avec un trait plus fin.
- **Écrans bord à bord** : plus de marges entre l'espace de travail, l'aperçu et les propriétés, ni autour des autres écrans. L'en-tête des propriétés est aligné sur la barre de l'aperçu.

### Bon à savoir

- Pour obtenir les nouveaux cercles dans un classeur existant, exportez de nouveau `ImagesBascule.bas` et remplacez le module du classeur.

Boutons radio vérifiés dans Excel réel.

## 1.26.0

Des boutons radio dans le ruban. Le XML de vos projets existants ne change pas.

### Nouveautés

- **Groupe de boutons radio dans le ruban** : 1 à 3 boutons, un seul choisi à la fois. Le format du ruban n'en prévoit pas : l'application les compose avec des boutons ordinaires, deux images (choisi, non choisi) et le code VBA qui gère le choix. Dans les propriétés : nombre de boutons, libellés, choix de départ et macro appelée quand le choix change. L'aperçu réagit au clic.
- **Clic droit dans l'aperçu** : « Groupe de boutons radio » est proposé partout où un conteneur est permis.

### Améliorations

- **Bouton bascule avec une image par état** : l'image change avant l'exécution de votre macro, et non plus après. Pour un nouveau bouton, votre code se place dans `<id>_Action`. Une procédure déjà écrite est gardée telle quelle lors de la fusion, avec son comportement d'avant.
- **Aperçu du menu Fichier (Backstage)** : taille des libellés, espacements, hauteurs et largeurs des champs et des boutons relevés dans Excel.

### Bon à savoir

- Les boutons radio demandent d'importer `RibbonDESIGNER.bas` et `ImagesBascule.bas`. Le choix revient au départ à la réouverture du classeur, sauf si votre macro l'enregistre et le remet avec `ChoisirRadio`.
- Excel pour Mac n'est pas pris en charge pour les boutons radio.

Vérifié dans Excel réel.

## 1.25.3

L'aperçu du menu Fichier (Backstage) suit mieux Excel. Les projets, les classeurs et le XML produit ne changent pas.

### Corrections

- **Cases à cocher et boutons radio** : dans l'aperçu du Backstage, un clic coche ou décoche une case et choisit un bouton radio, comme dans le ruban.
- **Groupe de tâches** : un groupe de tâches suivi d'autres groupes occupe la hauteur de sa colonne ; les groupes suivants descendent en bas, comme dans Excel.
- **Largeur des colonnes** : la première colonne cède la place à la seconde quand celle-ci en a besoin ; une zone de liste modifiable sans texte modèle a la largeur d'Excel.
- **Titres** : titre de l'onglet et titres des groupes en semi-gras ; dans un groupe avec élément principal (`primaryItem`), le titre et les éléments du haut sont à droite du grand bouton.
- **Conteneurs côte à côte** : les conteneurs d'une rangée se partagent sa largeur à parts égales, sans jamais être plus étroits que leur contenu.

Relevés faits dans Excel réel.

## 1.25.2

L'aperçu du menu Fichier (Backstage) et des zones de texte du ruban suit mieux Excel. Les projets, les classeurs et le XML produit ne changent pas.

### Corrections

- **`sizeString`** : la largeur d'une zone de texte suit le texte modèle, mesuré dans la police d'Excel, dans l'aperçu du ruban comme dans celui du Backstage (« WWWW » est plus large que « xxxx »).
- **Disposition du Backstage** : les libellés des zones de texte et des listes empilées s'alignent en colonne ; une page à une seule colonne respecte `firstColumnMaxWidth` ; un conteneur de disposition sans `layoutChildren` range ses éléments côte à côte, comme dans Excel.
- **Listes du Backstage** : une liste déroulante ou une zone de liste modifiable se déplie dans l'aperçu pour montrer ses éléments ; un clic en choisit un.
- **Étiquettes** : leur texte passe à la ligne entre les mots, sauf avec `noWrap="true"`.
- **Groupes d'avertissement et d'erreur** : bordure fine, couleurs et titre en semi-gras comme dans Excel.

Relevés faits dans Excel réel.

## 1.25.1

L'aperçu du menu Fichier (Backstage) suit mieux la disposition d'Excel. Les projets, les classeurs et le XML produit ne changent pas.

### Corrections

- **Cadre de groupe** : sans bordure, comme dans Excel ; son titre est un texte simple et ses éléments sont décalés en dessous.
- **`expand`** : une zone de texte ou une liste avec `expand="horizontal"` s'étire jusqu'au bord de la colonne ; un cadre ou un conteneur remplit la largeur de son parent.
- **`align` d'un conteneur de disposition** : `align="center"` centre ses éléments dans la largeur du groupe, comme dans Excel.
- **Largeur des colonnes** : `firstColumnMinWidth`, `firstColumnMaxWidth`, `secondColumnMinWidth` et `secondColumnMaxWidth` (en pixels) sont appliqués ; une colonne ne devient jamais plus étroite que son contenu.
- **Liste déroulante** : aussi large que son plus long choix.
- **Inspecteur** : une aide explique `expand`, `layoutChildren`, `align`, `alignLabel` (sans effet visible dans Excel 365) et les largeurs de colonnes (pixels ou pour cent).

Relevés faits dans Excel réel.

## 1.25.0

Le clic droit de l'aperçu s'étend à la barre d'outils Accès rapide et au menu Fichier (Backstage). Les projets, les classeurs et le XML produit ne changent pas.

### Nouveautés

- **Barre d'outils Accès rapide, clic droit** : dans l'aperçu, « Ajouter un bouton… » ouvre le panneau Propriétés prêt pour l'ajout, et « Supprimer de la barre » retire l'élément désigné. Un clic sur un bouton de la barre le sélectionne seul. Vérifié dans Excel réel.
- **Menu Fichier (Backstage), clic droit** : sur une commande d'Excel, « Masquer » (et « Rétablir ou renommer… ») ; sur un onglet, une colonne, un groupe ou un contrôle, « Ajouter dans », « Ajouter après » et « Supprimer ». Seuls les éléments permis à cet endroit sont proposés. Une partie vide d'un groupe s'affiche en pointillé pour pouvoir la désigner. Vérifié dans Excel réel.
- Au clavier : touche Menu ou Maj+F10 sur l'élément actif.

### Correction

- **Commandes d'Excel masquées** : la phrase qui les liste sous l'aperçu du Backstage n'est plus coupée sur plusieurs lignes.

## 1.24.1

Cette version corrige le module VBA du bouton bascule à deux images, ajouté dans la 1.24.0. Si vous avez utilisé cette nouveauté, refaites le module (voir plus bas). Le reste ne change pas.

### Corrections

- **Module `ImagesBascule.bas` enregistré en entier** : Excel tronquait une partie du code des images à l'enregistrement du classeur. Le bouton fonctionnait, mais CustomUI Studio ne pouvait plus lire le code VBA du classeur, et Excel pouvait planter en recompilant ce code, par exemple avec une autre version d'Office. Corrigé et vérifié dans Excel réel.
- **Plus de lignes rouges au format 2009** : les déclarations destinées à Excel 2007, que l'éditeur VBA affiche en rouge, ne sont plus écrites dans un ruban 2009 (Office 2010 et suivants). Au format 2006, elles restent nécessaires et un commentaire l'explique.

### Classeurs faits avec la 1.24.0

1. Ouvrez votre projet dans la 1.24.1 et exportez de nouveau `ImagesBascule.bas` (panneau Callbacks VBA).
2. Dans l'éditeur VBA d'Excel, supprimez l'ancien module `ImagesBascule` et importez le nouveau.
3. Enregistrez le classeur.

## 1.24.0

On peut maintenant donner deux images personnelles à un bouton bascule, et l'aperçu des galeries est celui d'Excel. Les projets et les classeurs des versions précédentes s'ouvrent et s'enregistrent comme avant.

### Nouveauté

- **Bouton bascule, une image par état** : choisissez « Image relâché » et « Image enfoncé » dans votre bibliothèque, PNG et transparence compris. L'application génère le module `ImagesBascule.bas`, à importer dans le classeur avec `RibbonDESIGNER.bas`. Dans l'aperçu, un clic sur le bouton montre les deux états. Vérifié dans Excel réel.

### Corrections

- **Galerie dans l'aperçu** : les images s'affichent à leur taille, avec les colonnes, la largeur et les boutons du bas comme dans Excel. Un élément sans libellé n'affiche plus « Élément de liste ». Dispositions mesurées dans Excel réel.
- **Images renvoyées par vos macros** : l'application signale un `getImage` qui renvoie le nom d'une image de votre bibliothèque (Excel ne l'affiche pas), et une macro de bouton bascule qui ne redessine pas le bouton.
- **Conteneur ou groupe de boutons ajouté** : plus d'avertissement dès la création. Pour un Contrôle Office, seule la commande à indiquer est signalée. Sur un ancien projet, « Retirer le libellé » corrige l'avertissement en un clic.

Le module `ImagesBascule.bas` fonctionne dans Excel pour Windows, pas dans Excel pour Mac. Il n'a pas été essayé dans Excel 2007.

## 1.23.2

L'aperçu du ruban place maintenant les conteneurs comme Excel. Les projets, les classeurs et le XML produit ne changent pas.

### Corrections

- **Grand contrôle dans un conteneur** : un menu ou un bouton de taille « Grande » placé dans un conteneur s'affiche en grand dans l'aperçu, sur toute la hauteur du groupe, et la suite passe dans la colonne suivante. L'aperçu le montrait petit, alors qu'Excel l'affiche en grand.
- **Conteneur vertical** : il prend toujours toute la hauteur du groupe, puis passe à la colonne suivante après trois contrôles.
- **Galerie vide** : sa flèche s'affiche dans l'aperçu.
- **Nouveau menu dynamique** : ajouté dans un conteneur, il est créé en taille « Normale ». Directement dans un groupe, il reste en « Grande ».

Dispositions mesurées dans Excel réel, en CustomUI 2006 et 2009.

## 1.23.1

Les boutons fractionnés se règlent enfin comme les autres, et les commandes d'Excel ne bloquent plus l'export à tort. Les projets et les classeurs des versions précédentes s'ouvrent et s'enregistrent comme avant.

### Corrections

- **Bouton fractionné** : son libellé et son image se règlent directement dans le panneau Propriétés. Il est créé complet, avec son bouton et son menu ; un bouton fractionné incomplet se répare avec « Compléter ».
- **Commandes d'Excel fractionnées** (Coller, Bordures, Fusionner et centrer…) : elles ne bloquent plus l'export. Vérifié dans Excel réel.
- **Commande d'Excel saisie à la main (idMso)** : l'export n'est plus bloqué. L'identifiant, le libellé et l'image de départ du contrôle s'effacent au profit de ceux d'Excel, et reviennent si vous effacez la commande. Un projet existant qui contient l'erreur la garde : « Utiliser la commande d'Excel » la corrige en un clic.
- **Macro qu'Excel n'appelle pas** : quand un bouton, un bouton bascule ou une case à cocher d'un groupe porte une commande d'Excel, Excel exécute cette commande et ignore la macro. L'application le signale et propose de retirer la macro. Vérifié dans Excel réel.

## 1.23.0

On construit maintenant son ruban par clic droit, directement dans l'aperçu, et l'écran laisse plus de place au travail. Les projets et les classeurs des versions précédentes s'ouvrent et s'enregistrent comme avant.

### Nouveautés

- **Clic droit dans l'aperçu** : sur un onglet, un groupe, un contrôle, une entrée de menu ou l'aperçu d'un menu clic droit, choisissez quoi ajouter dans l'élément ou après lui, ou cherchez une commande d'Excel. Dupliquer, Copier, Coller et Supprimer sont au même endroit. Un ajout impossible est grisé, avec la raison. Au clavier : touche Menu ou Maj+F10. Vérifié dans Excel réel.
- **Espace de travail repliable** : la colonne de gauche se réduit à une bande d'icônes pour élargir l'aperçu ; votre choix est gardé d'une ouverture à l'autre.
- **Aperçu du Backstage toujours affiché** : il reste visible sous l'aperçu du ruban, sur la dernière page regardée, et se replie par sa barre de titre. Auparavant, il disparaissait dès qu'on travaillait sur le ruban.

### Corrections

- **Message « ID de contrôle Office inconnu » dans Excel** : les boutons bascule et les menus dynamiques ajoutés recevaient une image qu'Excel ne connaît pas, et les commandes d'Excel ajoutées au Menu Office (Office 2007) aussi. Un projet existant garde ses images : si Excel affiche ce message, choisissez une autre image, ou effacez-la pour une commande du Menu Office.
- **Menu dynamique** : l'ajout d'un contrôle y fonctionne de nouveau ; il était refusé depuis la 1.22.0, alors que l'application annonçait un succès.
- **Menu Office (Office 2007)** : les contrôles d'un sous-menu s'ajoutent au bon endroit, et se sélectionnent, se modifient et se suppriment.
- **Modification refusée** : la raison s'affiche, à la place d'un faux message de succès.

## 1.22.2

L'application fonctionne entièrement sans Internet, et l'aperçu du ruban ressemble davantage à Excel. Les projets et les classeurs des versions précédentes s'ouvrent et s'enregistrent comme avant.

### Corrections

- **Plus aucune connexion à Internet** : l'éditeur XML, l'affichage du code VBA et les polices sont maintenant fournis avec l'application. Dans les versions précédentes, l'éditeur de code était téléchargé depuis cdn.jsdelivr.net et les polices depuis Google : sans connexion, l'éditeur XML et le code VBA ne s'affichaient pas. Vos projets n'étaient pas envoyés, mais ces services pouvaient voir l'adresse IP de votre ordinateur. L'application bloque désormais tout accès à Internet. L'IA installée sur votre ordinateur, facultative, reste utilisable.

### Aperçu du ruban

- **Présentation d'Excel** : le ruban et la barre d'outils Accès rapide forment un bloc aux coins arrondis, avec une marge et une ombre portée.
- **Lisibilité** : les onglets, les libellés et les noms de groupes sont en noir, les traits entre les groupes et sous le ruban sont plus marqués, et la flèche de la barre Accès rapide est celle d'Excel.
- **Hauteur** : le ruban a la hauteur de celui d'Excel. Un onglet plus large que l'aperçu reste un peu plus haut, à cause de sa barre de défilement.

## 1.22.1

Correctifs de l'aperçu du ruban. Les projets et les classeurs des versions précédentes s'ouvrent et s'enregistrent comme avant.

### Corrections

- **Onglet Dessin** : les outils de dessin (sélection, lasso, gomme, stylos, surligneurs) et le bouton « Ajouter » s'affichent dans l'aperçu, comme dans Excel. Auparavant, le groupe « Outils de dessin » n'était qu'un cadre vide. Ces outils sont réglés par chaque utilisateur et n'ont pas d'identifiant `idMso` propre : l'aperçu les dessine, et le groupe se copie toujours en entier (`GroupDrawingTools`).
- **Onglet Compléments** : un cadre explique que son contenu dépend des compléments installés sur chaque poste et qu'il n'est visible que dans Excel. Auparavant, l'aperçu rétrécissait et la feuille remontait.
- **Retour à votre onglet** : après avoir affiché un onglet d'Excel (Accueil, Dessin…), un clic sur votre onglet, dans l'aperçu ou dans la Structure du ruban, le réaffiche. Auparavant, il fallait cliquer ailleurs. La barre d'onglets défile jusqu'à l'onglet affiché.
- **Hauteur du ruban** : tous les onglets ont la même hauteur dans l'aperçu, y compris un onglet tout juste créé et l'onglet Aide ; changer d'onglet ne fait plus bouger la feuille.

## 1.22.0

L'assistant IA s'occupe aussi de la barre d'outils Accès rapide, et l'aperçu est plus proche d'Excel. Les projets et les classeurs des versions précédentes s'ouvrent et s'enregistrent comme avant.

### Nouveautés

- **Assistant IA : cible « Barre Accès rapide »** : l'IA peut ajouter, modifier, déplacer ou retirer des commandes d'Excel, des boutons et des séparateurs de la barre d'outils Accès rapide. Excel n'applique la barre que si `startFromScratch` est activé, ce qui masque aussi ses onglets : l'IA ne peut pas l'activer seule, une case le demande dans l'écran d'application. Au premier ajout, Annuler et Refaire sont gardés en tête (case cochée par défaut). Vérifié dans Excel réel.
- **Assistant IA : icônes** : la demande copiée pour l'IA contient la liste des icônes `imageMso` vérifiées, par catégorie. Une icône inconnue est signalée avec les noms proches ; une icône absente est retirée avec un avertissement, sans faire refuser toute la réponse.
- **Aperçu des galeries** : `rows`, `itemWidth` et `itemHeight` sont appliqués comme dans Excel (mesurés dans Excel réel) : nombre de lignes visibles avec barre de défilement, taille des cases, libellés à droite de l'image.
- **Aperçu : bouton « Fenêtre étroite »** : pour un onglet qui contient un groupe `autoScale`, montre ses grands boutons passés en petits, comme dans une fenêtre d'Excel étroite.
- **Aperçu : titre des séparateurs** : un séparateur de menu avec `title` s'affiche en en-tête de section, dans les menus du ruban et les menus clic droit.

### Corrections

- **Changement de langue** : le panneau Problèmes et la réponse de l'IA déjà vérifiée passent dans la nouvelle langue ; auparavant, ils restaient dans l'ancienne.
- **Contrôles plus sûrs** : l'application refuse de placer un contrôle dans un contrôle qui n'en accepte pas (par exemple un bouton dans un bouton), ou une macro `onAction` sur un contrôle qui ne la déclenche pas.

## 1.21.4

Correctifs : le code VBA est relu sur le disque, et plusieurs contrôles sont plus justes. Les projets et les classeurs des versions précédentes s'ouvrent et s'enregistrent comme avant.

### Corrections

- **Code VBA relu sur le disque** (panneau Callbacks VBA) : « Lire le code du classeur » relit le classeur tel qu'il est enregistré, sans le rouvrir et sans toucher à votre ruban. Auparavant, le code modifié dans Excel après l'ouverture n'apparaissait pas. Le panneau indique l'heure d'enregistrement du classeur lu, et le message nomme les modules modifiés depuis la lecture précédente.
- **Votre code VBA n'est plus remplacé à l'enregistrement** : si le classeur a été modifié dans Excel depuis son ouverture, « Enregistrer Office » propose d'abord de le relire. Auparavant, l'enregistrement pouvait remettre l'ancien code VBA. Après l'enregistrement, l'application repart du fichier écrit. Un classeur déplacé ou supprimé est signalé, et l'application propose de le choisir à nouveau.
- **Boutons radio du menu Fichier** : le contrôle des signatures attend `onAction(control, selectedId, selectedIndex)`, comme le code généré ; vérifié dans Excel réel. Auparavant, le code généré était signalé à tort.
- **Projet en CustomUI 2006** : un menu Fichier ou des menus clic droit donnent un seul message clair, au lieu d'une série d'erreurs.
- **Lanceur de boîte de dialogue en trop** dans un groupe : il est signalé, au lieu de disparaître du XML sans avertissement.
- **Interface en anglais** : les derniers messages du contrôle du projet sont traduits.
- **Assistant IA** : un défaut déjà présent dans le projet (par exemple un identifiant en double) ne fait plus refuser une modification qui ne le touche pas.

## 1.21.3

Correctif du menu Fichier (Backstage). Les projets et les classeurs des versions précédentes s'ouvrent et s'enregistrent comme avant.

### Corrections

- **Deux commandes d'Excel ajoutées** au panneau Propriétés du Backstage : « Télécharger des compléments » et « Votre avis », apparues récemment dans le menu Fichier d'Excel pour Microsoft 365. Elles se masquent et se renomment comme les autres (15 commandes au lieu de 13), et figurent dans l'aperçu à leur place.
- **Lignes écrites à la main signalées** dans le panneau Problèmes : un identifiant qui n'est pas une entrée du menu Fichier (par exemple `TabAddIns`, onglet « Compléments » du ruban) est signalé, car Excel affiche alors « Échec lors de la localisation du contrôle Office par ID » à l'ouverture ; un identifiant accepté mais sans effet (par exemple `OfficeFeedback`) est signalé avec l'entrée qui marche (`TabOfficeFeedback`). Ces signalements n'empêchent pas l'enregistrement.

## 1.21.2

Le code VBA peut accompagner le projet, et les commandes d'Excel du menu Fichier se masquent depuis le panneau Propriétés. Les projets et les classeurs des versions précédentes s'ouvrent et s'enregistrent comme avant.

### Nouveautés

- **Code VBA joint au projet** (panneau Callbacks VBA) : la case « Joindre le code VBA au projet » enregistre le code lu dans le fichier `.cuis` et dans les modèles de la bibliothèque. Un projet rouvert, ou créé depuis le modèle, retrouve son code : `RibbonDESIGNER.bas` est complété sans perdre vos procédures, et les autres modules sont proposés à l'export (le code de `ThisWorkbook` est à coller). Sans la case, rien n'est enregistré, comme avant. Le code n'est jamais exécuté par l'application.
- **Avertissements** : une constante qui ressemble à un mot de passe ou à une clé est signalée (le fichier `.cuis` la contient en clair) ; un UserForm n'est pas joint. Relire le code du classeur remplace le code joint, et les modules différents sont nommés.
- **Commandes d'Excel du menu Fichier** (panneau Propriétés du Backstage) : une case Visible et un libellé pour chacune des 13 commandes (Accueil, Nouveau, Ouvrir, Informations, Enregistrer…), avec « Tout masquer » et « Tout rétablir ». Une commande masquée se rétablit ici, ou par le lien sous l'aperçu.

## 1.21.1

Correctif pour les images du menu Fichier (Backstage). Les projets et les classeurs des versions précédentes s'ouvrent et s'enregistrent comme avant.

### Corrections

- **Images de la bibliothèque dans le menu Fichier** : le champ `image` du panneau Propriétés propose maintenant la liste des images de la bibliothèque, comme pour le ruban. Auparavant, c'était une zone de texte : le nom du fichier saisi (`Package-F.jpg`) ne désignait pas l'image, qui n'apparaissait pas et était signalée comme introuvable.
- **Nom de fichier relié** : une image désignée par le nom de son fichier (saisie à la main ou venue d'un XML) est reliée automatiquement à l'image de la bibliothèque, avec un message ; Ctrl+Z annule la liaison.
- **Suppression d'une image** de la bibliothèque : elle est aussi retirée des éléments du menu Fichier qui l'utilisaient.

## 1.21.0

Lecture du code VBA existant : le module `RibbonDESIGNER` est complété sans effacer votre code. Les projets et les classeurs des versions précédentes s'ouvrent et s'enregistrent comme avant.

### Nouveautés

- **Code VBA du classeur** (panneau Callbacks VBA) : lisez le code VBA d'un classeur ouvert dans l'application, ou des modules exportés depuis l'éditeur VBA (`.bas`, `.cls`, `.frm`). Lecture seule : le classeur n'est jamais modifié. Un projet VBA verrouillé par un mot de passe n'est pas lu : exportez ses modules en `.bas`.
- **`RibbonDESIGNER` complété** : le code écrit dans les procédures est gardé tel quel ; seuls les callbacks manquants sont ajoutés, et le code généré est rangé entre deux repères en commentaire. Un callback déjà écrit dans un autre module n'est pas généré une seconde fois. Avant l'export, un rapport montre ce qui est gardé, ajouté ou remplacé.
- **Contrôle des signatures** : chaque callback du ruban est vérifié (nombre, ordre et type des paramètres qu'Excel transmet, relevés dans Excel). Une procédure manquante, une signature fausse ou un même nom dans deux modules sont signalés dans la liste du panneau et dans « Problèmes ».
- **Macro `RemplacerModuleRibbonDESIGNER`** (remplace `ImporterModuleRibbonDESIGNER`) : elle sauvegarde l'ancien module dans `RibbonDESIGNER.ancien.bas`, le retire, puis importe le nouveau. À coller dans un autre module que `RibbonDESIGNER`.
- Version de bureau : plusieurs modules choisis en une fois dans la boîte de dialogue de Windows.

### Corrections

- **Bouton bascule sans `getPressed`** : la procédure `<id>_GetPressed`, que le ruban n'appelait jamais, n'est plus générée. Le panneau Propriétés montre la vraie valeur du champ, avec un lien qui propose un nom. Sans `getPressed`, Excel gère seul l'état du bouton.
- **Classeur ouvert, pas encore synchronisé** : revenir à l'Éditeur XML par le menu ne remplace plus le XML du classeur par celui du projet précédent. Une note du panneau Callbacks VBA rappelle de cliquer sur « Synchroniser ».
- **Problèmes** : une erreur du code VBA porte une explication propre (le XML est correct, c'est la procédure VBA qu'il faut corriger).

## 1.20.2

Correctifs et compléments pour les images et le menu Fichier (Backstage). Les projets et les classeurs des versions précédentes s'ouvrent et s'enregistrent comme avant.

### Corrections

- **Images appelées par `getImage`** : une image de la bibliothèque est désormais enregistrée dans le classeur (dossier `customUI/images`) même si aucun contrôle ne la désigne par l'attribut `image`. Il n'est plus nécessaire de l'affecter d'abord à un bouton pour que le code VBA la retrouve.
- **Menu Fichier** : un rappel VBA (`getVisible`, `onAction`…) posé sur une commande native du menu Fichier (Accueil, Nouveau, Enregistrer…) est signalé comme une erreur avant l'enregistrement : Excel refuse ce ruban au chargement (erreur 0x80004005). Masquer une commande native par `visible="false"` reste possible.

### Nouveautés

- **Taille des images dans le menu Fichier** : relevée dans Excel, elle dépend du contrôle et non de l'image. Une image (`imageControl`), un lien ou un bouton sans bordure gardent la taille d'origine de l'image ; un bouton normal l'affiche en 16 × 16, un grand bouton ou l'élément principal d'un groupe en 32 × 32, une tâche en 64 × 64, toujours en carré.
- L'aperçu du menu Fichier montre les images à ces tailles ; le panneau Propriétés indique, sous l'image, la taille qu'Excel affichera et la taille de l'image choisie ; le panneau Problèmes signale une image qui sera déformée (non carrée dans un bouton) ou floue (trop petite).

## 1.20.1

Correctif de l'aperçu en direct : il montre le ruban comme Excel. Les projets et les classeurs des versions précédentes s'ouvrent et s'enregistrent comme avant.

### Corrections

- **Grands boutons** : le libellé s'écrit sur deux lignes équilibrées, comme dans Excel (« Nouvel / Article », « Envoyer par / courriel ▾ »), et le bouton prend la largeur de la plus longue ligne, sans « … ». Même règle pour les groupes d'Excel dessinés dans l'aperçu.
- **Libellé** (`labelControl`) : texte seul, sans image.
- **Contrôle sans image** (bouton, bascule, menu, bouton fractionné, galerie) : aucune image, comme dans Excel ; en grande taille, l'emplacement de l'icône reste vide.
- **Menu ou galerie avec une imageMso** : son image est affichée.
- **Case à cocher** : décochée au départ, comme dans Excel.
- **Icône manquante** : une image générique remplace l'icône « étincelles » dans l'aperçu, la structure, l'inspecteur et les catalogues.
- **Structure du ruban** : les éléments du menu Fichier (Backstage) et chaque menu clic droit se replient.
- **Panneau Propriétés** : son en-tête reste sur une ligne, avec le type de l'élément en majuscules (traduit en anglais) ; replié, toute la bande le rouvre, même en bas d'une longue page ; ouvert, un clic sur sa barre de titre le replie.

## 1.20.0

Raccourcis clavier et IA installée sur l'ordinateur. Les projets et les classeurs des versions précédentes s'ouvrent et s'enregistrent comme avant.

### Nouveautés

- **Raccourcis clavier** (panneau Callbacks VBA, section « Raccourcis clavier ») : désactiver une touche d'Excel (Ctrl+C, Ctrl+V, F2…) ou la confier à une procédure du module `RibbonDESIGNER`, par `Application.OnKey`. Les touches sont posées à l'ouverture et quand le classeur revient au premier plan, et rendues à Excel quand il perd la main ou se ferme (extrait `ThisWorkbook` à coller). Le préréglage « Sans copier-coller » du clic droit peut désactiver aussi les six raccourcis du copier-coller (Ctrl+C, Ctrl+X, Ctrl+V, Ctrl+Inser, Maj+Inser, Maj+Suppr). Vérifié dans Excel pour Microsoft 365.
- **Assistant IA : mode « IA sur cet ordinateur »** (version de bureau, facultatif) : la demande affichée part en un clic vers Ollama ou LM Studio installés sur votre ordinateur, et la réponse est vérifiée automatiquement avant toute modification. Seules les adresses de votre ordinateur sont acceptées : rien n'est envoyé sur Internet. Le copier-coller reste le mode par défaut.

### À savoir

- Raccourcis : sans effet pendant la saisie dans une cellule et dans les boîtes de dialogue ; ce n'est pas une protection. Dans un complément, fermer le complément sans quitter Excel laisse les touches prises jusqu'au redémarrage d'Excel : appeler d'abord `RestaurerRaccourcis` (exemple dans le module).
- IA sur cet ordinateur : installer soi-même Ollama ou LM Studio et un modèle (gratuits) ; un modèle d'au moins 7 milliards de paramètres est conseillé. Sur le processeur, une demande peut prendre plusieurs minutes.
- Il n'y a pas de version 1.19.0 : la 1.20.0 réunit les phases 19 et 20.

## 1.18.0

Construire un ruban de bout en bout depuis l'application. Les projets et les classeurs des versions précédentes s'ouvrent et s'enregistrent comme avant.

### Nouveautés

- **Panneau « Problèmes » dans le Constructeur visuel**, sous l'aperçu : erreurs et avertissements du ruban pendant la construction, avec les règles de l'enregistrement. Un clic sélectionne l'élément concerné ; un problème sans élément ouvre l'Éditeur XML sur la bonne ligne. Pastilles dans l'arbre et encadré « Problèmes de cet élément » dans l'inspecteur.
- **Dupliquer, copier et coller** un onglet, un groupe ou un contrôle (barre de l'inspecteur, Ctrl+D, Ctrl+C, Ctrl+V), aussi d'un projet à l'autre. Identifiants libres (`<id>_2`) ; les procédures VBA dérivées de l'identifiant sont renommées, les procédures partagées restent communes ; le raccourci clavier (`keytip`) n'est pas copié.
- **« Appliquer à un nouveau classeur… »** : classeur vierge (`.xlsm` si le ruban appelle des macros, sinon `.xlsx`) qui reçoit le ruban du projet.
- **Guide « Terminer dans Excel »** après chaque « Appliquer », rouvrable depuis le panneau Callbacks VBA : seulement les étapes utiles au projet. Dans l'application de bureau, modules VBA enregistrés à côté du classeur (jamais remplacés sans confirmation) et bouton « Ouvrir dans Excel ».

### À savoir

- CustomUI Studio ne modifie toujours jamais le code VBA d'un classeur : les modules s'importent dans Excel.
- Dans un `.xlsm` neuf, tant que les modules ne sont pas importés, Excel signale à l'ouverture qu'il ne peut pas exécuter la macro `CustomUI_OnLoad` : cliquer OK, puis importer les modules.

## 1.15.0

Un champ pour chaque attribut utile du schéma de Microsoft. Les projets et les classeurs des versions précédentes s'ouvrent et s'enregistrent comme avant.

### Nouveautés

- **Onglets** (personnalisés et contextuels) : visibilité (`visible`), callbacks `getVisible`, `getLabel` et `getKeytip`, étiquette (`tag`). Le libellé et la visibilité se pilotent aussi par une macro avec `SetControlState`, comme pour un contrôle.
- **Groupes** : icône du groupe replié (`imageMso` ou image du classeur), réduction automatique des grands boutons quand la fenêtre rétrécit (`autoScale`), centrage vertical (`centerVertically`), visibilité et étiquette. Libellé et visibilité pilotables par `SetControlState`.
- **Bouton d'un lanceur de boîte de dialogue** : état actif, callbacks (`getEnabled`, `getVisible`…), raccourci clavier, affichage et étiquette.
- **Galerie et liste modifiable** : actualisation à chaque ouverture (`invalidateContentOnDrop`) ; galerie : `showInRibbon` ; séparateur de menu : titre.
- **Réaffectation des commandes d'Office** (`<commands>`) à l'écran : nouvelle section « Commandes Office (réaffectation) » ; une commande d'Excel peut être grisée (`enabled`, `getEnabled`) ou remplacée par une macro quand elle est lancée depuis le ruban (`onAction`).
- **« Autres attributs du schéma »** : tout attribut permis à cet endroit sans champ dédié reste saisissable.

### Corrections

- Les champs que le schéma ne permet pas à cet endroit ne sont plus proposés (saisie perdue jusqu'ici) : libellé du bouton fractionné (il se règle sur son bouton), idMso, visibilité et image du lanceur de boîte de dialogue, des séparateurs et des conteneurs.
- Un onglet personnalisé n'apparaît plus barré dans l'arbre quand `startFromScratch` vaut `true`.
- Un contrôle Office sans `idMso` bloque l'enregistrement : Excel l'ignorait en affichant « ID manquant ».

## 1.14.1

Correctif de l'aperçu du Backstage et du format d'un classeur ouvert. Les projets et les classeurs ne changent pas.

### Corrections

- **Aperçu du Backstage.** Les colonnes ne se chevauchent plus : comme dans Excel, une colonne s'élargit selon son contenu, la deuxième commence après la première et la page défile horizontalement si besoin.
- **Format du classeur ouvert.** À l'ouverture d'un classeur `.xlsm` ou `.xlam`, son format devient celui du projet : la liste « Format » l'affiche (grisée, « — classeur ouvert ») et, pour un complément `.xlam`, le module RibbonDESIGNER est généré en mode complément. Un classeur `.xlsx` ne change pas le format du projet.

### Amélioration

- **Panneau Propriétés repliable** pour laisser plus de place à l'aperçu ; son état est mémorisé. Marges réduites autour de l'aperçu.

## 1.14.0

Réglages d'affichage du classeur générés en VBA. Les projets et les classeurs des versions précédentes s'ouvrent et s'enregistrent comme avant.

### Nouveautés

- **Affichage du classeur.** Nouvelle section du panneau « Callbacks VBA » : barre de formule, barre d'état, ruban entier, onglets de feuilles, barres de défilement, en-têtes, quadrillage (« ne pas toucher », « masquer » ou « afficher ») et titre de la fenêtre. La portée de chaque réglage est indiquée : tout Excel, ce classeur ou toutes les feuilles. Rien n'est écrit dans le XML du ruban.
- **Code généré.** Le module RibbonDESIGNER applique les réglages à l'ouverture (`AppliquerAffichage`) et rend à Excel ce qui agit sur tout Excel quand un autre classeur devient actif ou que le classeur se ferme (`RestaurerAffichage`). Un bouton copie l'extrait à coller dans ThisWorkbook ; avec l'option CommandBars, un seul extrait couvre les deux.
- **Complément (.xlam).** Seuls les réglages qui agissent sur tout Excel sont proposés (un complément n'a pas de fenêtre).
- Comportements relevés dans Excel pour Microsoft 365, puis vérifiés sur un classeur construit par l'application.

## 1.13.0

Tous les groupes d'Excel, et un aperçu qui les dessine comme Excel. Les projets et les classeurs des versions précédentes s'ouvrent et s'enregistrent comme avant.

### Nouveautés

- **Tous les groupes d'Excel.** La liste « Copier un groupe d'Excel dans cet onglet » propose maintenant les groupes de tous les onglets (Insertion, Formules, Données, Affichage…), classés par onglet dans l'ordre d'Excel, puis les autres groupes documentés par Microsoft pour la version d'Excel visée. Les positions « avant / après » proposent tous les groupes de l'onglet.
- **Aperçu fidèle.** Les groupes d'Excel sont dessinés avec leurs vrais boutons, listes et cases à cocher, à leur place et à leur taille ; dans l'application de bureau, avec les icônes d'Excel. Le bouton « Alt » affiche aussi les raccourcis d'Excel.
- Ruban relevé dans Excel pour Microsoft 365 ; chacun des groupes proposés comme vérifiés a été copié dans un onglet et affiché par Excel.

## 1.12.0

Onglets et groupes d'Excel dans l'éditeur visuel, raccourcis clavier et réglages d'affichage. Les projets et les classeurs des versions précédentes s'ouvrent et s'enregistrent comme avant.

### Nouveautés

- **Onglets et groupes d'Excel.** Ajoutez un onglet d'Excel (Accueil, Insertion…) à votre projet pour y placer vos groupes, le masquer, ou masquer certains de ses groupes d'une case. Copiez un groupe d'Excel, par exemple Police, dans votre propre onglet. Avec `startFromScratch`, l'onglet d'Excel ajouté est réaffiché (Excel l'exige).
- **Position.** Placez votre onglet avant ou après un onglet d'Excel (par exemple juste après Accueil), et vos groupes avant ou après un groupe d'Excel du même onglet.
- **Raccourcis clavier.** Champ `keytip` sur les onglets, les groupes et les contrôles, avec un avertissement quand une lettre est déjà prise par Excel (Excel la remplacerait sans rien dire).
- **Réglages d'affichage.** Nouvelle section de l'inspecteur : grisé, image seule ou libellé seul, largeur et longueur des zones de saisie, disposition des boîtes, grandes entrées de menu avec description, colonnes de galerie… Seuls les réglages que le schéma permet pour l'élément choisi sont proposés.
- **Aperçu.** Les onglets d'Excel à leur place, leurs groupes par leur nom, vos réglages appliqués, et un bouton « Alt » qui affiche les raccourcis.
- Comportements relevés dans Excel pour Microsoft 365 et vérifiés sur un classeur réel.

## 1.11.1

Correctif de l'aperçu de la barre d'outils Accès rapide. Les projets et les classeurs ne changent pas.

### Corrections

- **Aperçu de la barre d'outils Accès rapide.** Les boutons avec une image personnalisée l'affichent (seules les icônes intégrées d'Office apparaissaient). Comme dans Excel, un bouton sans libellé n'affiche que son image ; son nom reste visible en info-bulle.

### Amélioration

- **Structure du ruban.** Les blocs « Barre d'outils Accès rapide », « Menus contextuels », « Onglets contextuels » et « Backstage » se replient avec un petit « − » et se déplient avec « + ». « Tout replier » et « Tout déplier » les incluent.

## 1.11.0

Barre d'outils Accès rapide dans l'éditeur visuel. Les projets et les classeurs des versions précédentes s'ouvrent et s'enregistrent comme avant.

### Nouveautés

- **Barre d'outils Accès rapide.** Nouvelle section de la Structure du ruban : ajoutez des commandes d'Excel (catalogue avec badge de compatibilité), vos propres boutons reliés à une procédure VBA et des séparateurs, puis réordonnez-les. Deux listes : « Ce classeur », affichée quand le classeur est actif, et « Partagée », affichée dans tous les classeurs pour un complément `.xlam`.
- **Ce qu'Excel exige, expliqué.** Excel n'applique la barre que si `startFromScratch` vaut « true » (sinon il l'ignore et affiche un message d'erreur), et la barre du classeur remplace celle de l'utilisateur. Au premier ajout, l'application propose de garder Annuler et Refaire et de passer `startFromScratch` à « true », en rappelant que les onglets d'Excel sont alors masqués. Rien ne change sans votre choix.
- **Aperçu.** La barre s'affiche sous le ruban, avec ses icônes et ses libellés, comme dans Excel.
- Comportements relevés dans Excel pour Microsoft 365 et vérifiés sur un classeur réel.

## 1.10.0

Assistant IA par cible : ruban, onglet contextuel ou menu Fichier (Backstage). Les projets et les classeurs des versions précédentes s'ouvrent et s'enregistrent comme avant.

### Nouveautés

- **Choix de la cible.** Avant de décrire ce que vous voulez, choisissez « Ruban », « Onglet contextuel » ou « Backstage ». La demande préparée pour votre outil d'IA ne contient que ce qui concerne cette cible (éléments permis, exemple, structure actuelle), et une réponse qui vise une autre cible est refusée.
- **Onglets contextuels.** Vous choisissez le jeu d'onglets (tableau, graphique, tableau croisé dynamique, image…) dans une liste ; l'assistant y ajoute des onglets, des groupes et des contrôles, sans jamais toucher au reste du ruban.
- **Menu Fichier (Backstage).** L'assistant ajoute des pages, des groupes, des boutons et des commandes rapides, les place avant ou après une commande d'Excel, masque, renomme ou grise une commande d'Excel et pose `onShow` / `onHide`. Seules les 13 commandes du menu Fichier relevées dans Excel sont acceptées. La proposition affiche la liste du menu Fichier telle qu'Excel la montrera.
- Les garde-fous restent les mêmes : aucune connexion, rien n'est appliqué si une opération est refusée, aucun code VBA venant de l'IA, suppressions confirmées, une seule étape « Annuler ».

### Compatibilité

- Les réponses au format de la version 1.8 (sans champ `cible`) restent acceptées pour le ruban.
- Aucun changement des fichiers `.cuis` et `.cuic`.

## 1.9.0

Backstage (menu Fichier) dans la bibliothèque, et aperçu du menu Fichier au plus près d'Excel. Les projets et les classeurs des versions précédentes s'ouvrent et s'enregistrent comme avant.

### Nouveautés

- **Aperçu du menu Fichier proche d'Excel 365.** La liste de gauche reprend celle d'Excel (Accueil, Nouveau, Ouvrir, Informations… Compte, Options) : les commandes masquées disparaissent, les commandes renommées prennent leur nouveau nom, et chaque élément ajouté se place à l'endroit où Excel le met (avant ou après une commande d'Excel, sinon en bas de la liste). La page affiche les groupes, le grand bouton principal, les cases, listes et boutons radio avec les couleurs et la disposition d'Excel. Ordre, couleurs et proportions ont été relevés dans Excel.
- **Backstage dans la bibliothèque.** Le menu Fichier d'un projet s'enregistre comme composant `.cuic`, avec son code VBA, et s'insère dans un autre projet. L'insertion renomme les identifiants et les callbacks avec un préfixe, ne touche jamais les commandes d'Excel, et refuse ce qui entrerait en conflit (deux réglages d'une même commande d'Excel, un second callback `onShow`).
- **Composant fourni « Backstage – Administration ».** Une page « Administration » placée après « Informations » (options d'export, nom du validateur, format de sortie, serveur cible, état du classeur) et une commande rapide « Synchroniser », vérifiées dans Excel avec leur code VBA.
- **Commandes du menu Fichier vérifiées.** Les identifiants des commandes d'Excel du menu Fichier (Accueil `PlaceTabHome`, Informations `TabInfo`, Enregistrer sous `TabSave`, Compte `TabHelp`, Options `ApplicationOptionsDialog`…) portent désormais le badge « vérifié ».

### Corrections

- Un projet sans onglet de ruban (Backstage seul) produisait un XML refusé par Excel ; il est maintenant valide.
- L'aperçu du menu Fichier se réduit pour tenir entièrement dans une fenêtre étroite.

### Simplification

- Le choix de la plateforme visée (« Windows / Autre ») est retiré de la barre de l'aperçu : la compatibilité est évaluée pour Excel sous Windows, la seule plateforme vérifiée. Les projets qui précisaient une autre plateforme s'ouvrent comme avant.

### Compatibilité

- Un fichier `.cuic` de Backstage, ou un projet `.cuis` qui en contient un, ne s'ouvre pas dans les versions antérieures à la 1.9.0 : elles indiquent qu'il a été créé par une version plus récente. Les autres fichiers restent lisibles par la 1.8.

## 1.8.1

Correctif d'affichage. Les projets et les classeurs ne changent pas.

### Corrections

- Quand la fenêtre est étroite, les boutons de l'en-tête et des barres d'outils (module VBA avec plusieurs composants, panneau Propriétés, bibliothèques d'images, catalogue idMso) passent à la ligne au lieu de sortir du cadre ou de se chevaucher. Le bouton « Exporter XML / Enregistrer Office » n'affiche alors que son icône, avec son nom en info-bulle.

## 1.8.0

Mise à jour majeure : projets, composants, modèles, menus clic droit avancés, compléments, traitement par lot et assistant IA. Les classeurs produits avec la 1.0.0 s'ouvrent et s'enregistrent comme avant.

### Nouveautés

- **Projets `.cuis`.** Un ruban s'enregistre indépendamment de tout classeur, se rouvre, puis s'applique au classeur de votre choix (bouton « Appliquer »).
- **Annuler / rétablir.** Chaque modification s'annule (Ctrl+Z) et se rétablit (Ctrl+Y).
- **Onglets contextuels et Backstage.** Les onglets qu'Excel affiche pour un tableau, un graphique ou une image se complètent dans l'éditeur, et le menu Fichier (Backstage) se construit élément par élément.
- **Compatibilité.** Choisissez la version d'Excel visée : chaque commande, icône et menu porte un badge « vérifié », « documenté » ou « inconnu », d'après les listes officielles de Microsoft et des relevés faits dans Excel. Un rapport résume le projet.
- **Composants et bibliothèque.** Un groupe, un onglet ou un menu se range avec son code VBA dans un composant `.cuic`, réutilisable dans tout projet. Des composants sont fournis.
- **Modèles métier.** Gestion de stocks, gestion commerciale et tableau de bord, avec leur ruban, leur code VBA et la macro « Préparer le classeur ».
- **Menus clic droit avancés.** Les 89 menus de la liste officielle de Microsoft ; des entrées affichées seulement là où elles ont un sens (feuille, tableau, colonne, cellule non vide…), avec le code VBA généré ; copie d'une entrée vers d'autres menus ; sous-menus.
- **Compléments `.xlam`.** Ouverture, modification et enregistrement d'un complément ; code VBA généré adapté au complément ; procédure guidée pour le créer dans Excel.
- **Appliquer à plusieurs classeurs** (version de bureau). Contrôle préalable de chaque fichier, copies dans un dossier de sortie, rapport CSV ; les originaux ne sont jamais modifiés.
- **Assistant IA contrôlé.** Décrivez ce que vous voulez : CustomUI Studio prépare une demande pour l'outil d'IA de votre choix, puis vérifie sa réponse avec ses propres règles avant toute modification. L'application ne se connecte à rien et n'envoie rien.

### Corrections

- Un onglet ou un groupe natif d'Excel sans libellé n'est plus renommé à l'export.
- Un retour à la ligne dans une info-bulle est conservé.
- Un attribut qu'un contrôle n'accepte pas est signalé au lieu d'être retiré sans prévenir.
- Un fichier dont l'extension ne correspond pas au contenu (par exemple un `.xlsm` renommé en `.xlam`) est refusé avec une explication, comme le ferait Excel.

## 1.0.0

Première version stable. Les fonctions sont celles de la 0.8.0.

- **Microsoft Store.** Une version installable est en cours de publication sur le Microsoft Store. Elle sera signée par Microsoft et s'installera sans avertissement Windows.
- **Politique de confidentialité.** Elle est publiée dans [CONFIDENTIALITE.md](CONFIDENTIALITE.md) : l'application ne collecte et ne transmet aucune donnée, et fonctionne sans connexion à Internet.
- La version portable reste disponible, gratuite et sans installation.
- Les classeurs produits avec les versions précédentes s'ouvrent et s'enregistrent comme avant.

## 0.8.0

### Nouveautés

- **Interface en français ou en anglais.** Au premier lancement, l'application demande la langue ; une liste en haut de la fenêtre permet d'en changer à tout moment. Le choix est mémorisé.
- **Propriétés pilotées par VBA.** Dans les propriétés d'un contrôle, cochez ce qui doit pouvoir changer pendant l'utilisation du classeur : libellé, activé / grisé, visible / masqué, info-bulles, image. Dans vos macros, une seule ligne suffit ensuite :

  ```vb
  SetControlState "btnExporter", "enabled", False
  ```

  Le module `RibbonDESIGNER` généré mémorise la valeur et actualise le ruban. Tant que vous n'appelez pas `SetControlState`, la valeur saisie dans l'éditeur s'applique.
- **Glisser-déposer dans la Structure du ruban.** Onglets, groupes et contrôles se réorganisent à la souris : avant, après ou dans un autre élément. L'application refuse ce qu'Excel n'accepterait pas et dit pourquoi. Les flèches monter / descendre restent disponibles.
- **Menus clic droit : masquer davantage de commandes d'Excel.** Certaines commandes (Collage spécial, Insérer, Effacer le contenu, Filtrer, Trier…) ne peuvent pas être masquées par le ruban lui-même. Elles portent l'étiquette « VBA » : en les décochant, le module `RibbonDESIGNER` reçoit les procédures `MasquerCommandesNatives` et `RestaurerCommandesNatives`. Ce masquage agit sur tout Excel tant que le classeur est actif ; trois courtes procédures à coller dans `ThisWorkbook`, fournies en tête du module, rendent les commandes aux autres classeurs.
- **Code VBA plus parlant.** Les procédures générées contiennent des exemples en commentaire pour les cas courants.
- **Aperçu du clic droit.** Une croix permet de le fermer pour revoir le ruban.

### Corrections

- **Image supprimée de la bibliothèque :** elle est retirée du classeur à l'enregistrement, avec sa liaison. Auparavant elle restait dans l'archive.
- **Image réimportée sous le même nom :** le classeur reçoit bien la nouvelle image.
- **Image utilisée par un contrôle :** la supprimer demande confirmation en nommant les contrôles concernés.
- **Changement de format (CustomUI 2006 vers 2009, ou l'inverse) :** l'ancien fichier du ruban ne reste plus dans le classeur.
- **Panneau « Problèmes » :** textes clarifiés.

Les propriétés pilotées par VBA, le masquage par VBA et les classeurs dont on a supprimé ou remplacé des images ont été essayés dans Excel pour Microsoft 365 (version 16.0), en français.

## 0.6.0

### Nouveautés

- **Vérification du XML avec les schémas de Microsoft.** L'éditeur XML contrôle votre ruban en continu, hors ligne, avec les schémas CustomUI 2006 et 2009.
  - Panneau « Problèmes » : chaque défaut a sa ligne, une explication et, quand c'est possible, la correction à faire. Un clic place le curseur dessus.
  - Les erreurs sont soulignées dans l'éditeur.
  - L'enregistrement dans un classeur et l'export XML sont bloqués tant qu'il reste une erreur, pour ne plus obtenir un ruban qui disparaît sans explication dans Excel.
- **Menus clic droit : masquer les commandes d'Excel en un clic**, pour la cellule, l'en-tête de ligne, l'en-tête de colonne et le tableau.
  - Liste des commandes d'Excel avec une case à cocher chacune.
  - Préréglages : « Menu minimal », « Sans copier-coller », « Sans insertion ni suppression », « Tout afficher ».
  - L'aperçu montre le menu tel qu'Excel l'affichera. Cliquez sur une commande d'Excel pour la masquer ou placer un bouton juste avant ou après.

### Corrections

- **Code VBA généré.** Ces défauts empêchaient le ruban de s'afficher ou provoquaient « Incompatibilité de type » dans Excel :
  - les procédures `get…` (getLabel, getEnabled, getVisible…) et celle d'une commande d'Excel interceptée déclaraient un type pour leur valeur de retour ;
  - `getVisible` et `getEnabled` renvoyaient Faux par défaut : le contrôle disparaissait ou était grisé ;
  - `loadImage` était généré comme une fonction ;
  - `onAction` d'une liste déroulante ou d'une galerie ne recevait pas l'index de l'élément choisi ;
  - `onChange` d'une zone de texte nommait mal son paramètre.
- **Boutons bascule et cases à cocher :** chacun garde son propre état (auparavant, tous partageaient le même).
- **Attributs refusés par Excel :** l'éditeur ne propose plus 26 attributs que le format interdit (par exemple une image sur une case à cocher, un libellé sur un bouton fractionné). Excel refusait alors tout le ruban.
- **Libellé fixe et callback ensemble** (`label` et `getLabel`, `visible` et `getVisible`…) : seul le callback est écrit, et l'éditeur le signale.
- **Aperçu du clic droit :** les images personnalisées s'affichent.
- **Identifiant d'un groupe ou d'un onglet :** le panneau Propriétés ne perd plus la sélection pendant la saisie.
- **Images chargées par VBA :** un ruban qui utilise `loadImage` peut être enregistré sans embarquer les images.

Le code VBA généré, le refus des attributs interdits et les menus clic droit ont été essayés dans Excel pour Microsoft 365 (version 16.0), en français.

## 0.4.0

### Nouveautés

- **Menus contextuels (clic droit) :** nouvelle section « Menus contextuels » dans la Structure du ruban.
  - Choix du menu d'Excel à compléter : cellule, en-tête de ligne, en-tête de colonne, tableau structuré, tableau croisé dynamique, forme (ou tout autre nom).
  - Ajout de boutons, cases à cocher, sous-menus, séparateurs… : seuls les contrôles autorisés dans un menu clic droit sont proposés.
  - Position réglable : avant ou après une commande d'Excel (Couper, Copier, Coller…), ou à la fin du menu.
  - Aperçu du menu clic droit, callbacks VBA générés, relecture depuis l'éditeur XML.
  - Format CustomUI 2009 (Office 2010 et suivants) : l'application propose de basculer si votre projet est en 2006.

### Corrections

- **Aucune perte de données à la synchronisation XML :** les menus contextuels, le Backstage et les onglets contextuels présents dans un classeur étaient supprimés en cliquant sur « Synchroniser ». Ils sont conservés et réécrits à la place exigée par Office.
- **Changement d'identifiant d'un contrôle :** le panneau Propriétés ne perd plus le contrôle sélectionné pendant la saisie de son identifiant.

## 0.3.0

Première version publique.

- Construction visuelle du ruban : seuls les éléments autorisés par Excel sont proposés.
- Formats CustomUI 2006 (Office 2007) et 2009 (Office 2010 et suivants).
- Aperçu en direct avec listes, menus et info-bulles.
- Bibliothèque imageMso, images personnalisées et catalogue des commandes natives d'Excel.
- Module VBA `RibbonDESIGNER` généré, importé par la macro `ImporterModuleRibbonDESIGNER`.
- Éditeur XML synchronisé, contrôle complet avant l'enregistrement.
- Classeur non reconstruit : seul le ruban change, vos feuilles, données et macros VBA restent intactes.
