# RSVP Victor & Valiha : mode d'emploi

Un QR code par faire-part. Tous ceux qui le scannent arrivent sur **le même questionnaire** :
s'il a déjà été rempli, ils voient les réponses et peuvent les modifier.
Les invités n'ont besoin d'aucun compte. Toi, tu as besoin d'un compte Google (gratuit).

Temps total : environ 15 minutes, une seule fois.

## 1. Créer le tableau
1. Va sur https://sheets.google.com et crée une feuille vide. Appelle-la « RSVP mariage ».
2. Menu **Extensions > Apps Script**. Un nouvel onglet s'ouvre.

## 2. Coller les deux fichiers
1. Dans `Code.gs`, efface tout et colle le contenu du fichier **Code.gs**.
2. Clique sur **+** à côté de « Fichiers » > **HTML**, et nomme-le exactement `Index` (sans .html).
   Efface tout et colle le contenu du fichier **Index.html**.
3. Pour recevoir un e-mail à chaque réponse (sur ton Proton par exemple), écris ton adresse
   tout en haut de `Code.gs`, entre les guillemets : `const EMAIL_ALERTE = 'toi@proton.me';`
4. Clique sur l'icône disquette pour enregistrer.

## 3. Mettre la page en ligne
1. En haut à droite : **Déployer > Nouveau déploiement**.
2. Roue dentée à côté de « Sélectionner le type » > **Application Web**.
3. « Exécuter en tant que » : **Moi**. « Qui a accès » : **Tout le monde**.
4. **Déployer**, puis accepte les autorisations (Google affiche un avertissement
   « application non validée » : clique sur « Paramètres avancés » puis « Accéder à… »,
   c'est normal car c'est toi qui l'as créée).
5. Copie l'**URL de l'application Web** (elle finit par `/exec`).

## 4. Ajouter tes faire-parts
1. Retourne sur ton Google Sheet et recharge la page. Un menu **💌 RSVP** apparaît.
2. **💌 RSVP > 1. Préparer l'onglet Invités**.
3. Dans la colonne B, écris **une ligne par faire-part** avec les noms écrits dessus
   (ex. « Marie et Paul Dupont »). Colonne C, facultatif : le nombre maximum de personnes
   pour ce faire-part (sinon 6).
4. **💌 RSVP > 2. Créer les codes et les liens**, colle l'URL copiée à l'étape 3.
   Chaque faire-part reçoit un code et son lien en colonne D.

Tu peux ajouter des faire-parts plus tard : relance simplement l'étape 2 (les liens déjà créés ne changent pas).

## 5. Les QR codes
Envoie à Claude le contenu des colonnes B et D (copier-coller) : il te renvoie un QR code
par faire-part, avec le nom en dessous.

## Suivre les réponses
Tout arrive dans l'onglet **Invités** : colonne E en vert « Vient » ou en rouge « Ne vient pas »,
le nombre, chaque personne avec son régime et son allergie, l'e-mail, le message, qui a rempli et quand.
Ne modifie pas la dernière colonne (cachée) : elle sert à réafficher les réponses.

## Si tu modifies le code plus tard
Déployer > Gérer les déploiements > crayon > Version : « Nouvelle version » > Déployer.
L'adresse ne change pas, donc les QR codes restent bons.

## Espace des mariés (onglets Photos et Merci)

- Le lien de votre faire-part (code VICT02) vous donne le rôle « chefs du mariage » : vous voyez les mêmes infos que les témoins (dont les prestataires) et, en bas des onglets **Photos** et **Merci**, un cadre « 👑 Espace des mariés ».
- Il faut un mot de passe : il se règle dans Code.gs, ligne `const MDP_CHEFS = '...'` (dans Apps Script uniquement, jamais sur GitHub). Après un changement : Déployer → Gérer les déploiements → crayon → Nouvelle version.
- **Photos** : case « Ouvrir l'espace photos pour tout le monde », un texte par groupe (invités / témoins / brunch), le lien de l'album du mariage et celui du brunch (les invités du brunch ne voient que le brunch). Quand vous collez un lien, l'aperçu de l'album (photo de couverture + titre) s'affiche. Enregistrer → c'est en ligne tout de suite.
- Les aperçus de liens demandent une autorisation Google une seule fois : dans l'éditeur Apps Script, choisir la fonction `autoriserApercus` puis Exécuter, et accepter.
- Tout ce que vous tapez s'affiche en aperçu au-dessus (bandeau jaune) ; rien n'est visible des invités avant « Enregistrer » avec la case cochée (bandeau vert).
- **Merci** : case « Ouvrir les remerciements » et un texte pour les invités, un pour les témoins, un pour les invités du brunch. Un groupe sans texte garde le cadenas.
- Les boutons « Voir comme » montrent ce que voit chaque groupe.
- Les réglages sont gardés dans Apps Script (Paramètres du projet → Propriétés du script → REGLAGES).

## Modifier le site depuis le téléphone (2026-12-12)

- Ouvrez votre lien (VICT02), allez dans Infos, Photos ou Merci, entrez le mot de passe une fois.
- Touchez le bouton jaune « ✏️ Modifier la page » : tout ce qui se modifie est encadré en pointillés.
- En haut, choisissez la version (Invités / Témoins / Brunch).
- Touchez un texte : une fiche s'ouvre en bas, vous voyez le changement en direct derrière. « ✓ Valider » = c'est en ligne. ✕ = on annule.
- « ＋ Ajouter… » sous chaque liste ; dans la fiche : 🗑 supprimer, ↑ ↓ déplacer.
- Photos et Merci : bouton « Ouvrir à tous » / « Fermer » en haut.
- « ✓ Terminer » pour revenir à la page normale.
