---
name: courtier-sharepoint
description: Rechercher, lire et modifier des pages, éléments de listes et documents SharePoint Online d’un site accordé via le courtier Microsoft Graph de KIAO.
---

# SharePoint Online

Depuis le paquet installé, choisir une opération nommée et fournir les objets `resource` et `parameters`. Une commande shell et un agent utilisent le même socket.

```sh
python3 scripts/client.py list
python3 scripts/client.py site.get --input examples/site-get.json
python3 scripts/client.py item.edit --input examples/item-edit.json
python3 scripts/client.py page.edit --input examples/page-edit.json
python3 scripts/client.py page.publish --input examples/page-publish.json
python3 scripts/client.py part.edit --input examples/part-edit.json
python3 scripts/client.py file.download --input examples/file-download.json --output guide.bin
python3 scripts/client.py file.replace --input examples/file-replace.json --source examples/guide.bin
```

L’inventaire relie les commandes historiques aux [opérations du paquet](inventory.json). Les chemins, colonnes, filtres et formes des réponses se trouvent dans les contrats indiqués par [le catalogue](operations.json). Le site est identifié par son ID Graph composite. Une bibliothèque nommée par un drive ID est rattachée au site lors de la préparation du droit. La recherche indexée vérifie les identifiants SharePoint dans chaque résultat. Pour les collections, le worker lit les pages successives et rend un seul tableau.

Relire la page, l’élément ou le document avant une écriture et reprendre l’ETag exact, guillemets compris. Sur un conflit 412, relire la version courante et réconcilier les changements. Après une soumission de page, vérifier `publishingState` puisque l’approbation du site peut rester en attente.

Le worker effectue l’échange Entra pour Microsoft Graph et garde le jeton dans l’exécution. Le profil fixe la connexion et les droits sur chaque site, page, liste ou document.

[Installation, connexion et qualification](references.md)
