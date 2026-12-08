---
document:
  status: DRAFT
  role: PRIMARY_SOURCE
---

# Installer le paquet SharePoint

Le candidat cible le site fictif Engineering. Pour une installation, le propriétaire renseigne le tenant, l’hôte du site, les GUID de collection et de web, les identités de pages, listes, bibliothèques et colonnes dans [le périmètre](examples/scope.json). Vérifier la bibliothèque dans la liste des drives du site et le document dans cette bibliothèque avant de délivrer le droit. Utiliser les permissions Graph et le consentement requis pour les opérations retenues. Les opérations compatibles avec `Sites.Selected` demandent aussi un droit sur le site. Microsoft Search et la découverte de sites ont leurs propres exigences de permissions.

Exécuter `python3 tools/build.py` dans le dépôt spécialisé, relire les contrats et créer un nouveau commit. Installer le paquet exporté par `git archive` comme dépendance APM locale du consommateur avec `apm install --target codex,claude`. Dans le worker, importer le commit Git et approuver les empreintes de son reçu.

```sh
worker http-broker import "$repo" "$commit"
worker http-broker approve sharepoint "$commit" "$contract_sha256" "$manifest_sha256"
```

La connexion propriétaire utilise `type=sharepoint`, `mode=graph`, `authScheme=graphApplication` et `baseUrl=https://graph.microsoft.com`. Elle fixe comme `tokenUrl` l’URL de tenant exacte du flux `clientCredentials` du contrat. Le propriétaire transmet l’ID d’application dans `user` et le secret dans `secret`, sur l’entrée privée de `worker http-broker connection-set NOM`. Le worker envoie au point Entra `/{tenant}/oauth2/v2.0/token` un formulaire avec `grant_type=client_credentials`, `client_id`, `client_secret` et `scope=https://graph.microsoft.com/.default`. Il garde le bearer pendant la durée `expires_in`, plafonnée à une heure et à l’expiration de la connexion. Une erreur d’authentification du service invalide le jeton de l’exécution.

Dans `httpGrants`, lier le reçu approuvé, la connexion, l’opération et la ressource exacte. Les valeurs de `fromParameters` sont bornées par le contrat et par `parameterValues` du profil. Par exemple, `/fields` autorise le dictionnaire de colonnes entier. L’ETag appartient à la ressource de l’écriture. Le client accepte le même fichier JSON qu’un System Script. Le shell peut aussi envoyer directement les quatre champs du canal.

```sh
curl --disable --fail-with-body --silent --show-error --unix-socket "$KIAO_CHANNEL_SOCKET" \
  --json "$(jq '. + {integration:"sharepoint",operation:"sharepoint.site.get"}' examples/site-get.json)" \
  http://localhost/delegate/http
```

Les routes de pages et de listes incluent le site. Les fichiers nomment le couple site et drive dans le droit. Les réponses de fichiers vérifient la collection, le web et le drive. La recherche applique un modèle KQL lié au site, des termes admis, une région et une pagination bornée. Chaque hit doit porter les identifiants SharePoint attendus. Le worker vérifie le chemin, les filtres et l’origine des continuations. Les champs libres, les URL de téléchargement et les champs hors projection restent privés.

L’édition de colonnes et le renommage utilisent `If-Match`. Les opérations de page et de partie requièrent une lecture de version juste avant l’écriture. La lecture de la partie doit aussi confirmer qu’elle est textuelle. Le remplacement d’un fichier vérifie le type, l’ETag, puis envoie les octets avec `If-Match`. Un précontrôle par lecture laisse une fenêtre de concurrence jusqu’à l’écriture. La publication retourne HTTP 204, puis une relecture de l’état permet de distinguer soumission et publication effective. Le téléchargement demande un traitement privé du 302 Graph vers une origine explicitement admise, avec vérification du document, des limites et de l’intégrité des octets. Le droit de contenu nomme exactement une bibliothèque dans `drives`, le fichier, son ETag et le SHA-256 des octets attendus. R2 vérifie l’appartenance de la bibliothèque sur les pages de la collection du site. Il vérifie la facette fichier, le parent, la collection et le web. Le profil propriétaire fixe la cible HTTPS du CDN dans `redirectTargets`, avec l’origine, le chemin et les noms des paramètres signés. Le client vérifie aussi les octets avant de créer le fichier local. Le plafond du paquet est de 1 Mio en lecture et 32 Kio en remplacement. Sur le PUT, le worker transmet le même ETag dans `If-Match`. La protection contre une course après la lecture dépend du point d’accès Graph. Une réponse d’écriture incertaine appelle une relecture avant toute répétition.

Pour reproduire les essais, utiliser le checkout du worker R2 au commit `dd0cce7dabc31193c5b4753b81f69431abf61b8c` avec ses modules Go voisins, Python 3, Go, OpenSSL et curl. La capture historique provient de `skill-sharepoint` au commit `fefef509837a624c3fa6fe9ff723cb763dc66578`. Les témoins Entra et Graph reçoivent des requêtes TLS sur loopback avec des identifiants de recette.

```sh
python3 -m unittest discover -s tests
sh tests/build-session.sh "$worker_source" "$tmp/session"
python3 tests/qualify.py --session "$tmp/session" --out "$tmp/sharepoint.json"
python3 tests/content.py --session "$tmp/session" --out "$tmp/content.json"
python3 tests/legacy.py "$legacy_sharepoint" "$tmp/legacy.json"
cmp tests/legacy-wire.json "$tmp/legacy.json"
```

[Flux Entra](https://learn.microsoft.com/en-us/entra/identity-platform/v2-oauth2-client-creds-grant-flow) · [Édition des colonnes](https://learn.microsoft.com/en-us/graph/api/listitem-update?view=graph-rest-1.0) · [Publication de page](https://learn.microsoft.com/en-us/graph/api/sitepage-publish?view=graph-rest-1.0) · [Téléchargement Graph](https://learn.microsoft.com/en-us/graph/api/driveitem-get-content?view=graph-rest-1.0)

La qualification APM se rejoue par `sh tests/verify-apm.sh` avec APM 0.39.1. Le script exécute le client dans les projections Codex et Claude du même consommateur vierge.
