# Automatisation des invitations Teams depuis Excel

Ce dépôt contient un script Python (`teams_inviter.py`) qui lit un planning stocké dans un fichier Excel et crée automatiquement des invitations Microsoft Teams via l'API Microsoft Graph. Chaque réunion est envoyée depuis votre compte Microsoft 365 après authentification (flux *device code*).

## Fonctionnalités principales

- Lecture d'un fichier Excel où la première ligne contient les en-têtes :
  - `Topic` : intitulé de la réunion.
  - `Estimated time` (optionnel) : durée ou remarque générique.
  - Une ou plusieurs colonnes de date (ex. `09/01/2025`, `10/01/2025`, …) contenant l'horaire pour ce jour (`11am - 12am`, `14:00-15:30`, etc.).
  - `Participants` : liste d'adresses e-mail séparées par virgule, point-virgule ou retours à la ligne.
- Ajout automatique d'un préfixe au sujet des réunions (`Préfixe + Nom du Topic`).
- Création d'une réunion Teams en ligne pour chaque créneau renseigné et envoi de l'invitation à tous les participants.
- Mode simulation (`--dry-run`) pour vérifier les événements avant l'envoi.

## Prérequis

1. **Python** 3.10 ou plus récent.
2. Installation des dépendances Python :
   ```bash
   python -m venv .venv
   source .venv/bin/activate  # ou .venv\Scripts\activate sur Windows
   pip install -r requirements.txt
   ```
3. **Application Azure AD** disposant des droits `Calendars.ReadWrite` en délégué :
   1. Se connecter au [Portail Azure](https://portal.azure.com/).
   2. Enregistrer une nouvelle application (**App registrations** > **New registration**).
   3. Ajouter la plateforme « *Mobile and desktop applications* » avec l'URI de redirection `https://login.microsoftonline.com/common/oauth2/nativeclient`.
   4. Dans **API permissions**, ajouter l'autorisation déléguée `Microsoft Graph > Calendars.ReadWrite` et cliquer sur **Grant admin consent** si nécessaire.
   5. Noter l'`Application (client) ID` et l'`Directory (tenant) ID` qui serviront à lancer le script.

Le flux *device code* vous demandera de saisir un code sur `https://microsoft.com/devicelogin`. La session sera rattachée à votre compte Microsoft : les invitations seront envoyées en votre nom.

## Préparer le fichier Excel

- La première ligne doit contenir les en-têtes.
- Les colonnes de date peuvent être au format texte (`09/01/2025`) ou date Excel. Le script tentera de les détecter automatiquement.
- Les cellules associées à une date doivent contenir un créneau horaire (`8:00 - 9:30`, `10h-12h`, `15:00`). Si une seule heure est fournie, la durée par défaut est d'une heure.
- Les participants doivent être identifiés par leurs e-mails.

Exemple simplifié :

| Topic                        | Estimated time | 09/01/2025     | 10/01/2025 | Participants                  |
|-----------------------------|----------------|----------------|------------|-------------------------------|
| D365 Introduction Usergions | 11am - 12am    | 11am - 12am    |            | user1@contoso.com; user2@... |
| Second                      | 12pm - 1pm     |                | 12pm-1pm   | user1@contoso.com             |

## Utilisation

```bash
python teams_inviter.py planning.xlsx \
    --client-id "<APPLICATION_CLIENT_ID>" \
    --tenant-id "<DIRECTORY_TENANT_ID>" \
    --prefix "TP Blue Ghana" \
    --timezone "Europe/Paris"
```

Options principales :

- `--prefix` : texte préfixé au sujet de chaque réunion.
- `--prefix-separator` : séparateur entre le préfixe et le sujet (défaut : espace).
- `--timezone` : fuseau horaire IANA utilisé pour construire les événements (`Europe/Paris`, `Africa/Abidjan`, …).
- `--topic-column`, `--participant-column`, `--estimated-time-column` : noms de colonnes personnalisés si votre fichier diffère de l'exemple.
- `--dry-run` : affiche le corps des requêtes Graph sans créer d'événements (recommandé pour tester).
- `--verbose` : active des logs supplémentaires utiles pour le débogage.

Lors de la première exécution (et ensuite périodiquement), le script affichera un message du type :

```
Pour vous connecter, utilisez un navigateur web pour ouvrir la page https://microsoft.com/devicelogin et entrez le code ABCDEF pour vous authentifier.
```

Après validation, le script créera chaque réunion et affichera l'URL Teams lorsque disponible.

## Bonnes pratiques

- Exécuter d'abord en `--dry-run` pour valider la détection des créneaux et la mise en forme des sujets.
- Vérifier que les participants sont tous membres de votre organisation ou autorisés à recevoir des invitations.
- Conserver le fichier Excel en UTF-8 afin d'éviter les problèmes de caractères spéciaux.

## Dépannage

- **Aucune réunion détectée** : vérifier les intitulés des colonnes et les formats de date/heure.
- **Erreur d'authentification** : confirmer le `client-id`, le `tenant-id` et les permissions accordées à l'application.
- **Heures incorrectes** : s'assurer que le fuseau horaire (`--timezone`) correspond à celui attendu et que les cellules contiennent des horaires interprétables (`08:00`, `8am`, `8h`...).

## Licence

Ce projet est fourni « tel quel » sans garantie. Adaptez-le selon vos besoins internes.
