# MPC Configurateur sur Render

Fichiers nécessaires :
- main.go
- index.html
- go.mod
- render.yaml

## Déploiement
1. Créer un dépôt GitHub vide.
2. Ajouter les quatre fichiers du dossier à la racine du dépôt.
3. Sur Render : New > Blueprint ou New > Web Service.
4. Connecter le dépôt GitHub.
5. Si Web Service manuel :
   - Runtime : Go
   - Build Command : go build -tags netgo -ldflags "-s -w" -o app
   - Start Command : ./app
6. Déployer.

Le serveur utilise automatiquement la variable PORT fournie par Render.
