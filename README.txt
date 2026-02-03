Railway Deployment Package
Generated on: 2026-02-03T13:32:33.143020 UTC

Files included:
- userbott.py (your bot script)
- requirements.txt
- Procfile

Steps to deploy:
1. Upload these files to a new GitHub repository.
2. Go to Railway → New Project → Deploy from GitHub.
3. After deploy, open Variables and set:
   BOT_TOKEN = your bot token
4. Add a Volume and mount it to: /app/data
5. (Optional) Update your script DB path to use: data/orders.db for persistence.
