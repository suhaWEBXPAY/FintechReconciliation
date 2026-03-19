# Ubuntu Server Deployment Guide

## Prerequisites
- Ubuntu server (20.04 or 22.04 LTS recommended)
- SSH access to the server
- Your app files ready to transfer

---

## 1. Connect to Your Server

```bash
ssh your_user@your_server_ip
```

---

## 2. Update System & Install Dependencies

```bash
sudo apt update && sudo apt upgrade -y
sudo apt install -y python3 python3-pip python3-venv mysql-server nginx git ufw
```

---

## 3. Set Up MySQL

```bash
sudo mysql_secure_installation
```

Then create the database and a dedicated user:

```bash
sudo mysql -u root -p
```

Inside the MySQL shell:

```sql
CREATE DATABASE recon CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci;

CREATE USER 'reconuser'@'localhost' IDENTIFIED BY 'YourStrongPassword123!';
GRANT ALL PRIVILEGES ON recon.* TO 'reconuser'@'localhost';
FLUSH PRIVILEGES;
EXIT;
```

> All tables are created automatically by the app on first startup via `db.init_db()`. No manual schema setup is needed.

---

## 4. Transfer App Files

From your **Windows machine**, open a terminal and run:

```bash
scp -r "C:/Users/suham/Downloads/reconciliation_app_mysql/reconciliation_app_final/reconciliation_app" your_user@your_server_ip:/home/your_user/
```

Alternatively, use **FileZilla** or **WinSCP** to upload via SFTP.

---

## 5. Set Up Python Virtual Environment

```bash
cd /home/your_user/reconciliation_app
python3 -m venv venv
source venv/bin/activate
pip install -r requirements.txt
pip install gunicorn
```

---

## 6. Configure the `.env` File

```bash
nano /home/your_user/reconciliation_app/.env
```

Set the following values:

```env
OPENAI_API_KEY=sk-proj-...your-key...
OPENAI_MODEL=gpt-4o-mini
FLASK_SECRET_KEY=change-this-to-a-long-random-string

MYSQL_HOST=127.0.0.1
MYSQL_PORT=3306
MYSQL_USER=reconuser
MYSQL_PASSWORD=YourStrongPassword123!
MYSQL_DB=recon
```

To generate a secure secret key:

```bash
python3 -c "import secrets; print(secrets.token_hex(32))"
```

Restrict file permissions:

```bash
chmod 600 /home/your_user/reconciliation_app/.env
```

---

## 7. Test the App

```bash
source venv/bin/activate
python app.py
```

If no errors appear, all tables will be created in the database. Press `Ctrl+C` to stop.

---

## 8. Create a systemd Service

```bash
sudo nano /etc/systemd/system/reconapp.service
```

Paste the following (replace `your_user` with your actual username):

```ini
[Unit]
Description=Reconciliation App
After=network.target mysql.service

[Service]
User=your_user
WorkingDirectory=/home/your_user/reconciliation_app
Environment="PATH=/home/your_user/reconciliation_app/venv/bin"
EnvironmentFile=/home/your_user/reconciliation_app/.env
ExecStart=/home/your_user/reconciliation_app/venv/bin/gunicorn -w 2 -b 127.0.0.1:8000 app:app
Restart=always

[Install]
WantedBy=multi-user.target
```

Enable and start the service:

```bash
sudo systemctl daemon-reload
sudo systemctl enable reconapp
sudo systemctl start reconapp
sudo systemctl status reconapp
```

The status should show `active (running)`.

---

## 9. Configure Nginx as Reverse Proxy

```bash
sudo nano /etc/nginx/sites-available/reconapp
```

Paste:

```nginx
server {
    listen 80;
    server_name your_server_ip_or_domain;

    client_max_body_size 50M;

    location / {
        proxy_pass http://127.0.0.1:8000;
        proxy_set_header Host $host;
        proxy_set_header X-Real-IP $remote_addr;
        proxy_set_header X-Forwarded-For $proxy_add_x_forwarded_for;
    }
}
```

Enable the site and restart Nginx:

```bash
sudo ln -s /etc/nginx/sites-available/reconapp /etc/nginx/sites-enabled/
sudo nginx -t
sudo systemctl restart nginx
```

---

## 10. Open Firewall

```bash
sudo ufw allow OpenSSH
sudo ufw allow 'Nginx Full'
sudo ufw enable
```

---

## 11. Access the App

Open a browser and go to:

```
http://your_server_ip
```

---

## Common Commands

| Task | Command |
|------|---------|
| View app logs | `sudo journalctl -u reconapp -f` |
| Restart app | `sudo systemctl restart reconapp` |
| Stop app | `sudo systemctl stop reconapp` |
| Restart Nginx | `sudo systemctl restart nginx` |
| MySQL shell | `sudo mysql -u reconuser -p recon` |

---

## Optional: Enable HTTPS with SSL

If you have a domain pointed at your server:

```bash
sudo apt install certbot python3-certbot-nginx
sudo certbot --nginx -d yourdomain.com
```

Certbot will automatically configure Nginx for HTTPS and set up auto-renewal.

---

## Notes

- Replace `your_user`, `your_server_ip`, and `YourStrongPassword123!` throughout with your actual values.
- Never commit the `.env` file to version control — it contains sensitive credentials.
- The `client_max_body_size 50M` in Nginx allows large Excel file uploads.
