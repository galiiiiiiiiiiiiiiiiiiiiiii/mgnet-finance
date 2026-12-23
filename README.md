# MGNET Finance

Aplikasi dashboard keuangan bulanan MGNET berbasis Node.js + Express + SQLite.

## Fitur
- Login administrator.
- Data keuangan per bulan dan per tahun.
- Pemasukan, pembayaran ISP, pengeluaran biaya operasional.
- Fee Ijan 30% dan Fee Galih 10% dihitung dari `Pemasukan - Pembayaran ISP`.
- Hasil bersih: `Pemasukan - ISP - Operasional - Fee Ijan - Fee Galih`.
- Ringkasan tahunan dan export CSV.
- Data tersimpan di `data/mgnet-finance.sqlite` pada server.

## Kebutuhan
- Ubuntu Server 22.04/24.04 atau distro Linux lain.
- Node.js 20 atau lebih baru.
- NPM.

## Menjalankan di VPS
```bash
# Masuk ke folder aplikasi
cd mgnet-finance

# Install dependency
npm install

# Buat konfigurasi
cp .env.example .env
nano .env
```

Isi `.env` dengan password administrator dan session secret yang kuat. Contoh membuat session secret:
```bash
openssl rand -hex 32
```

Jalankan:
```bash
npm start
```

Aplikasi listen pada `127.0.0.1:3000`, sehingga sebaiknya diakses melalui Nginx reverse proxy + HTTPS, bukan membuka port aplikasi langsung ke internet.

## Contoh Nginx
Buat konfigurasi server block, misalnya `/etc/nginx/sites-available/finance`:
```nginx
server {
    listen 80;
    server_name finance.domainanda.com;

    location / {
        proxy_pass http://127.0.0.1:3000;
        proxy_http_version 1.1;
        proxy_set_header Host $host;
        proxy_set_header X-Real-IP $remote_addr;
        proxy_set_header X-Forwarded-For $proxy_add_x_forwarded_for;
        proxy_set_header X-Forwarded-Proto $scheme;
    }
}
```
Aktifkan konfigurasi dan pasang SSL dengan Certbot. Saat memakai HTTPS, `NODE_ENV=production` membuat cookie sesi hanya dikirim melalui koneksi aman.

## Menjalankan sebagai service
Buat `/etc/systemd/system/mgnet-finance.service`:
```ini
[Unit]
Description=MGNET Finance
After=network.target

[Service]
Type=simple
User=www-data
WorkingDirectory=/opt/mgnet-finance
EnvironmentFile=/opt/mgnet-finance/.env
ExecStart=/usr/bin/npm start
Restart=always
RestartSec=5

[Install]
WantedBy=multi-user.target
```
Pastikan folder `/opt/mgnet-finance/data` dapat ditulis oleh `www-data`, lalu:
```bash
sudo systemctl daemon-reload
sudo systemctl enable --now mgnet-finance
sudo systemctl status mgnet-finance
```
Sesuaikan lokasi Node/npm jika instalasi Node di VPS menggunakan path berbeda.

## Backup database
Database berada di `data/mgnet-finance.sqlite`. Untuk backup konsisten, hentikan service sebentar atau gunakan SQLite backup tooling. Jangan menghapus file database saat aplikasi sedang berjalan.

## Catatan keamanan
- Ganti username/password default pada `.env`.
- Jangan upload `.env` atau folder `data/` ke GitHub publik.
- Gunakan HTTPS melalui Nginx.
- SQLite cocok untuk aplikasi keuangan internal dengan satu server dan beban transaksi ringan-menengah. Jika kelak ada banyak pengguna yang menulis bersamaan atau kebutuhan integrasi lebih besar, pertimbangkan database server.
