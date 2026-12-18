# Kastice

Storefront + admin for Kastice (homemade bakes, pre-order only).

| URL | File |
|---|---|
| `kastice.vercel.app` | `public/index.html` |
| `kastice.vercel.app/admin` | `public/admin/index.html` |

The site is plain static HTML. All data (menu, orders, chat, content) lives in
Google Sheets and is served by the Apps Script in `backend/Code.gs`.

## Folder layout

```
kastice/
├── public/              <- what Vercel publishes
│   ├── index.html       storefront
│   ├── admin/index.html admin dashboard
│   ├── favicon.png
│   ├── robots.txt
│   └── images/
├── backend/Code.gs      Google Apps Script (NOT served by Vercel)
├── design-system/       CSS reference pages (NOT served)
├── vercel.json
└── README.md
```

## Deploy

1. Push this folder to a GitHub repo.
2. On vercel.com: **Add New → Project →** import the repo. Framework preset: **Other**.
   Leave build command empty. (`vercel.json` already sets the output directory to `public`.)
3. In **Settings → Domains**, rename the project/domain to `kastice` to get `kastice.vercel.app`
   (if the name is taken Vercel will say so and you pick another).

## Backend (Apps Script) checklist

The `API` URL near the top of the script in both HTML files points to your Apps Script web app.
For the Vercel site to talk to it:

- Apps Script -> **Deploy -> Manage deployments**: type **Web app**, *Execute as* **Me**,
  *Who has access* **Anyone**.
- After editing `backend/Code.gs`, paste it into the Apps Script editor and
  **Deploy -> Manage deployments -> Edit -> New version**. The `/exec` URL stays the same.
- If you ever create a brand-new deployment the URL changes: update `var API=` in
  `public/index.html` and `public/admin/index.html`.

## Notes

- `/admin` is hidden from search engines (robots.txt, meta tag, header) but is protected only by
  the admin password. Use a strong one.
- Admin live preview loads `/?preview=1` from the same site.
