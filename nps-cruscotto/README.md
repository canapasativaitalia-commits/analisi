# Cruscotto NPS Europa — Web App

App React per triage e classificazione NPS per famiglie (FFOO / Lab / QC).
**Non** include funzioni di elusione controlli.

## Requisiti
- Node.js 18+ (consigliato 20)

## Avvio locale
```bash
npm install
npm run dev
```

## Link condivisibile (Vercel)
1) Carica questa cartella su GitHub
2) Su Vercel: New Project → Import Git Repository → seleziona il repo
3) Framework: Vite
4) Build: `npm run build` • Output: `dist`
5) Deploy → ottieni URL pubblico

### Password / accesso limitato
- Vercel/Netlify permettono protezioni (password) oppure SSO (per intranet/tenant).

## Dataset condiviso (consigliato)
Per avere *gli stessi dati per tutti*:
- Metti un `dataset.json` in `public/dataset.json` (l’app lo carica automaticamente al primo avvio).
- Puoi generarne uno dall’app col pulsante **dataset.json** e poi sostituire il file in `public/`.

## Import XLSX (opzionale)
- Foglio `Database`: Nome, Categoria, Famiglia, Sottofamiglia, Cues, Note, Fonte, Rischio
- Foglio `Pattern`: Pattern/Regex, Categoria, Famiglia, Peso, Note
