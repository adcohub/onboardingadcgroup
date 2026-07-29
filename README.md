# Onboarding ADC Group — Nuova UI

Versione aggiornata del portale con design rifinito. **Drop-in replacement** del tuo attuale repository — stessa architettura (vanilla JS, niente build step, niente React).

## Cosa c'è dentro

| File | Cosa fa |
|---|---|
| `index.html` | La nuova UI completa (HTML + CSS + JS inline) — **sostituisce il tuo `index.html`** |
| `data.js` | Stessa struttura del tuo `data.js` di produzione — invariato |
| `logo.png` | Il logo Advanced Dental Center — invariato |

## Come installare

1. Apri la cartella del tuo repo `Onboarding-ADC-group`.
2. **Sostituisci `index.html`** con quello di questo pacchetto.
3. Mantieni `data.js` e `logo.png` esistenti — sono identici a quelli inclusi qui (puoi tenere i tuoi).
4. Apri `index.html` nel browser. Fatto.

Niente da installare, niente `npm`, niente Babel.

## Cosa è cambiato rispetto alla vecchia versione

- **Header dinamico**: hero centrato grande sulla home, slim laterale quando entri in un ruolo
- **Iconografia in stroke (Lucide-style)** al posto delle emoji — più professionale
- **Activity row ridisegnata**: tile colorato 36×36 + titolo + meta + azioni — più leggibile e meno "candy"
- **Module head con meta**: "Modulo N · X risorse" + barra di progresso a destra
- **Riga indice** sotto l'header: conteggi reali (`7 moduli · 46 risorse · 20 giorni di affiancamento`)
- **Welcome state pulito**: la card "Benvenuto in ADC Group" è stata rimossa (era ridondante con l'hero)
- **Nessuna stima fittizia di tempo** — il Piano Formativo resta la fonte di verità

## Cosa resta identico

- Tutta la logica della tua versione: `localStorage` per il progresso, modali Piano/Obiettivi/Upload, reset, toast
- Lo stesso `data.js` (URL NotebookLM, Drive, Read.ai)
- Lo stesso modello dati (roles → modules → items)
- Le stesse keys di `localStorage` (`adc_progress_v1`, `adc_piano_v1`, `adc_obiettivi_v1`) — **il progresso esistente degli utenti viene preservato**

## Font

Caricati dalla CDN di Google Fonts (Playfair Display + DM Sans). Stessa cosa che facevi prima — nessuna modifica.

## Note

- Se hai bisogno di una versione **offline** (font bundled), fammi sapere — preparo i WOFF2.
- Se vuoi che il `📚 Materiale di Supporto` (presente in Check In / Check Out) abbia uno stile diverso, è già differenziato (badge viola al posto del numero del modulo).
