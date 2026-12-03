# THM – Calcolatore costi trasferta

Calcolatore Python + interfaccia Streamlit per il Team Meeting (THM) di Milano:

1. per ogni dipendente calcola **notti**, **giorni di diaria** (check-in e check-out inclusi) e
   **costo di trasporto effettivo** (penale +30% se prenotato a meno di 14 giorni dal check-in);
2. decide in automatico **chi va nella House e chi in Hotel** risolvendo un problema di
   ottimizzazione intera (MILP) che massimizza il risparmio aziendale;
3. produce il **prospetto riepilogativo** con costi totali e **Saving netto (€ e %)** rispetto allo
   scenario base *Tutti in Hotel*, scaricabile in Excel.

Funziona con qualsiasi numero di persone (default: i 15 dipendenti di `examples/Viaggi.xlsx`) e
con una o più House.

## Avvio rapido

```bash
pip install -r requirements.txt
streamlit run app.py
```

Si apre il browser su `http://localhost:8501`. Senza caricare file l'app usa i dati di esempio.

### Pubblicazione su Streamlit Community Cloud

1. Carica la cartella su un repository GitHub.
2. Su <https://share.streamlit.io> → *New app* → scegli il repository, branch e `app.py`.
3. Le dipendenze vengono installate da `requirements.txt`.

## Uso dell'interfaccia

| Sezione | Cosa fai |
|---|---|
| Barra laterale | Parametri di costo: città evento, diaria €/giorno, massimale hotel €/notte, penale %, soglia giorni |
| 1 · Dati | Carichi l'Excel (o usi l'esempio), scarichi il template, vedi l'anteprima e gli eventuali errori |
| 2 · Prezzi trasporti | Prezzo di default per le città non in tabella (100 €) e prezzo base del biglietto per città di partenza (valori indicativi) |
| 3 · Modello | **Ipotesi e vincoli modificabili** (House, letti riutilizzabili, House obbligatoria, House da riempire, residenti alloggiati, persone forzate) e formula aggiornata in tempo reale |
| **CALCOLA** | Esegue validazione, calcoli e ottimizzazione |
| 4 · Risultati | Box di sintesi (saving, alloggio, totale, persone in House), un box per ogni voce di costo, allocazione, dettaglio per dipendente e **download .xlsx** |

Ogni problema viene mostrato con un messaggio chiaro (file mancante, formato non valido, colonne
mancanti, date errate, check-out prima del check-in, ipotesi in
contraddizione, parametri non validi…) con riga e colonna Excel e, quando serve, il **template da
seguire**.

## Formato dell'Excel di input

Una riga per dipendente; si legge il primo foglio (o quello scelto). L'intestazione può anche non
essere nella prima riga e i nomi colonna sono riconosciuti con piccole varianti.

| Colonna | Obbligatoria | Note |
|---|---|---|
| Nome | Sì | |
| Città | Sì | prezzo dalla tabella per città; se manca, prezzo di default (100 €) |
| Data Prenotazione | Sì | data Excel o GG/MM/AAAA |
| Data Check-in | Sì | |
| Data Check-out | Sì | ≥ check-in |
| Costo Trasporto | No | prezzo base per persona; ha la precedenza sulla tabella città |
| Costo Hotel/notte | No | tariffa hotel della persona (p_i), rimborsata fino al massimale; vuoto = massimale |

Esempi: `examples/Viaggi.xlsx` (15 persone) e `examples/Viaggi_20.xlsx` (20 persone).

## Regole di calcolo

- **Notti** = check-out − check-in; **giorni diaria** = notti + 1; **pasti** = giorni × 50 €.
- **Trasporto effettivo** = prezzo base × 1,30 se (check-in − prenotazione) < 14 giorni
  (a 14 giorni esatti nessuna penale). Prezzo base, in ordine di priorità: colonna *Costo
  Trasporto* dell'Excel, 0 € per chi parte dalla città dell'evento, tabella per città, prezzo di
  default (100 €, modificabile) per le città non in tabella.
- **Hotel**: notti × min(p_i, 130 €), dove p_i è la tariffa della persona (se manca, 130 €).
- **House**: costo fisso 3.500 € se prenotata, indipendente da quante persone e notti.

Trasporti e pasti non dipendono dall'alloggio: nel riepilogo sono mostrati come voci di costo
ma non confrontati. Il confronto con *Tutti in Hotel* riguarda l'alloggio e il totale.

## Il modello di ottimizzazione

Variabili: `x_ih = 1` se la persona *i* dorme nella House *h* (0 = Hotel), `y_h = 1` se la House
*h* è prenotata. `c_i = n_i · min(p_i, 130)` è il costo hotel che si evita mettendo *i* in House.

```
max Z = Σ c_i·x_ih − Σ F_h·y_h          (risparmio sull'alloggio)
```

Ipotesi modificabili nella sezione 3 (ognuna diventa un vincolo):

| Ipotesi | Vincolo | Default |
|---|---|---|
| House disponibili (K posti, costo F) | parametri del modello | Complaion House, 10, 3.500 € |
| Un letto per persona per tutto il soggiorno | `Σ_i x_ih ≤ K_h·y_h` | sì |
| …oppure il letto si libera quando chi lo occupa riparte | `Σ_{i presenti la notte t} x_ih ≤ K_h·y_h` per ogni notte | no |
| House obbligatoria | `y_h = 1` | no |
| Se prenotata, la House va riempita | `Σ_i x_ih ≥ K_h·y_h` | no |
| I residenti nella città dell'evento vengono alloggiati | se no: `x_ih = 0` e alloggio 0 € | sì |
| Persone forzate in Hotel / in una House | `x_ih = 0` / `x_ih = 1` | nessuna |

A parità di risparmio si sceglie in ordine alfabetico del nome. Il problema è risolto in modo
esatto con `scipy.optimize.milp`.

Con i dati di esempio vanno in House le 10 persone con più notti (35 notti → 4.550 € di hotel
evitati contro 3.500 € di costo fisso). Saving netto **1.050 €** (9,3% del totale, 16,8%
dell'alloggio). Con 20 persone la House resta da 10 posti: ci vanno le 10 con più notti (39) e
il saving sale a **1.570 €**.

## Struttura

```
app.py                 interfaccia Streamlit
thm_calc/
  config.py            parametri e default
  io_excel.py          lettura/validazione input, template
  calc.py              notti, diaria, trasporto, costo hotel
  optimizer.py         modello MILP House/Hotel
  model.py             formula leggibile (LaTeX/testo)
  report.py            riepilogo ed Excel di output
  pipeline.py          flusso completo
examples/Viaggi.xlsx   dati di esempio (15 dipendenti)
tests/                 test pytest (casi limite, ottimalità vs forza bruta, UI)
```

## Test

```bash
pip install -r requirements-dev.txt
pytest
```

Su Windows, nei test dell'interfaccia può comparire una riga `Windows fatal exception: access
violation`: è un'eccezione gestita internamente dal solutore HiGHS alla prima risoluzione su un
thread secondario, che Python stampa solo perché pytest attiva `faulthandler`. I test passano e
l'app non ne è influenzata. Il codice esegue tutte le risoluzioni su un unico thread persistente,
perché chiamare HiGHS da un thread nuovo a ogni rerun di Streamlit su Windows rallenta fino a
bloccarsi.
