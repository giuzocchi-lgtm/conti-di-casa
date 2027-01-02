# ZHome (ex Conti di Casa)

App per i pagamenti di casa: foto o PDF di una fattura → Claude legge i dati → l'app riconosce doppioni, richiami e piani di pagamento → salva tutto su Google.

| Parte | Dove |
|---|---|
| App | GitHub Pages (`index.html`) |
| Documenti (foto/PDF) | Google Drive → `Conti di Casa/<Fornitore>/` |
| Elenco fatture | Google Sheets → `Conti di Casa — Fatture` |
| Allarmi | Google Calendar → calendario `Conti di Casa` (3 giorni prima + il giorno stesso alle 7:00) |
| Lettura documenti | Claude API, chiamata da Google Apps Script (la chiave non sta mai su GitHub) |

Tempo di installazione: circa 20 minuti.

---

## 1. Chiave Claude (5 min)

1. Vai su https://console.anthropic.com e crea un account.
2. **Billing**: carica un credito (bastano pochi franchi per iniziare).
3. **API Keys → Create Key**, nome `conti-di-casa`. Copia la chiave (inizia con `sk-ant-…`): si vede una sola volta.

## 2. Script Google (10 min)

1. Vai su https://script.google.com → **Nuovo progetto**, nome `Conti di Casa`.
2. Cancella il contenuto di `Code.gs` e incolla il file `apps-script/Code.gs`. Salva.
3. **Impostazioni progetto** (ingranaggio) → **Proprietà script** → aggiungi:
   - `ANTHROPIC_API_KEY` = la chiave del punto 1
   - `APP_TOKEN` = un codice lungo scelto da te (es. 20 caratteri misti). È la password dell'app.
4. Torna all'editor, scegli la funzione **setup** e premi **Esegui**. Autorizza l'accesso (Drive, Fogli, Calendar, servizi esterni).
   - Se compare "App non verificata": **Avanzate → Vai a Conti di Casa**. È il tuo script.
   - Nel log trovi i link alla cartella e al foglio.
5. **Esegui il deployment → Nuovo deployment** → tipo **App web**:
   - Esegui come: **Me**
   - Chi ha accesso: **Chiunque**
   (Serve perché l'app su GitHub possa chiamarlo. Senza il codice `APP_TOKEN` lo script non risponde a nessuno.)
6. Copia l'**URL dell'app web** (finisce con `/exec`).

> Se in futuro modifichi lo script: **Gestisci deployment → modifica → Versione: Nuova versione**. L'URL resta lo stesso.

## 3. GitHub Pages (5 min)

1. Su GitHub crea un repository, es. `conti-di-casa` (può essere pubblico: nel codice non c'è nessun dato né chiave).
2. Carica `index.html` (e se vuoi questo `README.md`). **Non** serve caricare la cartella `apps-script`, ma non è un problema se c'è.
3. **Settings → Pages → Source: Deploy from a branch → main / root** → Save.
4. Dopo 1–2 minuti l'app è su `https://<tuo-utente>.github.io/conti-di-casa/`.

## 4. Primo avvio sul telefono

1. Apri l'indirizzo GitHub Pages → si apre **Impostazioni**.
2. Inserisci URL della web app e codice di accesso → **Salva e prova**.
3. Dal menu del browser: **Aggiungi a schermata Home**, così si apre come un'app.

## 5. Accesso per tua moglie

- Sul suo telefono: stesso indirizzo, stessi URL e codice.
- In Google Calendar: condividi il calendario `Conti di Casa` con lei → riceve anche lei gli allarmi.
- Se vuole vedere i documenti anche da Drive: condividi la cartella `Conti di Casa` con lei.

---

## 6. Import automatico da Gmail (facoltativo)

1. Incolla in Apps Script il `Code.gs` aggiornato e salva.
2. Proprietà script → aggiungi `GMAIL_FROM` con i mittenti separati da virgola, es. `sunrise.ch, css.ch, ail.ch`.
3. Scegli la funzione **setupMail** → **Esegui** → autorizza l'accesso a Gmail.
4. **Gestisci deployment → modifica → Versione: Nuova versione → Esegui il deployment** (l'URL resta lo stesso).

Da quel momento, ogni ora:
- le mail con PDF/immagini dei mittenti scelti vengono lette da Claude e messe nell'app con l'allarme;
- qualsiasi altra mail: mettile tu l'etichetta **Conti di Casa/Da importare**;
- le mail importate ricevono l'etichetta **Conti di Casa/Importata** (non vengono lette due volte).

Alla prima apertura dell'app le fatture arrivate per mail passano dal controllo doppioni/richiami. Se il caso è incerto compare "Da mail: controlla" con il pulsante **Dati giusti**.

## 7. Budget e "chi paga" (Giuly / Iza)

- **Budget** (in alto): stipendi al mese, una riga per persona, e budget per categoria con chi la paga.
- Le fatture vanno da sole nella categoria giusta in base al fornitore; quelle senza categoria si assegnano con un tocco.
- Ogni fattura ha il nome di chi paga: tocca il nome per cambiarlo (Giuly → Iza → Comune).
- In alto: filtro **Tutti / Giuly / Iza / Comuni**. In Impostazioni: "Questo telefono è di", per proporre in automatico il nome giusto.
- Serve lo `Code.gs` aggiornato (colonna `who` nel foglio): incolla il codice nuovo e fai **Nuova versione** del deployment.

## 8. Estratti conto e chat del budget

- **Budget → Importa estratti conto**: CSV o PDF dall'e-banking (fino a 12 file). Claude trova stipendio, pagamenti fissi e spesa media per categoria; spunti cosa applicare. I file restano su Drive in `Estratti conto`.
- **Budget → Consigli**: chat salvata e condivisa tra Giuly e Iza. Si possono chiedere obiettivi ("3'000 franchi entro giugno"): Claude propone le modifiche al budget e voi le applicate con **Applica al budget**.
- Richiede lo `Code.gs` aggiornato + **Nuova versione** del deployment.

## 9. Calendario di famiglia (Giuly + Iza)

- Pulsante **Calendario** in alto: mese con i pallini colorati (Giuly blu, Iza viola, Liam azzurro, Liberty rosa, Tutti verde, fatture arancio). Tocca un giorno per vedere cosa c'è; **+ Evento** per aggiungere.
- Gli eventi stanno nel calendario Google **Famiglia** (creato dallo script al primo uso): si vedono anche in Google Calendar sui telefoni.
- Eventi ripetuti (ogni settimana / mese / anno, es. compleanni), promemoria sul telefono, luogo e note.
- Gli eventi aggiunti direttamente in Google Calendar nel calendario Famiglia compaiono anche nell'app.
- Installazione: incolla il `Code.gs` aggiornato → **Gestisci deployment → Nuova versione**. Facoltativo: esegui **setupFamiglia** per vedere il nome del calendario nel log.
- Per Iza: Google Calendar (da PC) → calendario **Famiglia** → **Impostazioni e condivisione → Condividi con persone specifiche** → la sua mail → **Apportare modifiche agli eventi**. Dall'app lo vede già, perché usate lo stesso collegamento.
- Usare un calendario già esistente: proprietà script `FAM_CAL_NAME` = nome del calendario (prima di aprire il calendario la prima volta).

## 10. Lista della spesa

- Pulsante **Spesa** in alto: scrivi una o più cose separate da virgola → **Aggiungi**. Tocca una voce quando l'hai comprata.
- **Comprati di recente**: un tocco per rimettere in lista le cose che comprate spesso.
- La lista è salvata nel foglio Google: Giuly e Iza vedono la stessa. Non serve aggiornare lo script.

## 11. Scadenze ricorrenti (assicurazioni, tasse, abbonamenti)

- Si inseriscono con **Ricorrente** (ogni mese, 2, 3, 6 mesi o anno): allarme nel calendario "Conti di Casa" e pallino arancio nel calendario di famiglia.
- Scadenze senza pagamento (collaudo auto, rinnovo documenti, compleanni): **Calendario → + Evento → Ripeti ogni anno** con promemoria.

## 12. Note di casa

- Pulsante **Note** nella pagina principale: note, liste da spuntare, categoria (Casa, Manutenzione, Auto, Scuola, Spese, Idee, Altro) e per chi.
- **Fissa in alto** per le note importanti; ricerca nel testo.
- Con una data di promemoria la nota va anche nel calendario **Famiglia** (serve lo script aggiornato).
- Salvate nel foglio Google: Giuly e Iza vedono le stesse note.

## 13. Energia (fotovoltaico)

- Pulsante **Energia**: produzione, consumo, rete, wallbox, kWh di oggi e grafico 24 ore, con ora e fonte del dato.
- Fonti: Home Assistant ogni 5 minuti (cartella `home-assistant`) e riserva FusionSolar ogni ora (proprietà `FS_USER`, `FS_PASS`, poi **setupEnergia**).

## Come lavora

- **Foto**: viene letto anche il QR svizzero. Importo, IBAN e riferimento presi dal QR (esatti), il resto dal testo.
- **PDF** (es. fatture arrivate per mail): letti direttamente da Claude, max 9 MB.
- **Doppione** (stesso fornitore + stesso n./riferimento + stesso importo): non entra in lista, il documento viene salvato come "Copia" sulla fattura esistente.
- **Richiamo** (parola richiamo/sollecito/Mahnung/rappel, oppure n. fattura originale, oppure importo più alto): la nuova versione va in pagamento con allarme, l'originale va in archivio, documenti collegati. Spese di sollecito calcolate.
- **Richiamo di una fattura segnata come pagata**: avviso rosso, da controllare con l'estratto conto.
- **Piano di pagamento**: una voce per ogni rata, ognuna con il suo allarme.
- **Pagata / Archivia**: l'evento sparisce dal calendario.
- **Caso incerto**: l'app chiede con un tap a quale fattura si riferisce.

## Costi

- GitHub Pages, Google Drive, Fogli, Calendar, Apps Script: gratis.
- Claude API: pagamento a consumo, pochi centesimi per documento. Il modello si può cambiare con la proprietà `MODEL`.

## Problemi frequenti

| Messaggio | Soluzione |
|---|---|
| Codice di accesso errato | Il codice in Impostazioni deve essere uguale ad `APP_TOKEN` |
| Non raggiungo Google | URL sbagliato o deployment non fatto come "Chiunque" |
| Claude ha risposto 401 | Chiave API errata |
| Claude ha risposto 400 / credito | Credito finito sulla Console |
| Modifiche allo script non attive | Nuovo deployment → Nuova versione |

## Regole dell'app

Elenco aggiornato delle regole di funzionamento. Ogni nuova regola richiesta si aggiunge qui.

1. **Prima il confronto, poi il salvataggio.** Ogni foto viene confrontata con tutte le fatture (da pagare, pagate, archiviate) e il modulo dice subito: nuova, già pagata, già in lista, richiamo.
2. **Richiami.** Si collegano per riferimento QR, numero della fattura vecchia o fornitore. Se la prima era già pagata, l'app avvisa. Priorità: 2° richiamo, 1° richiamo, scadute, poi per data.
3. **"Spese di sollecito" citate in una fattura normale** non la trasformano in un richiamo.
4. **Più pagine, un documento.** Il QR si cerca in tutte le pagine, anche se è da solo sull'ultima. IBAN, importo e riferimento del QR valgono più del testo.
5. **Niente doppioni su Drive.** Foto annullate, rifatte o di fatture già presenti vanno nel cestino.
6. **Non tutto è una fattura.** Polizze, ricapitolazioni, terzo pilastro e comunicazioni vanno tra i documenti, per tipo e fornitore.
7. **Parametri attivi.** Una modifica della polizza aggiorna la scheda esistente: i parametri nuovi diventano attivi dalla loro data, i vecchi restano nella storia.
8. **Tipo già usato.** Se il tipo di un documento non è chiaro, vale quello già usato per lo stesso fornitore.
9. **Fissi e automatici.** Modificare una scadenza ricorrente cambia solo quella scadenza.
10. **Qualsiasi lettera, un solo pulsante.** L'app legge tutto il testo e decide: da pagare, documento, cosa da ricordare.
11. **Date in programma.** Appuntamenti e termini trovati nel testo vengono proposti: confermati, vanno nel calendario Famiglia; senza data, nelle note.
12. **Non pagare, perché.** Ogni fattura aperta è controllata contro: già pagate, doppioni in lista, addebiti automatici, movimenti del conto, richiami di fatture pagate, indicazioni scritte sul foglio.
13. **Storico dei conti.** Un movimento vale per una fattura sola. Riferimento o numero uguale = già pagata; solo nome e importo uguali = da controllare.
14. **Piani di pagamento.** Un piano già inserito non si duplica; la fattura originale va in archivio.
15. **Coperture.** Una polizza completa sostituisce l'elenco, una modifica lo integra, un documento più vecchio non cambia nulla. Le modifiche arrivate per mail aggiornano la scheda esistente.
16. **Domande sui documenti.** La risposta usa solo il testo dei documenti e cita la fonte; se non è scritto, lo dice.
17. **Senza rete non si perde nulla.** Le modifiche restano sul telefono e partono da sole quando torna il collegamento.
18. **Livello del richiamo.** Letto dal foglio (1°, 2°, ultimo avviso) e corretto a mano in "Che cos'è". Vale il più alto tra foglio e storia.
19. **Respiro.** Solo per i periodi difficili. 2° richiamo e ultimo avviso: subito. 1° richiamo: fino alla sua scadenza, poi circa 30 giorni. Fattura: circa 60 giorni dopo la scadenza. Affitto, leasing, assicurazioni, Stato e rate: mai oltre la scadenza.
20. **Prima le urgenti.** Con un importo limitato, se un'urgente non ci sta non si propongono al suo posto fatture che possono aspettare.
21. **File per la banca** (pain.001.001.09). Mai fatture da non pagare, automatiche, in euro o con IBAN o riferimento non validi. Creare il file non le segna pagate.
22. **Spese vere.** I movimenti del conto senza fattura entrano nel budget per negozio e categoria. Non contati: giroconti, pagamenti di fatture già in lista, ciò che segnate "Non è una spesa".
23. **Imposte.** L'app raccoglie, non decide cosa è deducibile. I pagamenti valgono per l'anno in cui sono stati pagati.
24. **Compiti.** "Fatto" passa alla volta dopo e alla persona dopo nel turno.
25. **Riepilogo.** Mail ogni domenica verso le 18, solo agli indirizzi scritti in Impostazioni. Vuoto = spento.
26. **Backup.** Una copia del foglio a settimana, alla prima apertura dell'app; si tengono le ultime 8.
27. **Menu.** Ricette e proposte le scrive Claude tenendo conto delle allergie segnate in Emergenze; si confermano prima di salvarle e vanno sempre controllate.
28. **Ricettario.** Una base mediterranea per 4 persone più i vostri piatti salvati. La settimana proposta alterna legumi, pesce, pasta, carne bianca e uova; salta i piatti usati da poco e quelli che toccano un'allergia segnata.
29. **Crea la mia settimana.** Riempie colazioni, pranzi e cene liberi, non sovrascrive quelli già scelti, somma gli ingredienti in una lista sola e toglie ciò che è già in casa. Si salva solo dopo la conferma.
30. **Incolla azioni.** Una riga di testo per modifica (ARCHIVIA, PAGATA, SCADENZA, NUOVA, ATTESA, RISPOSTA). Numero e importo devono indicare una sola fattura aperta, altrimenti la riga si salta e si dice perché. Si salva solo dopo "Conferma"; "Annulla tutto" rimette le fatture com'erano. Mai eliminazioni, mai altro testo eseguito.
31. **Conti e fatture, un elenco solo.** In alto "Da pagare adesso": scadute e prossimi 7 giorni, con numero e totale. Gli avvisi "Non pagare" e "Controlla prima" restano sempre visibili, anche per le fatture più avanti (fuori dal totale). Più avanti, Automatiche, Pagate e Archiviate sono chiuse, ognuna col suo totale; le sostituite da un richiamo non si contano.
32. **Righe corte.** Chiusa: nome breve, importo, scadenza, chi paga, richiamo. Toccandola si apre con tutti i dati e i pulsanti, uguali anche nella ricerca. Il nome breve è solo a schermo: il fornitore salvato non cambia.
33. **Annulla.** Dopo Pagata o Archivia resta per 8 secondi; rimette solo stato e data di pagamento.
34. **+ Aggiungi.** Un pulsante solo: Foto / PDF, A mano, Ricorrente, Incolla azioni.
35. **QR nei PDF.** Le pagine si leggono sul telefono con pdf.js (cartella `lib`, licenza Apache 2.0). Se non riesce, il PDF si legge come prima.
36. **Numero di fattura mancante.** Prima di salvare l'app avvisa, ma lascia salvare. Un numero trovato nelle informazioni aggiuntive del QR si propone e va confermato.
37. **In attesa.** Con "Incolla azioni" (ATTESA, RISPOSTA) o "Aggiungi nota" la fattura tiene la storia dei contatti e la data per ricontrollare. Resta aperta: importo e scadenza non cambiano, e se è scaduta si vede. Fino a quella data sta in "In attesa di risposta", poi torna in alto in "Da pagare adesso" con "Nessuna risposta: ricontatta". Si conta una volta sola.
38. **Storia dei contatti.** Le note si aggiungono e non si sovrascrivono, anche se scrivono due telefoni. Pagata e Archivia tolgono l'attesa e tengono la storia; un richiamo la eredita. È salvata con la fattura, nel campo `docs`, voce `contatti`: lo script di Google non cambia.
39. **Link con azioni.** `#azioni=` seguito dal testo codificato con encodeURIComponent apre "Incolla azioni" con l'anteprima, dopo PIN e caricamento dei dati, anche se ZHome è già aperta. È solo testo e non salva mai da solo. Dopo Conferma, Annulla o Chiudi l'indirizzo si pulisce.
40. **NUOVA: doppioni e riferimento.** Stesso numero e stesso importo di una fattura già presente: possibile doppione, si inserisce solo spuntando la sua casella e poi Conferma. In fondo si può aggiungere il riferimento QR: deve essere valido per quell'IBAN.
41. **NUOVA: allegato.** Nell'anteprima ogni riga NUOVA ha "Allega foto o PDF", facoltativo, un file per riga. Dopo Conferma va su Drive nella cartella del fornitore, senza essere letto: i dati restano quelli scritti. Se il file non arriva la fattura si salva lo stesso e si può riprovare. "Annulla tutto" lo mette nel cestino di Drive.
42. **Di chi è la fattura.** Prima il numero cliente nel riferimento QR di 27 cifre, poi "Pagabile da" del QR, poi il nome letto. I numeri cliente stanno nel foglio Google (azione CLIENTE), mai nel codice. Si confronta solo con le fatture della stessa persona.
43. **Richiami.** Se il numero originale c'è già, il richiamo aggiorna la stessa fattura: una riga sola, i due numeri restano e la ricerca trova con entrambi. Se non c'è, è una fattura nuova con la nota "richiamo, originale non presente". Stesso fornitore e stesso importo non bastano mai per unire.
44. **Dubbio vero.** Al massimo due fatture possibili, stessa persona, importo uguale o più alto solo per le spese. "È una fattura nuova" sta sempre in alto.
45. **Richiamo di una fattura pagata.** Si avvisa sempre e si sceglie: "Riporta a da pagare" o "È pagata, conserva il richiamo".
46. **Una schermata prima di salvare.** Persona, fornitore, importo, scadenza e cosa succede; poi Conferma o Annulla. Le fatture arrivate da mail si salvano da sole solo nei casi certi.
47. **Pagamenti dalla nuova app.** Interruttore in Impostazioni, spento di norma, salvato nel foglio (riga `pagapp`): vale per tutti i telefoni. Acceso, "Conti e fatture", pagina principale, "Da sapere", ricerca, calendario di ZHome e "Chiedi a Claude" leggono `zhome-pagamenti.json` da Drive in sola lettura. Le fatture del foglio non si toccano e non si contano. Spento, torna tutto come prima.
48. **Con l'interruttore acceso** ZHome non crea fatture, pagamenti fissi o allarmi e non ne toglie. "Entro il…", file per la banca, Excel, pagamenti ricorrenti e tappe del piano sono nascosti. Le fatture da Gmail stanno in un riquadro a parte, fuori dai totali.
49. **Il file.** Lo script legge solo file con quel nome esatto, di proprietà di chi l'ha pubblicato; vale il più recente e i più vecchi vanno nel cestino dopo una lettura riuscita. I testi sono dati: mai HTML. Serve lo `Code.gs` aggiornato (Nuova versione del deployment).
50. **Aggiungi una lettera apre la chat.** Con i pagamenti dalla nuova app accesi e il "Link della chat di Claude" scritto in Impostazioni (solo `https://claude.ai/`, salvato solo su quel telefono, mai nel codice né nel foglio) il tasto si chiama "Interagisci con l'agente" e apre la chat; la apre anche "💬 Chiedi a Claude" (pagina principale e Piano). Campo vuoto: funziona come prima.
51. **Documenti da Drive.** Azione `documentiNuovi`: legge `zhome-doc-ID.json` e le sue pagine dalla cartella principale di Drive, solo file propri. Crea la scheda `zdoc-ID`, sposta le foto, mette avvisi e appuntamento nel calendario Famiglia e solo alla fine sposta il JSON. Un blocco per documento; se si ferma a metà riprende senza doppioni. Nessuna lettura con Claude.
52. **Documento non arrivato.** File rovinato o foto mancante: resta su Drive, non ferma gli altri e compare in "Da sapere" con il motivo.
53. **Conti Giuly e Iza.** Entrate, pagamenti e saldi scritti in ZHome diventano file `zhome-movimento-ID.json` su Drive (azioni `movimentoNuovo`, `movimentiInAttesa`, `movimentoTogli`). Li registra Claude; ZHome toglie l'attesa quando l'ID è in `registrati`.
54. **Un ID per inserimento**, creato dal telefono e usato anche nei nuovi tentativi: niente doppioni. Senza rete o con lo script vecchio l'inserimento resta sul telefono e riparte da solo.
55. **Pagamenti con un tocco.** Sul telefono di Giuly, se nel file c'è `link`, "Conti e fatture" e "Da pagare" sono veri collegamenti esterni; "Vedi qui" apre la pagina di ZHome.

## Storico dei conti (2-3 anni)

1. Dall'e-banking scarica i movimenti in CSV o XML (camt.053). I PDF funzionano, ma sono più lenti.
2. **Budget → Importa estratti conto** → scegli di chi è il conto e i file → **Carica nello storico pagamenti**.
3. L'app mostra il periodo coperto, i mesi mancanti e le fatture aperte che risultano già pagate.

Ricaricare lo stesso file non crea doppioni. Richiede `Code.gs` aggiornato + **Nuova versione** del deployment.

## Ripristinare un backup

Google Drive → Conti di Casa → Backup → apri la copia → copia le righe che servono nel foglio "Conti di Casa — Fatture". I documenti (foto e PDF) non sono nella copia: restano nelle loro cartelle.

## Classeur digitale: una foto e basta

Dopo la foto l'app decide da sola e mostra dove ha messo la lettera:

| Che cos'è | Dove va |
|---|---|
| Fattura, richiamo, piano di pagamento | Conti, da pagare, con allarme |
| Accredito, nota di credito, rimborso | Conti → Accrediti ricevuti, e tra le entrate del budget del mese |
| Assicurazione, contratto, attestato | Documenti di casa, nella categoria giusta |
| Appuntamento, termine | Calendario Famiglia (senza data: note), la lettera tra i documenti |
| Pubblicità | Non si salva |

- Si salva da solo solo se la lettura è sicura. Se importo, IBAN o fornitore non sono certi, o manca una pagina, si apre il modulo da controllare.
- **Non è giusto?** nella schermata finale: correggi, sposta, aggiungi una pagina o elimina.
- La copia resta sempre su Google Drive e si apre dall'app.
- Se la lettura non riesce compare il motivo e **Riprova**, senza rifare la foto.
- **Più fogli:** dopo la prima foto tocca **Altra pagina o altra lettera** (massimo 15 foto), poi **Leggi**. Un foglio solo parte da sé dopo 6 secondi. Le pagine diventano un solo documento, con una sola copia in PDF.
- **Più lettere insieme:** fotografale di seguito. L'app capisce quali fogli stanno insieme, le salva separate e mostra l'elenco. Se è tutto un documento solo: **È una lettera sola**. Un PDF viene sempre letto come un documento solo.
