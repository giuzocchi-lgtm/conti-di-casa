# ZHome · Home Assistant

Ogni minuto Home Assistant **manda i dati a Google e ritira i comandi delle wallbox** lasciati dall'app.
L'app ZHome parla solo con Google: funziona ovunque, senza aprire porte e senza Tailscale.

## Stato al 29.12.2026
- Il dongle accetta **una sola connessione Modbus** e la usano le wallbox: l'integrazione locale Huawei Solar è disattivata.
- I dati arrivano dal cloud con **FusionSolarPlus**, variante con comandi wallbox (HACS: `Matthias2703/FusionSolarPlus`).
  Per i comandi serve l'account **proprietario** dell'impianto: con quello installatore Huawei risponde 401.

## Collegamento a ZHome
1. Apps Script: incolla `apps-script/Code.gs`, esegui **setupEnergia** (nel log c'è `ENERGY_TOKEN`), poi Gestisci deployment → **Nuova versione**.
2. Home Assistant: `packages/zhome_energia.yaml` in `/config/packages/`, `zhome_url` e `zhome_energy_token` in `secrets.yaml`, riavvio.
3. Controllo: in ZHome → Energia compare "Aggiornato alle … · Home Assistant".

Un comando non ritirato entro 3 minuti scade e non parte più.

## Note precedenti (storico)
1. **Riserva FusionSolar (si può fare anche da fuori casa)**
   - Portale FusionSolar (account installatore) → Sistema → Gestione società → **Gestione Northbound** → Aggiungi.
   - Nome utente diverso dal tuo account, password 8–32 caratteri, scadenza lontana, **API di base** attive, seleziona il tuo impianto.
   - Apps Script → Impostazioni progetto → Proprietà script: `FS_USER`, `FS_PASS` (e `FS_URL` se il portale non è `eu5.fusionsolar.huawei.com`).
   - Esegui **setupEnergia**: crea il trigger orario e scrive nel log il codice `ENERGY_TOKEN` per Home Assistant.
2. **Home Assistant: collegamento all'inverter (a casa)**
   - IP fisso per il dongle nel router; prova `ping` dal terminale di HA.
   - Chiudi altri client Modbus (il dongle ne accetta uno), riavvia il dongle.
   - HACS → integrazione **Huawei Solar** (wlcrs) → IP del dongle, porta 502, slave ID 1.
3. **Invio a Google**: copia `packages/zhome_energia.yaml`, completa `secrets.yaml`, riavvia HA.
   Controllo: in ZHome → Energia compare "Aggiornato alle … · Home Assistant".
4. **Grafica uguale a ZHome**: HACS → Mushroom + card-mod; copia `themes/zhome.yaml`; nuova dashboard con `dashboard-zhome.yaml`.

Nomi dei sensori: quelli dell'integrazione Huawei Solar, **da verificare** al passo 2.
