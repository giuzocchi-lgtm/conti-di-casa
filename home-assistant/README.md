# ZHome · Home Assistant (da fare insieme a casa)

Obiettivo: Home Assistant legge l'inverter Huawei in locale e **spedisce i dati a Google ogni 5 minuti**.
L'app ZHome legge solo da Google: funziona ovunque, senza aprire porte e senza Tailscale.
Se a casa manca internet, ZHome usa la **riserva FusionSolar** (circa ogni ora) e mostra l'ora del dato.

## Ordine dei lavori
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
