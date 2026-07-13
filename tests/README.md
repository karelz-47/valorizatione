# Percorso di verifica ripetibile

Il file `fixtures/sanitized_movements.xlsx` contiene esclusivamente dati sintetici
e non identificativi. Usarlo per la verifica locale; non caricare esportazioni reali.

## Controllo automatico

```bash
python -m pip install -r requirements-dev.txt
pytest -q
```

Il test `test_sanitized_workbook_fixture_supports_upload_to_docx_path` legge il
workbook, applica la stessa normalizzazione e aggregazione del caricamento, verifica
un esempio di data di fine mese e costruisce un DOCX scaricabile con dati sintetici.
Gli altri test coprono l'importazione da blocco dati e i campi manuali obbligatori.

## Smoke test UI locale

```bash
streamlit run streamlit_app.py --server.address 127.0.0.1 --server.port 8080
```

1. Aprire `http://127.0.0.1:8080` e, nella sezione **Carica i movimenti**, verificare
   l'istruzione italiana `.xls/.xlsx`, il limite di **200 MB** e usare il pulsante del
   browser anche se la sua stringa interna è in inglese.
2. Caricare `tests/fixtures/sanitized_movements.xlsx`.
3. Nella sezione **Dati cliente**, incollare questo blocco e premere **Importa dati**:

   ```text
   Contract number: TEST-0001
   Policyholder: Esempio Cliente
   Permanent residence: Via Esempio 1, Roma, Italia
   Personal number: TSTCLN80A01H501Z
   ```

4. Sostituire almeno un valore nei campi manuali per confermare che il percorso
   manuale resta disponibile. Verificare il messaggio sotto **Data valorizzazione**:
   la scelta proposta è sempre l'ultimo giorno di un mese.
5. In **Verifica e scarica**, verificare l'anteprima e che sia disponibile
   **Scarica lettera Word**. Scaricare e aprire il DOCX: deve contenere dati
   sintetici, numero polizza `TEST-0001` e le tabelle dei movimenti.
