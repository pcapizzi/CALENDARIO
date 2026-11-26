# Aggiornare il calendario dal browser

L’aggiornatore è un progetto Apps Script separato. Legge `Code.gs` dal ramo pubblico `main` e aggiorna il file del calendario identificato nel progetto di destinazione. Usa l’account Google con accesso in modifica. Il codice viene eseguito sui server di Google.

## Configurazione iniziale

1. Apri il foglio CALENDARIO e vai in **Estensioni → Apps Script → Impostazioni progetto**. Copia l’**ID script**. Il progetto deve contenere già una versione di `Code.gs` del calendario.
2. In [Apps Script](https://script.google.com/home), crea un progetto separato chiamato **Aggiorna calendario FIV**. Incolla il codice qui sotto nel file di script. In **Impostazioni progetto → Proprietà script**, aggiungi `CALENDARIO_SCRIPT_ID` con l’ID copiato.
3. Crea un progetto standard nella [console Google Cloud](https://console.cloud.google.com/projectcreate). Nel nuovo progetto Cloud abilita la [Google Apps Script API](https://console.cloud.google.com/apis/library/script.googleapis.com) e configura il consenso OAuth per il tuo account o per la tua organizzazione, secondo le impostazioni Workspace. Nel progetto Apps Script **Aggiorna calendario FIV**, vai in **Impostazioni progetto → Google Cloud Project → Cambia progetto** e inserisci il numero del progetto Cloud.
4. Attiva **Google Apps Script API** nelle [impostazioni del tuo account Apps Script](https://script.google.com/home/usersettings). Nelle impostazioni del progetto **Aggiorna calendario FIV**, rendi visibile il manifest e aggiungi gli `oauthScopes` indicati sotto, conservando le altre proprietà.
5. Nell’editor **Aggiorna calendario FIV**, seleziona `aggiornaCalendario` e premi **Esegui**. Google chiederà l’autorizzazione al primo utilizzo. Il registro mostra l’esito. Salva il link al progetto per aprirlo da qualunque computer.

## Aggiornamenti successivi

Dopo aver controllato il commit su `main`, apri **Aggiorna calendario FIV** da qualunque browser e premi **Esegui**. Durante l’esecuzione lascia chiuso l’editor del progetto collegato al foglio se ci sono modifiche in corso. L’API Google riscrive l’intero progetto, quindi l’aggiornatore legge prima i file correnti e reinvia il manifest e tutti gli altri file con il loro contenuto originale.

## Codice del progetto separato

```javascript
const CALENDARIO_SOURCE = 'https://raw.githubusercontent.com/pcapizzi/CALENDARIO/main/Code.gs';

function aggiornaCalendario() {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const targetId = PropertiesService.getScriptProperties().getProperty('CALENDARIO_SCRIPT_ID');
    if (!targetId || targetId === ScriptApp.getScriptId()) {
      throw new Error('Imposta CALENDARIO_SCRIPT_ID con l’ID del progetto collegato al foglio.');
    }

    const source = request(CALENDARIO_SOURCE);
    if (!isCalendarioSource(source)) {
      throw new Error('Il file ricevuto da GitHub non sembra essere lo script del calendario.');
    }

    const url = 'https://script.googleapis.com/v1/projects/' + encodeURIComponent(targetId) + '/content';
    const headers = { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() };
    const project = JSON.parse(request(url, { headers }));
    const matches = project.files.filter(file => file.type === 'SERVER_JS' && isCalendarioSource(file.source));
    if (matches.length !== 1) {
      throw new Error('Nel progetto di destinazione serve un solo file riconoscibile del calendario. Per il primo caricamento usa l’editor Apps Script.');
    }

    const target = matches[0];
    if (target.source === source) {
      console.log('Il calendario è già aggiornato.');
      return;
    }

    const files = project.files.map(({ name, type, source: current }) =>
      ({ name, type, source: name === target.name && type === target.type ? source : current }));
    const result = JSON.parse(request(url, {
      method: 'put',
      contentType: 'application/json',
      headers,
      payload: JSON.stringify({ files }),
    }));
    if (!result.files.some(file => file.name === target.name && file.type === target.type && file.source === source)) {
      throw new Error('Google non ha confermato il nuovo contenuto del file del calendario.');
    }
    console.log('Aggiornato ' + target.name + '.gs da GitHub.');
  } finally {
    lock.releaseLock();
  }
}

function isCalendarioSource(source) {
  return typeof source === 'string' &&
    /^function creaCartella\s*\(/m.test(source) &&
    /^function connectEventFolder\s*\(/m.test(source);
}

function request(url, options = {}) {
  const response = UrlFetchApp.fetch(url, {
    ...options, followRedirects: false, muteHttpExceptions: true,
  });
  const status = response.getResponseCode();
  if (status < 200 || status >= 300) {
    const body = response.getContentText();
    let details = '';
    try { details = JSON.parse(body).error?.message || ''; } catch (_) {}
    throw new Error((url === CALENDARIO_SOURCE ? 'GitHub' : 'Apps Script API') +
      ' (HTTP ' + status + ')' + (details ? ' ' + details : ''));
  }
  return response.getContentText();
}
```

## Permessi da aggiungere al manifest

```json
{
  "oauthScopes": [
    "https://www.googleapis.com/auth/script.external_request",
    "https://www.googleapis.com/auth/script.projects"
  ]
}
```

## Documentazione Google

- [Autorizzazione e accesso all’API](https://developers.google.com/apps-script/api/how-tos/enable)
- [Progetti Google Cloud](https://developers.google.com/apps-script/guides/cloud-platform-projects)
- [Aggiornamento dei file di un progetto](https://developers.google.com/apps-script/api/reference/rest/v1/projects/updateContent)
