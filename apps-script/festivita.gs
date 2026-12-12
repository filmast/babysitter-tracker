/**
 * Festività italiane per il backend (Google Apps Script).
 *
 * Il promemoria a Silvia parte dal backend Apps Script, che non è in questo repo.
 * Per non mandarlo nei festivi:
 *   1. In Apps Script crea un nuovo file "festivita.gs" e incolla questo contenuto.
 *   2. Nella funzione che invia il promemoria (quella collegata al trigger a tempo),
 *      prima di mandare l'email aggiungi:
 *
 *        if (isGiornoFestivo(new Date())) return;      // oggi è festivo: nessun promemoria
 *
 *      Se il promemoria riguarda un giorno diverso da oggi (es. "registra le ore di ieri"),
 *      passa quella data: isGiornoFestivo(dataDelGiorno).
 *
 * Stessa logica dell'app (index.html): nazionali + Pasquetta + San Francesco (dal 2026)
 * + patrono di Roma (29/06, modificabile in PATRONO).
 */
var PATRONO = { month: 6, day: 29 }; // Santi Pietro e Paolo, Roma

function pasqua_(year) {
  var a = year % 19, b = Math.floor(year / 100), c = year % 100;
  var d = Math.floor(b / 4), e = b % 4, f = Math.floor((b + 8) / 25);
  var g = Math.floor((b - f + 1) / 3), h = (19 * a + b - d - g + 15) % 30;
  var i = Math.floor(c / 4), k = c % 4, l = (32 + 2 * e + 2 * i - h - k) % 7;
  var m = Math.floor((a + 11 * h + 22 * l) / 451);
  return { month: Math.floor((h + l - 7 * m + 114) / 31), day: ((h + l - 7 * m + 114) % 31) + 1 };
}

function festivita_(year) {
  var md = ['01-01', '01-06', '04-25', '05-01', '06-02', '08-15', '11-01', '12-08', '12-25', '12-26'];
  if (year >= 2026) md.push('10-04'); // San Francesco d'Assisi, di nuovo festa nazionale dal 2026
  var p = pasqua_(year);
  var lun = new Date(Date.UTC(year, p.month - 1, p.day + 1));
  md.push(('0' + (lun.getUTCMonth() + 1)).slice(-2) + '-' + ('0' + lun.getUTCDate()).slice(-2));
  if (PATRONO) md.push(('0' + PATRONO.month).slice(-2) + '-' + ('0' + PATRONO.day).slice(-2));
  return md;
}

/** true se la data (Date o 'YYYY-MM-DD') è sabato, domenica o festivo, nel fuso di Roma. */
function isGiornoFestivo(date) {
  var s = typeof date === 'string' ? date.slice(0, 10)
        : Utilities.formatDate(date, 'Europe/Rome', 'yyyy-MM-dd');
  var dow = new Date(s + 'T12:00:00Z').getUTCDay();
  if (dow === 0 || dow === 6) return true;
  return festivita_(parseInt(s.slice(0, 4), 10)).indexOf(s.slice(5)) !== -1;
}
