/**
 * Acronest 2027 · Receptor de inscripciones
 * Proyecto de Apps Script en la cuenta acronest.fest@gmail.com, publicado como aplicación web.
 * Cada inscripción de la web se guarda como una fila nueva, y llega un mail a la organización.
 * A la persona inscripta le llega un mail con los datos para transferir la seña.
 */
var ORG_EMAIL = 'acronest.fest@gmail.com';
var SHEET_ID = '1ocdqg-a7vCwrWuOomPVuyY1W91WDPQIXpQ4oNOfYOw4'; // planilla "Acronest 2027 · Inscripciones"

var COLUMNS = [
  ['date', 'Fecha'], ['name', 'Nombre'], ['email', 'Email'], ['whatsapp', 'WhatsApp'], ['instagram', 'Instagram'],
  ['from', 'De dónde'], ['ticket', 'Entrada'], ['nest', 'Nido'], ['price', 'Precio (€)'], ['partner', 'Pareja dúo'],
  ['bed', 'Cama'], ['share_with', 'Comparte cama con'], ['disciplines', 'Disciplinas'], ['level', 'Nivel'], ['role', 'Rol'],
  ['experience', 'Experiencia'], ['diet', 'Comida'], ['allergies', 'Alergias'], ['source', 'Cómo se enteró'],
  ['payment', 'Forma de pago'], ['payment_other', 'Pago (otro)'], ['terms', 'Condiciones'], ['language', 'Idioma'],
  ['deposit', 'Seña recibida'], ['notes', 'Notas'], ['travel', 'Cómo viene'], ['kids', 'Peques'], ['extra_nights', 'Noche extra'], ['code', 'Código de descuento']
];

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var d = JSON.parse(e.postData.contents);
    d.date = new Date();
    var sheet = SpreadsheetApp.openById(SHEET_ID).getSheets()[0];
    if (sheet.getRange(1, 1).getValue() !== 'Fecha') {
      if (sheet.getLastRow() > 0) sheet.insertRowBefore(1);
      sheet.getRange(1, 1, 1, COLUMNS.length).setValues([COLUMNS.map(function (c) { return c[1]; })]);
      sheet.setFrozenRows(1);
      sheet.getRange(1, 1, 1, COLUMNS.length).setFontWeight('bold');
    }
    // Si se agregaron columnas nuevas al final, completa su título
    if (sheet.getRange(1, COLUMNS.length).getValue() !== COLUMNS[COLUMNS.length - 1][1]) {
      sheet.getRange(1, 1, 1, COLUMNS.length).setValues([COLUMNS.map(function (c) { return c[1]; })]).setFontWeight('bold');
    }
    // Si el nido ya está agotado, no se guarda y la web avisa
    var st = getStock(sheet.getParent())[stockKey(d)];
    if (st && st.left < (d.ticket === 'Promo duo' ? 2 : 1)) {
      return ContentService.createTextOutput(JSON.stringify({ ok: false, error: 'soldout' })).setMimeType(ContentService.MimeType.JSON);
    }
    sheet.appendRow(COLUMNS.map(function (c) { return d[c[0]] == null ? '' : d[c[0]]; }));

    // Aviso a la organización
    MailApp.sendEmail({
      to: ORG_EMAIL,
      replyTo: d.email,
      subject: 'Nueva inscripción Acronest 2027 · ' + d.name + ' · ' + d.nest,
      body: COLUMNS.filter(function (c) { return d[c[0]]; })
        .map(function (c) { return c[1] + ': ' + d[c[0]]; }).join('\n')
    });

    // Bienvenida a la persona, con los datos para pagar la seña
    var mail = welcomeEmail(d);
    MailApp.sendEmail({
      to: d.email,
      replyTo: ORG_EMAIL,
      name: 'Acronest',
      subject: mail.subject,
      body: mail.text,
      htmlBody: mail.html
    });

    return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) })).setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

/** Mail de bienvenida (español o inglés) con los datos para pagar la seña. Devuelve {subject, text, html}. */
function welcomeEmail(d) {
  var es = d.language === 'es';
  var BANK = { holder: 'Joaquín Ricardo Castillo Hadler', iban: 'ES45 2100 0365 3202 0022 3160' };
  var ref = 'ACRONEST 2027 · ' + (d.name || '');
  var NESTS_ES = { 'Outdoor nest': 'Nido exterior', '8-person nest': 'Nido de 8', '4-person nest': 'Nido de 4', '2-person nest': 'Nido de 2 · parejas', '2-person twin nest': 'Nido de 2 · dos camas', 'Love nest': 'Love Nest' };
  var NESTS_EN = { 'Outdoor nest': 'Outdoor Nest', '8-person nest': '8-Person Nest', '4-person nest': '4-Person Nest', '2-person nest': '2-Person Nest · Couples', '2-person twin nest': '2-Person Nest · Twin', 'Love nest': 'Love Nest' };
  var nest = (es ? NESTS_ES : NESTS_EN)[d.nest] || d.nest || '';
  // Cama elegida (Nido de 4) y con quién comparte; en habitaciones de 2 o cama de matrimonio, la otra persona también se inscribe
  var double4 = d.nest === '4-person nest' && String(d.bed || '').indexOf('Double') === 0;
  var bedTxt = d.nest === '4-person nest' ? (double4 ? (es ? 'Cama de matrimonio' : 'Double bed') : (es ? 'Cama individual' : 'Single bed')) : '';
  var mate = String(d.share_with || '');
  var kidsTxt = /^Sí/.test(String(d.kids || '')) ? String(d.kids).replace(/^Sí · /, '') : '';
  var extraTxt = String(d.extra_nights || '').trim();
  if (extraTxt) extraTxt = es
    ? extraTxt.replace('Martes 6', 'noche del martes 6').replace('Domingo 11', 'noche del domingo 11')
    : extraTxt.replace('Martes 6', 'Tuesday 6 night').replace('Domingo 11', 'Sunday 11 night');
  var pairNest = double4 || ['2-person nest', '2-person twin nest', 'Love nest'].indexOf(d.nest) > -1;
  var REG = 'https://acronestfest.com/inscripcion.html';
  var pairNote = !pairNest ? '' : es
    ? 'Recuerda: cada persona hace su propia inscripción. Si ' + (mate ? '<b>' + String(mate).replace(/</g, '&lt;') + '</b>' : 'la persona con quien compartes') + ' todavía no se inscribió, pásale este link para que su lugar también quede reservado: <a href="' + REG + '" style="color:#c9791c">' + REG.replace('https://', '') + '</a>'
    : 'Remember: each person registers separately. If ' + (mate ? '<b>' + String(mate).replace(/</g, '&lt;') + '</b>' : 'the person you are sharing with') + ' hasn\'t registered yet, send them this link so their place is reserved too: <a href="' + REG + '" style="color:#c9791c">' + REG.replace('https://', '') + '</a>';
  var price = Number(d.price) || 0;
  var rest = price > 100 ? price - 100 : 0;
  var pay = String(d.payment || '');
  var restText = pay.indexOf('cash') > -1
    ? (es ? 'en efectivo al llegar al evento' : 'in cash when you arrive at the event')
    : pay.indexOf('installments') > -1
      ? (es ? 'en 3 cuotas por transferencia' : 'in 3 instalments by bank transfer')
      : (es ? 'como lo acordemos contigo' : 'as we agree with you');
  var esc = function (s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); };
  var money = function (n) { return es ? n + ' €' : '€' + n; };
  var T = es ? {
    subject: '¡Te damos la bienvenida al Nido! · Acronest 2027',
    title: '¡Bienvenida al Nido!',
    hi: 'Hola ' + esc(d.name) + ',',
    p1: '¡Qué alegría que vengas! Ya eres parte de <b>Acronest 2027</b>, nuestra 4ª edición: cinco días de acro, movimiento, naturaleza y comunidad en el Cortijo Casería del Mercado, en Las Alpujarras (Granada).',
    p2: 'Del <b>7 al 11 de julio de 2027</b> vamos a compartir talleres, jams, masajes, comida rica y noches bajo las estrellas. Lo estamos preparando con muchísimo cariño para que te sientas en casa desde el primer momento.',
    summary: 'Tu inscripción', lNest: 'Nido', lPrice: 'Precio', lBed: 'Cama', lMate: 'Compartes con', lKids: 'Peques', lExtra: 'Noche extra', extraNote: 'a confirmar: te escribimos con la disponibilidad y el precio',
    payTitle: 'Reserva tu plaza con la seña de 100 €',
    payText: 'Tu plaza queda confirmada cuando recibimos la seña. Las plazas son limitadas, así que te recomendamos hacer la transferencia en los próximos días.',
    lHolder: 'Titular', lAmount: 'Importe', lRef: 'Concepto',
    restLine: rest ? 'El resto (' + money(rest) + ') lo pagas ' + restText + '.' : '',
    receipt: 'Cuando hayas pagado, envíanos el comprobante por WhatsApp a Rober o a Coni:',
    howTitle: 'Cómo llegar al Cortijo', howText: 'Te dejamos toda la info para llegar en coche, autobús o avión, y el shuttle desde la estación.', howBtn: 'Ver cómo llegar',
    howHelp: 'Nos dijiste que todavía no sabes cómo vas a venir: tranquilo/a, te escribimos para ayudarte a organizar el viaje.',
    groupTitle: 'Únete a la Comunidad Acronest', groupText: 'En este grupo de WhatsApp compartimos toda la información del evento: cronograma, profes, cómo llegar y novedades.', groupBtn: 'Unirme al grupo',
    polT: 'Política de cancelación', pol: ['<b>Las entradas no son reembolsables.</b> Lo que pagues (seña incluida) no se devuelve si no puedes venir.', '<b>Puedes pasar tu plaza</b> a otra persona hasta el día anterior al evento. Si el precio subió desde que te inscribiste, la persona nueva paga la diferencia.', '<b>Para hacerlo,</b> escríbenos por WhatsApp y te mandamos los pasos.'],
    next: 'Y también puedes seguirnos en Instagram <a href="https://instagram.com/acro.nest" style="color:#c9791c">@acro.nest</a>.',
    bye: '¡Nos vemos en el Cortijo!', sign: 'Un abrazo grande,<br>Coni y Rob'
  } : {
    subject: 'Welcome to the Nest! · Acronest 2027',
    title: 'Welcome to the Nest!',
    hi: 'Hi ' + esc(d.name) + ',',
    p1: 'We are so happy you are coming! You are now part of <b>Acronest 2027</b>, our 4th edition: five days of acro, movement, nature and community at Cortijo Casería del Mercado, in Las Alpujarras (Granada, Spain).',
    p2: 'From <b>7 to 11 July 2027</b> we will share workshops, jams, massage, delicious food and nights under the stars. We are preparing it with lots of love so you feel at home from the very first moment.',
    summary: 'Your registration', lNest: 'Nest', lPrice: 'Price', lBed: 'Bed', lMate: 'Sharing with', lKids: 'Children', lExtra: 'Extra night', extraNote: 'to be confirmed: we will message you about availability and price',
    payTitle: 'Secure your place with the €100 deposit',
    payText: 'Your place is confirmed once we receive the deposit. Places are limited, so we recommend making the transfer in the next few days.',
    lHolder: 'Account holder', lAmount: 'Amount', lRef: 'Reference',
    restLine: rest ? 'You pay the balance (' + money(rest) + ') ' + restText + '.' : '',
    receipt: 'Once you have paid, send us the receipt via WhatsApp to Rober or Coni:',
    howTitle: 'How to get to the Cortijo', howText: 'Here is everything you need to get there by car, bus or plane, plus the shuttle from the bus station.', howBtn: 'See how to get there',
    howHelp: 'You told us you don\'t know yet how you are coming: no worries, we will write to you to help you plan the trip.',
    groupTitle: 'Join the Acronest Community', groupText: 'In this WhatsApp group we share all the event information: schedule, teachers, how to get there and news.', groupBtn: 'Join the group',
    polT: 'Cancellation policy', pol: ['<b>Tickets are non-refundable.</b> What you pay (deposit included) is not returned if you cannot come.', '<b>You can transfer your place</b> to someone else until the day before the event. If the price has gone up since you registered, the new person pays the difference.', '<b>To transfer it,</b> message us on WhatsApp and we will send you the steps.'],
    next: 'You can also follow us on Instagram <a href="https://instagram.com/acro.nest" style="color:#c9791c">@acro.nest</a>.',
    bye: 'See you at the Cortijo!', sign: 'Big hug,<br>Coni &amp; Rob'
  };
  var strip = function (s) { return String(s).replace(/<br>/g, '\n').replace(/<[^>]+>/g, '').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"'); };
  var row = function (k, v, strong) {
    return '<tr><td style="padding:7px 0;color:#8a7f73;font-size:14px">' + k + '</td>'
      + '<td style="padding:7px 0;text-align:right;color:#1a1612;font-size:' + (strong ? '17px;font-weight:700' : '15px') + '">' + v + '</td></tr>';
  };
  var GROUP = 'https://chat.whatsapp.com/FnUOCjzmVDw3oRSO2stZeC';
  var HOW = 'https://acronestfest.com/como-llegar.html';
  var unsure = String(d.travel || '').indexOf('know') > -1;
  var wa = '<a href="https://wa.me/5491123357818" style="color:#c9791c;text-decoration:none">Rober · +54 9 11 2335 7818</a><br>'
    + '<a href="https://wa.me/56998419773" style="color:#c9791c;text-decoration:none">Coni · +56 9 9841 9773</a>';

  var html = ''
    + '<div style="background:#efe7dc;padding:24px 12px;font-family:Helvetica,Arial,sans-serif;color:#1a1612">'
    + '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="max-width:600px;margin:0 auto;background:#fffaf3;border-radius:14px;overflow:hidden">'
    + '<tr><td style="background:#030405;padding:30px 28px;text-align:center">'
    + '<img src="https://acronestfest.com/img/logo.png" width="84" alt="Acronest" style="display:inline-block;border:0;height:auto">'
    + '<div style="color:#eaa137;font-size:13px;letter-spacing:4px;text-transform:uppercase;margin-top:14px">Acronest 2027 · ' + (es ? '4ª edición' : '4th edition') + '</div>'
    + '<div style="color:#f6cf7e;font-family:Georgia,serif;font-style:italic;font-size:30px;margin-top:6px">' + T.title + '</div>'
    + '</td></tr>'
    + '<tr><td style="padding:30px 28px 8px;font-size:16px;line-height:1.6">'
    + '<p style="margin:0 0 14px">' + T.hi + '</p><p style="margin:0 0 14px">' + T.p1 + '</p><p style="margin:0">' + T.p2 + '</p>'
    + '</td></tr>'
    + '<tr><td style="padding:18px 28px 0"><div style="border:1px solid #eadcc8;border-radius:10px;padding:14px 18px">'
    + '<div style="font-size:12px;letter-spacing:2px;text-transform:uppercase;color:#c9791c;margin-bottom:4px">' + T.summary + '</div>'
    + '<table role="presentation" width="100%" cellpadding="0" cellspacing="0">' + row(T.lNest, esc(nest))
    + (bedTxt ? row(T.lBed, bedTxt) : '') + (mate ? row(T.lMate, esc(mate)) : '') + (kidsTxt ? row(T.lKids, esc(kidsTxt)) : '') + (extraTxt ? row(T.lExtra, esc(extraTxt) + '<br><span style="font-size:12px;color:#8a7d70">' + T.extraNote + '</span>') : '') + (price ? row(T.lPrice, money(price)) : '') + '</table>'
    + (pairNote ? '<div style="font-size:14px;line-height:1.5;color:#4a4038;background:#fbf1e2;border-radius:8px;padding:10px 12px;margin-top:10px">' + pairNote + '</div>' : '')
    + '</div></td></tr>'
    + '<tr><td style="padding:18px 28px 0"><div style="background:#1a1612;border-radius:10px;padding:20px 20px 16px;color:#fffaf3">'
    + '<div style="font-family:Georgia,serif;font-size:21px;color:#f6cf7e;margin-bottom:6px">' + T.payTitle + '</div>'
    + '<div style="font-size:14px;line-height:1.5;color:#d9cfc2;margin-bottom:12px">' + T.payText + '</div>'
    + '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#fffaf3;border-radius:8px;padding:6px 14px">'
    + row(T.lHolder, BANK.holder) + row('IBAN', '<span style="font-family:Consolas,Menlo,monospace">' + BANK.iban + '</span>', true)
    + row(T.lAmount, money(100), true) + row(T.lRef, esc(ref)) + '</table>'
    + (T.restLine ? '<div style="font-size:14px;color:#d9cfc2;margin-top:12px">' + T.restLine + '</div>' : '')
    + '</div></td></tr>'
    + '<tr><td style="padding:20px 28px 0;font-size:15px;line-height:1.6">' + T.receipt + '<br>' + wa + '</td></tr>'
    + '<tr><td style="padding:20px 28px 0"><div style="border:1px solid #eadcc8;border-radius:10px;padding:18px 20px;text-align:center">'
    + '<div style="font-family:Georgia,serif;font-size:20px;color:#1a1612;margin-bottom:6px">' + T.howTitle + '</div>'
    + '<div style="font-size:14px;line-height:1.5;color:#4a4038;margin-bottom:14px">' + T.howText + (unsure ? '<br><b>' + T.howHelp + '</b>' : '') + '</div>'
    + '<a href="' + HOW + '" style="display:inline-block;background:#eaa137;color:#07070d;text-decoration:none;font-weight:700;font-size:15px;padding:12px 26px;border-radius:999px">' + T.howBtn + ' →</a>'
    + '</div></td></tr>'
    + '<tr><td style="padding:20px 28px 0"><div style="border:1px solid #bfe3c9;background:#eef8f0;border-radius:10px;padding:18px 20px;text-align:center">'
    + '<div style="font-family:Georgia,serif;font-size:20px;color:#1a1612;margin-bottom:6px">' + T.groupTitle + '</div>'
    + '<div style="font-size:14px;line-height:1.5;color:#4a4038;margin-bottom:14px">' + T.groupText + '</div>'
    + '<a href="' + GROUP + '" style="display:inline-block;background:#25d366;color:#ffffff;text-decoration:none;font-weight:700;font-size:15px;padding:12px 26px;border-radius:999px">' + T.groupBtn + ' →</a>'
    + '</div></td></tr>'
    + '<tr><td style="padding:18px 28px 0"><div style="border:1px solid #eadcc8;border-radius:10px;padding:14px 18px;font-size:14px;line-height:1.55;color:#4a4038">'
    + '<div style="font-size:12px;letter-spacing:2px;text-transform:uppercase;color:#c9791c;margin-bottom:6px">' + T.polT + '</div>'
    + T.pol.map(function (x) { return '<div style="margin:0 0 6px">• ' + x + '</div>'; }).join('') + '</div></td></tr>'
    + '<tr><td style="padding:18px 28px 0;font-size:15px;line-height:1.6;color:#4a4038">' + T.next + '</td></tr>'
    + '<tr><td style="padding:22px 28px 30px;font-size:16px;line-height:1.6">' + T.bye + '<br>'
    + '<span style="font-family:Georgia,serif;font-style:italic;font-size:19px;color:#c9791c">' + T.sign + '</span></td></tr>'
    + '<tr><td style="background:#030405;padding:16px;text-align:center;font-size:12px;color:#8a7f73">'
    + '<a href="https://acronestfest.com" style="color:#eaa137;text-decoration:none">acronestfest.com</a> · acronest.fest@gmail.com</td></tr>'
    + '</table></div>';

  var text = strip(T.hi) + '\n\n' + strip(T.p1) + '\n\n' + strip(T.p2) + '\n\n'
    + T.summary + ': ' + nest + (bedTxt ? ' · ' + bedTxt : '') + (price ? ' · ' + money(price) : '') + '\n'
    + (mate ? T.lMate + ': ' + mate + '\n' : '') + (kidsTxt ? T.lKids + ': ' + kidsTxt + '\n' : '') + (extraTxt ? T.lExtra + ': ' + extraTxt + ' (' + T.extraNote + ')\n' : '') + (pairNote ? strip(pairNote) + '\n' : '') + '\n'
    + T.payTitle + '\n' + T.payText + '\n'
    + T.lHolder + ': ' + BANK.holder + '\nIBAN: ' + BANK.iban + '\n' + T.lAmount + ': ' + money(100) + '\n' + T.lRef + ': ' + ref + '\n'
    + (T.restLine ? T.restLine + '\n' : '') + '\n'
    + T.receipt + '\n• Rober: +54 9 11 2335 7818\n• Coni: +56 9 9841 9773\n\n'
    + T.howTitle + '\n' + T.howText + '\n' + (unsure ? T.howHelp + '\n' : '') + HOW + '\n\n'
    + T.groupTitle + '\n' + T.groupText + '\n' + GROUP + '\n\n'
    + T.polT + '\n' + T.pol.map(function (x) { return '- ' + strip(x); }).join('\n') + '\n\n'
    + strip(T.next) + '\n\n' + T.bye + '\n' + strip(T.sign);

  return { subject: T.subject, text: text, html: html };
}

/* ───────────── Cupos ─────────────
 * Pestaña "Habitaciones": la lista de habitaciones del Cortijo y a qué nido pertenece cada una.
 *   Si cambia una habitación (se agrega, se quita o cambia de nido), se edita ahí y el contador se ajusta solo.
 * Pestaña "Cupos": por cada nido, cuántos lugares hay, cuántos inscriptos y cuántos quedan.
 *   Las filas con "PRUEBA" en el nombre no cuentan.
 * La web pide los cupos con ?action=stock y no deja elegir un nido agotado.
 */
var NEST_ROWS = [ // [nombre en la planilla, código que manda la web]
  ['Nido de 8', '8-person nest'], ['Nido de 4 · cama individual', '4-person nest|single'], ['Nido de 4 · cama de matrimonio', '4-person nest|double'],
  ['Nido de 2 · parejas', '2-person nest'], ['Nido de 2 · dos camas', '2-person twin nest'], ['Love Nest', 'Love nest']
];
// El Nido de 4 se vende por tipo de cama: las de matrimonio siempre las ocupan dos personas que se conocen.
// En la pestaña Habitaciones, "Individuales" y "Matrimonio" dicen cuántos lugares de cada tipo tiene cada habitación de 4.
var ROOMS = [ // [zona, habitación, camas, baño, nido, lugares, lugares en camas individuales, lugares en cama de matrimonio]
  ['Caballos', 'Compartida', '8 camas', 'Compartido', 'Nido de 8', 8, '', ''],
  ['Caballos', 'Privada para 2', '1 cama de matrimonio', 'Privado', 'Love Nest', 2, '', ''],
  ['Caballos', 'Privada para 2', '1 cama de matrimonio', 'Compartido', 'Nido de 2 · parejas', 2, '', ''],
  ['Caballos', 'Privada para 2', '1 cama de matrimonio', 'Compartido', 'Nido de 2 · parejas', 2, '', ''],
  ['Apart. abajo', 'Compartida', '1 cama de matrimonio + 2 individuales', 'Compartido', 'Nido de 4', 4, 2, 2],
  ['Apart. abajo', 'Privada para 2', '1 cama de matrimonio', 'Privado', 'Love Nest', 2, '', ''],
  ['Apart. arriba', 'Compartida', '1 cama de matrimonio + litera', 'Compartido', 'Nido de 4', 4, 2, 2],
  ['Apart. arriba', 'Compartida', '1 cama de matrimonio + 2 individuales', 'Compartido', 'Nido de 4', 4, 2, 2],
  ['Abuelos arriba', 'Compartida', '4 camas individuales', 'Compartido', 'Nido de 4', 4, 4, 0],
  ['Abuelos arriba', 'Privada para 2', '1 cama de matrimonio', 'Compartido', 'Nido de 2 · parejas', 2, '', ''],
  ['Abuelos abajo', 'Compartida', '1 cama de matrimonio + 2 individuales', 'Compartido', 'Nido de 4', 4, 2, 2],
  ['Yoga', 'Privada para 2', '2 camas individuales', 'Compartido', 'Nido de 2 · dos camas', 2, '', ''],
  ['Yoga', 'Privada para 2', '2 camas individuales', 'Compartido', 'Nido de 2 · dos camas', 2, '', ''],
  ['Yoga', 'Privada para 2', '2 camas individuales', 'Compartido', 'Nido de 2 · dos camas', 2, '', ''],
  ['Yoga', 'Privada para 2', '2 camas individuales', 'Compartido', 'Nido de 2 · dos camas', 2, '', ''],
  ['Primos', 'Privada para 2', '2 camas individuales', 'Compartido', 'Nido de 2 · dos camas', 2, '', ''],
  ['Primos', 'Privada para 2', '2 camas individuales', 'Compartido', 'Nido de 2 · dos camas', 2, '', ''],
  ['Primos', 'Privada para 2', '1 cama de matrimonio', 'Privado', 'Love Nest', 2, '', '']
];

/** Código de cupo de una inscripción (el Nido de 4 se cuenta por tipo de cama). */
function stockKey(d) {
  if (d.nest === '4-person nest') return d.nest + (d.bed === 'Single bed' ? '|single' : '|double');
  return d.nest;
}

function doGet(e) {
  var out = { ok: false };
  try {
    if (e && e.parameter && e.parameter.action === 'stock') out = { ok: true, stock: getStock() };
    if (e && e.parameter && e.parameter.action === 'crono') out = getCrono();
    if (e && e.parameter && e.parameter.action === 'wa') out = waEnviados(e.parameter);
  } catch (err) { out = { ok: false, error: String(err) }; }
  // Para la lista de WhatsApp abierta como archivo (Safari y otros no dejan leer JSON desde un archivo local)
  var cb = e && e.parameter && e.parameter.callback;
  if (cb && /^[A-Za-z_$][\w$]{0,40}$/.test(cb)) {
    return ContentService.createTextOutput(cb + '(' + JSON.stringify(out) + ');').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/** Crea las pestañas Habitaciones y Cupos si todavía no existen. */
function setupCupos(ss) {
  ss = ss || SpreadsheetApp.openById(SHEET_ID);
  var main = ss.getSheets()[0].getName().replace(/'/g, "''");
  var ink = '#1b1530', peach = '#eaa137';
  if (!ss.getSheetByName('Habitaciones')) {
    var h = ss.insertSheet('Habitaciones');
    var head = ['Zona', 'Habitación', 'Camas', 'Baño', 'Nido', 'Lugares', 'Individuales', 'Matrimonio', 'Asignada a'];
    h.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground(ink).setFontColor('#ffffff');
    h.getRange(2, 1, ROOMS.length, 8).setValues(ROOMS);
    var tr = 2 + ROOMS.length;
    h.getRange(tr, 1).setValue('Total');
    h.getRange(tr, 6, 1, 3).setFormulas([['=SUM(F2:F' + (tr - 1) + ')', '=SUM(G2:G' + (tr - 1) + ')', '=SUM(H2:H' + (tr - 1) + ')']]);
    h.getRange(tr, 1, 1, head.length).setFontWeight('bold').setBackground('#fbe9cf');
    h.getRange(2, 5, ROOMS.length, 1).setDataValidation(SpreadsheetApp.newDataValidation()
      .requireValueInList(['Nido de 8', 'Nido de 4', 'Nido de 2 · parejas', 'Nido de 2 · dos camas', 'Love Nest'], true).build());
    h.setFrozenRows(1);
    h.setColumnWidths(1, 5, 170); h.setColumnWidth(3, 260); h.setColumnWidths(6, 3, 95); h.setColumnWidth(9, 260);
    h.getRange(1, 1, tr, head.length).setBorder(true, true, true, true, true, true, '#d9d4e8', SpreadsheetApp.BorderStyle.SOLID);
  }
  if (!ss.getSheetByName('Cupos')) {
    var c = ss.insertSheet('Cupos');
    var head2 = ['Nido', 'Código web', 'Habitaciones', 'Lugares', 'Inscriptos', 'Quedan'];
    c.getRange(1, 1, 1, head2.length).setValues([head2]).setFontWeight('bold').setBackground(ink).setFontColor('#ffffff');
    var H = "'" + main + "'!H:H", G = "'" + main + "'!G:G", B = "'" + main + "'!B:B", K = "'" + main + "'!K:K", OK = B + ',"<>*PRUEBA*"';
    var rows = NEST_ROWS.map(function (r, i) {
      var n = i + 2, rooms, cap, sold;
      if (r[1] === '4-person nest|single') {
        rooms = '=COUNTIFS(Habitaciones!E:E,"Nido de 4",Habitaciones!G:G,">0")';
        cap = '=SUMIF(Habitaciones!E:E,"Nido de 4",Habitaciones!G:G)';
        sold = '=COUNTIFS(' + H + ',"4-person nest",' + K + ',"Single bed",' + OK + ')';
      } else if (r[1] === '4-person nest|double') {
        rooms = '=COUNTIFS(Habitaciones!E:E,"Nido de 4",Habitaciones!H:H,">0")';
        cap = '=SUMIF(Habitaciones!E:E,"Nido de 4",Habitaciones!H:H)';
        sold = '=COUNTIFS(' + H + ',"4-person nest",' + K + ',"<>Single bed",' + OK + ')';
      } else {
        rooms = '=COUNTIF(Habitaciones!E:E,A' + n + ')';
        cap = '=SUMIF(Habitaciones!E:E,A' + n + ',Habitaciones!F:F)';
        sold = '=COUNTIFS(' + H + ',B' + n + ',' + OK + ')+COUNTIFS(' + H + ',B' + n + ',' + G + ',"Promo duo",' + OK + ')';
      }
      return [r[0], r[1], rooms, cap, sold, '=MAX(0,D' + n + '-E' + n + ')'];
    });
    c.getRange(2, 1, rows.length, 6).setValues(rows);
    var t = 2 + rows.length;
    c.getRange(t, 1, 1, 6).setValues([['Total', '', '=COUNTA(Habitaciones!A2:A)-1', '=SUM(D2:D' + (t - 1) + ')', '=SUM(E2:E' + (t - 1) + ')', '=SUM(F2:F' + (t - 1) + ')']])
      .setFontWeight('bold').setBackground('#fbe9cf');
    c.getRange(2, 6, rows.length, 1).setFontWeight('bold');
    var q = c.getRange(2, 6, rows.length, 1);
    c.setConditionalFormatRules([
      SpreadsheetApp.newConditionalFormatRule().whenNumberEqualTo(0).setBackground('#f4c7c3').setFontColor('#a50e0e').setRanges([q]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenNumberBetween(1, 2).setBackground('#fce8b2').setRanges([q]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThan(2).setBackground('#d9ead3').setRanges([q]).build()
    ]);
    c.setFrozenRows(1);
    c.setColumnWidth(1, 230); c.setColumnWidth(2, 170); c.setColumnWidths(3, 4, 110);
    c.getRange(1, 1, t, 6).setBorder(true, true, true, true, true, true, '#d9d4e8', SpreadsheetApp.BorderStyle.SOLID);
    c.getRange(t + 2, 1).setValue('Se actualiza solo con cada inscripción. Las filas con "PRUEBA" en el nombre no cuentan. Para cambiar lugares, edita la pestaña Habitaciones.')
      .setFontColor('#777777').setFontStyle('italic');
  }
}

/** Devuelve { código: { left, cap } } para cada nido con cupo. El Nido exterior no tiene límite. */
function getStock(ss) {
  ss = ss || SpreadsheetApp.openById(SHEET_ID);
  setupCupos(ss);
  SpreadsheetApp.flush();
  var c = ss.getSheetByName('Cupos');
  var v = c.getRange(2, 1, Math.max(1, c.getLastRow() - 1), 6).getValues();
  var out = {};
  v.forEach(function (r) { if (r[1]) out[String(r[1])] = { cap: Number(r[3]) || 0, left: Number(r[5]) || 0 }; });
  return out;
}

/* ───────────────────────── Cronograma (app acronestfest.com/cronograma) ─────────────────────────
 * La app pide ?action=crono y muestra lo que haya en las pestañas "Cronograma" y "Avisos".
 * Así la planilla de inscripciones no tiene que estar compartida con nadie.
 * Cronograma: Día | Desde | Hasta | Bloque | Actividad | Actividad (EN) | Detalle | Detalle (EN) | Nivel | Tipo
 *   Nivel: "Inicial – Intermedio" (lila) / "Intermedio – Avanzado" (naranja) / vacío = para todos.
 *   Tipo: comida / noche (o vacío).
 *   Las filas con el mismo día, hora y Bloque se muestran juntas, una al lado de la otra (workshops en paralelo).
 * Avisos: Aviso | Aviso (EN) | Hora  → aparecen arriba de todo en la app mientras estén escritos.
 */
var CRONO_HEAD = ['Día', 'Desde', 'Hasta', 'Bloque', 'Actividad', 'Actividad (EN)', 'Detalle', 'Detalle (EN)', 'Nivel', 'Tipo'];
var NIV_1 = 'Inicial – Intermedio', NIV_2 = 'Intermedio – Avanzado';
function cronoWorkshops(dia, desde, hasta) {
  return [
    [dia, desde, hasta, 'Workshops', 'Workshop', 'Workshop', '', '', NIV_1, ''],
    [dia, desde, hasta, 'Workshops', 'Workshop', 'Workshop', '', '', NIV_2, '']
  ];
}
// Mañana igual todos los días (jueves a domingo): desayuno, práctica, demo, workshops, jam y almuerzo.
function cronoManana(dia, prac, pracEn) {
  return [].concat(
    [[dia, '08:00', '09:30', '', 'Desayuno', 'Breakfast', '', '', '', 'comida'],
     [dia, '09:30', '10:30', '', prac, pracEn, '', '', '', ''],
     [dia, '10:30', '10:45', '', 'Demo', 'Demo', 'Presentación de los workshops', 'Workshop presentations', '', '']],
    cronoWorkshops(dia, '10:45', '12:45'),
    [[dia, '12:45', '13:30', '', 'Jam', 'Jam', '', '', '', ''],
     [dia, '13:30', '16:30', '', 'Almuerzo', 'Lunch', '', '', '', 'comida']]
  );
}
var CRONO_BASE = [].concat(
  [['Miércoles', '14:00', '16:30', '', 'Llegada y registro', 'Registration', 'Check-in en el Cortijo', 'Check-in at the Cortijo', '', ''],
   ['Miércoles', '16:30', '18:00', '', 'Círculo de apertura', 'Open circle', 'Búsqueda del tesoro', 'Treasure hunt', '', ''],
   ['Miércoles', '18:00', '20:00', '', 'Warm up, dinámicas y juegos', 'Warm-up, games & dynamics', 'Un poco de todo', 'A mix of everything', '', ''],
   ['Miércoles', '20:00', '21:30', '', 'Cena', 'Dinner', '', '', '', 'comida'],
   ['Miércoles', '21:30', '', '', 'Super jam', 'Super jam', '', '', '', 'noche']],
  cronoManana('Jueves', 'Yoga', 'Yoga'),
  [['Jueves', '16:30', '18:00', '', 'Acrobacia', 'Acrobatics', '', '', '', '']],
  cronoWorkshops('Jueves', '18:00', '20:00'),
  [['Jueves', '20:00', '21:30', '', 'Cena', 'Dinner', '', '', '', 'comida'],
   ['Jueves', '21:30', '', '', 'Museo night', 'Museum night', '', '', '', 'noche']],
  cronoManana('Viernes', 'Handstand', 'Handstand'),
  [['Viernes', '16:30', '18:00', '', 'Pool party', 'Pool party', '', '', '', ''],
   ['Viernes', '18:00', '20:00', '', 'Jam con coach', 'Coached jam', '', '', '', ''],
   ['Viernes', '20:00', '21:30', '', 'Cena', 'Dinner', '', '', '', 'comida'],
   ['Viernes', '21:30', '', '', 'Lunar night', 'Lunar night', '', '', '', 'noche']],
  cronoManana('Sábado', 'Yoga', 'Yoga'),
  [['Sábado', '16:30', '18:00', '', 'Acrobacia', 'Acrobatics', '', '', '', '']],
  cronoWorkshops('Sábado', '18:00', '20:00'),
  [['Sábado', '20:00', '21:30', '', 'Cena', 'Dinner', '', '', '', 'comida'],
   ['Sábado', '21:30', '', '', 'Varieté y fiesta', 'Variety show & party', '', '', '', 'noche']],
  cronoManana('Domingo', 'Libre', 'Free time'),
  [['Domingo', '16:30', '17:00', '', 'Despedida', 'Farewell', 'Pueden quedarse en el Cortijo hasta las 17 h. ¡Nos vemos en la próxima!', 'You can stay at the Cortijo until 5 pm. See you next time!', '', '']]
);

/** Arma las pestañas Cronograma y Avisos. Si Cronograma no existe o está vacía, la completa con el cronograma base. */
function setupCrono(ss) {
  ss = ss || SpreadsheetApp.openById(SHEET_ID);
  var ink = '#1b1530', n = CRONO_HEAD.length;
  var vieja = ss.getSheetByName('Cronogroma'); // la grilla original pegada a mano queda como referencia
  if (vieja && !ss.getSheetByName('Cronograma 2026')) vieja.setName('Cronograma 2026');
  var s = ss.getSheetByName('Cronograma') || ss.insertSheet('Cronograma');
  if (s.getLastRow() <= 1) {
    s.clear(); s.clearConditionalFormatRules();
    s.getRange(1, 1, 400, n).clearDataValidations().setNumberFormat('@');
    s.getRange(1, 1, 1, n).setValues([CRONO_HEAD]).setFontWeight('bold').setBackground(ink).setFontColor('#ffffff');
    s.getRange(2, 1, CRONO_BASE.length, n).setValues(CRONO_BASE);
    s.getRange(2, 1, 399, 1).setDataValidation(SpreadsheetApp.newDataValidation()
      .requireValueInList(['Miércoles', 'Jueves', 'Viernes', 'Sábado', 'Domingo'], true).build());
    s.getRange(2, 9, 399, 1).setDataValidation(SpreadsheetApp.newDataValidation()
      .requireValueInList([NIV_1, NIV_2], true).setAllowInvalid(false).build());
    s.getRange(2, 10, 399, 1).setDataValidation(SpreadsheetApp.newDataValidation()
      .requireValueInList(['comida', 'noche'], true).setAllowInvalid(false).build());
    s.setFrozenRows(1);
    s.setColumnWidth(1, 95); s.setColumnWidths(2, 2, 65); s.setColumnWidth(4, 95);
    s.setColumnWidths(5, 2, 190); s.setColumnWidths(7, 2, 240); s.setColumnWidth(9, 170); s.setColumnWidth(10, 80);
    var r = s.getRange(2, 1, 399, n);
    s.setConditionalFormatRules([
      SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$I2="' + NIV_1 + '"').setBackground('#e3dcfb').setRanges([r]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$I2="' + NIV_2 + '"').setBackground('#fbe3bf').setRanges([r]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$J2="comida"').setBackground('#eeeeee').setRanges([r]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$J2="noche"').setBackground('#d6d9f5').setRanges([r]).build()
    ]);
    // líneas entre días
    var dias = s.getRange(2, 1, CRONO_BASE.length, 1).getValues();
    for (var i = 1; i < dias.length; i++) if (dias[i][0] !== dias[i - 1][0])
      s.getRange(i + 2, 1, 1, n).setBorder(true, null, null, null, null, null, ink, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
    s.getRange(1, 12).setValue('Colores: lila = Inicial – Intermedio · naranja = Intermedio – Avanzado · gris = comida · azul = noche. Los workshops con el mismo día, hora y Bloque salen uno al lado del otro en la app.')
      .setFontColor('#777777').setFontStyle('italic');
  }
  if (!ss.getSheetByName('Avisos')) {
    var a = ss.insertSheet('Avisos');
    a.getRange(1, 1, 1, 3).setValues([['Aviso', 'Aviso (EN)', 'Hora']]).setFontWeight('bold').setBackground(ink).setFontColor('#ffffff');
    a.setFrozenRows(1); a.setColumnWidths(1, 2, 380); a.setColumnWidth(3, 90);
    a.getRange(1, 5).setValue('Lo que escribas acá aparece arriba de todo en la app del cronograma. Bórralo cuando ya no haga falta.')
      .setFontColor('#777777').setFontStyle('italic');
  }
}

/** Devuelve { ok, filas, avisos } para la app del cronograma. */
function getCrono(ss) {
  ss = ss || SpreadsheetApp.openById(SHEET_ID);
  var c = ss.getSheetByName('Cronograma'), a = ss.getSheetByName('Avisos');
  var filas = c && c.getLastRow() > 1 ? c.getRange(2, 1, c.getLastRow() - 1, CRONO_HEAD.length).getDisplayValues() : [];
  var avisos = a && a.getLastRow() > 1 ? a.getRange(2, 1, a.getLastRow() - 1, 3).getDisplayValues() : [];
  return {
    ok: true,
    filas: filas.filter(function (f) { return f[0] && f[1]; }),
    avisos: avisos.filter(function (f) { return String(f[0]).trim() || String(f[1]).trim(); })
  };
}

/* ---------- Invitaciones por WhatsApp: quién ya recibió el mensaje ----------
 * Los archivos de Rober y de Coni marcan aquí cada envío, así los dos ven lo mismo.
 * Solo se guarda el número de la persona en la lista (1 a 86), sin nombres ni teléfonos.
 * ?action=wa                 → lista de números ya enviados
 * ?action=wa&n=12&quien=Coni → marca el 12 como enviado
 * ?action=wa&n=12&off=1      → lo desmarca
 */
function waClave_() { return PropertiesService.getScriptProperties().getProperty('WA_KEY') || ''; }

function waEnviados(p) {
  var clave = waClave_();
  if (clave && p.key !== clave) return { ok: false, error: 'clave' }; // con clave: solo quien tiene el link
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var s = ss.getSheetByName('WhatsApp enviados');
  if (!s) {
    s = ss.insertSheet('WhatsApp enviados');
    s.getRange(1, 1, 1, 3).setValues([['N°', 'Quién', 'Cuándo']]).setFontWeight('bold');
    s.setFrozenRows(1);
  }
  var n = parseInt(p.n, 10);
  if (n > 0 && n < 1000) {
    var lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      var last = s.getLastRow();
      var nums = last > 1 ? s.getRange(2, 1, last - 1, 1).getValues().map(function (r) { return Number(r[0]); }) : [];
      var i = nums.indexOf(n);
      if (p.off) { if (i > -1) s.deleteRow(i + 2); }
      else if (i < 0) s.appendRow([n, String(p.quien || '').slice(0, 20), new Date()]);
    } finally { lock.releaseLock(); }
  }
  var fin = s.getLastRow();
  var lista = fin > 1 ? s.getRange(2, 1, fin - 1, 2).getValues() : [];
  var enviados = {};
  lista.forEach(function (r) { if (r[0]) enviados[Number(r[0])] = String(r[1] || ''); });
  var out = { ok: true, enviados: enviados };
  if (p.lista && clave) out.personas = waPersonas_(ss);
  return out;
}

/** La lista de personas a invitar: pestaña "WhatsApp lista" (N° fijo por persona). Solo se entrega con la clave. */
function waPersonas_(ss) {
  var s = ss.getSheetByName('WhatsApp lista');
  if (!s || s.getLastRow() < 2) return [];
  return s.getRange(2, 1, s.getLastRow() - 1, 8).getDisplayValues()
    .filter(function (r) { return r[0] && r[2]; })
    .map(function (r) {
      return { n: Number(r[0]), nombre: r[1], full: r[2], tel: String(r[3]).replace(/\D/g, ''), lang: r[4] === 'EN' ? 'EN' : 'ES', pais: r[5], ed: r[6], email: r[7] };
    });
}
