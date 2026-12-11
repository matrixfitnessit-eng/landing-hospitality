module.exports = async function handler(req, res) {
  res.setHeader('Cache-Control', 'no-store');
  const reply = (status, message, ok = false) => res.status(status).json({ok, message});
  if (req.method !== 'POST') { res.setHeader('Allow', 'POST'); return reply(405, 'Metodo non consentito.'); }
  if (!/^application\/json(?:;|$)/i.test(req.headers['content-type'] || '')) return reply(415, 'Formato non valido.');
  const url = process.env.GOOGLE_SCRIPT_URL;
  const secret = process.env.GOOGLE_SCRIPT_SECRET;
  if (!/^https:\/\/script\.google\.com\/macros\/s\/[\w-]+\/exec$/.test(url || '') || !secret) return reply(503, 'Modulo non ancora configurato. Contattaci ai recapiti in fondo alla pagina.');
  try {
    const body = typeof req.body === 'string' ? JSON.parse(req.body) : req.body;
    if (!body || Array.isArray(body) || typeof body !== 'object' || Buffer.byteLength(JSON.stringify(body)) > 16000) return reply(400, 'Richiesta non valida.');
    const fields = ['full_name','organization','phone','email','postal_code','message','contact_consent','newsletter_consent','request_id','website'];
    if (Object.keys(body).some(k => !fields.includes(k) || typeof body[k] !== 'string')) return reply(400, 'Campi non validi.');
    const params = new URLSearchParams(body);
    params.set('server_secret', secret);
    const upstream = await fetch(url, {method:'POST', body:params, signal:AbortSignal.timeout(20000), redirect:'follow'});
    if (!upstream.ok) throw new Error('UPSTREAM');
    const data = await upstream.json();
    if (data.ok === true) return reply(200, 'Grazie! La tua richiesta è stata ricevuta.', true);
    if (data.code === 'validation') return reply(400, 'Controlla i campi obbligatori, l’email e il consenso al ricontatto.');
    throw new Error('UNCONFIRMED');
  } catch {
    return reply(502, 'Non possiamo confermare il salvataggio. Riprova senza modificare i campi; se il problema persiste, contattaci ai recapiti in fondo alla pagina.');
  }
};
