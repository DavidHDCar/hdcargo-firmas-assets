/* HD Cargo Logistics - Outlook Event-Based Signature Add-in (OnNewMessageCompose)
 * Inserta automaticamente la firma corporativa HD Cargo debajo de CADA correo nuevo y CADA respuesta.
 * Lee la temporada activa automaticamente desde temporadas.json (o fallback integrado).
 */
(function () {
  'use strict';

  var ASSETS_BASE = 'https://davidhdcar.github.io/hdcargo-firmas-assets';
  var TEMPORADAS_URL = ASSETS_BASE + '/temporadas.json';
  // Entra ID Nested App Authentication (NAA) - inquilino unico (User.Read)
  var ENTRA_CLIENT_ID = 'c3d45e31-5c48-4952-ade6-bb0e97e85566';
  var ENTRA_TENANT_ID = 'eee4ddfb-6f7f-4d3c-ab0a-bd27600109e1';
  var PROFILE_TTL_MS = 24 * 60 * 60 * 1000;

  var EMPRESA_DEFAULT = {
    nombre: 'HD Cargo Logistics',
    web: 'www.hdcargo.mx',
    webUrl: 'https://www.hdcargo.mx',
    logoOscuroUrl: ASSETS_BASE + '/logo-hd-cargo-blanco.png',
    watermarkOscuroUrl: ASSETS_BASE + '/watermark-hd-avion.png'
  };

  var TEMPORADAS_DEFAULT = [
    { id: 'fin_de_ano',    etiqueta: 'Año Nuevo',     estilo: 'gala',         desde: '12-27', hasta: '01-06', darkBg: '#071A2F', luces: ['#FBBF24','#E2E8F0','#38BDF8','#D97706'], badge: 'AÑO NUEVO',         titulo: 'PRÓSPERO AÑO NUEVO', mensaje: 'Les deseamos un 2027 lleno de éxito y grandes proyectos.', bgUrl: ASSETS_BASE + '/bg-ano-nuevo-minimal.png' },
    { id: 'navidad',       etiqueta: 'Navidad',       estilo: 'luces',        desde: '12-01', hasta: '12-26', darkBg: '#0A3458', luces: ['#EF4444','#FBBF24','#FFFFFF','#3B82F6'], badge: 'FELICES FIESTAS',   titulo: 'FELIZ NAVIDAD',      mensaje: 'Les deseamos paz, salud y prosperidad en esta temporada.', bgUrl: ASSETS_BASE + '/bg-navidad-minimal.png' },
    { id: 'san_valentin',  etiqueta: 'San Valentín',  estilo: 'valentin',     desde: '02-01', hasta: '02-14', darkBg: '#0A3458', luces: ['#D61F26','#F87171','#FBBF24','#FFFFFF'], badge: 'FEBRERO',           titulo: 'SAN VALENTÍN',       mensaje: 'Gracias por su confianza y colaboración continua.', bgUrl: ASSETS_BASE + '/bg-san-valentin-minimal.png' },
    { id: 'independencia', etiqueta: 'Mes Patrio',    estilo: 'bandera',      desde: '09-01', hasta: '09-16', darkBg: '#0A3458', luces: ['#D61F26','#FFFFFF','#FBBF24','#0A3458'], badge: 'SEPTIEMBRE · MX',   titulo: '¡VIVA MÉXICO!',      mensaje: 'Celebrando con orgullo nuestras raíces en el Mes Patrio.', bgUrl: ASSETS_BASE + '/bg-independencia-minimal.png' },
    { id: 'dia_muertos',   etiqueta: 'Día de Muertos',estilo: 'papel_picado', desde: '10-28', hasta: '11-02', darkBg: '#0A3458', luces: ['#D61F26','#D97706','#1D4ED8','#991B1B'], badge: 'TRADICIÓN MX',      titulo: 'DÍA DE MUERTOS',     mensaje: 'Honrando con orgullo nuestras tradiciones mexicanas.', bgUrl: ASSETS_BASE + '/bg-dia-muertos-minimal.png' },
    { id: 'ninguna',       etiqueta: 'Estándar',      estilo: 'brand',        desde: '',      hasta: '',      darkBg: '#0A3458', luces: ['#0A3458','#D61F26','#EF4444','#FCA5A5'], badge: 'CARGO · LOGISTICS', titulo: '',                   mensaje: '', bgUrl: ASSETS_BASE + '/bg-ninguna.png' }
  ];

  function esc(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function resolveTemporada(lista, fecha) {
    var d = fecha || new Date();
    var mmdd = (d.getMonth() + 1) * 100 + d.getDate();
    for (var i = 0; i < lista.length; i++) {
      var t = lista[i];
      if (!t.desde || !t.hasta) continue;
      var ini = parseInt(String(t.desde).replace('-', ''), 10);
      var fin = parseInt(String(t.hasta).replace('-', ''), 10);
      if (ini <= fin) {
        if (mmdd >= ini && mmdd <= fin) return t;
      } else {
        if (mmdd >= ini || mmdd <= fin) return t;
      }
    }
    for (var j = 0; j < lista.length; j++) {
      if (lista[j].id === 'ninguna') return lista[j];
    }
    return lista[0];
  }

  function safeHex(c, fallback) {
    return /^#[0-9A-Fa-f]{6}$/.test(String(c || '')) ? String(c) : fallback;
  }

  function safeHttpUrl(u, fallback) {
    var s = String(u || '').trim();
    return /^https?:\/\//i.test(s) ? s : fallback;
  }

  function buildStrip(t) {
    var F = "'Segoe UI',Calibri,Arial,sans-serif";
    var tit = esc(t.titulo || '');
    var msg = esc(t.mensaje || '');
    var defLuces = ['#0A3458', '#D61F26', '#EF4444', '#FCA5A5'];
    var rawLuces = (t.luces && t.luces.length >= 4) ? t.luces : defLuces;
    var luces = [
      safeHex(rawLuces[0], defLuces[0]),
      safeHex(rawLuces[1], defLuces[1]),
      safeHex(rawLuces[2], defLuces[2]),
      safeHex(rawLuces[3], defLuces[3])
    ];

    if (!t.titulo && !t.mensaje) {
      return '<tr><td><table cellpadding="0" cellspacing="0" width="100%"><tr>' +
        '<td width="64%" height="4" bgcolor="#0A3458" style="font-size:1px;line-height:4px">&nbsp;</td>' +
        '<td width="18%" height="4" bgcolor="#D61F26" style="font-size:1px;line-height:4px">&nbsp;</td>' +
        '<td width="10%" height="4" bgcolor="#EF4444" style="font-size:1px;line-height:4px">&nbsp;</td>' +
        '<td width="8%" height="4" bgcolor="#FCA5A5" style="font-size:1px;line-height:4px">&nbsp;</td>' +
        '</tr></table></td></tr>';
    }
    if (t.estilo === 'luces') {
      var bulbs = '';
      for (var i = 0; i < 7; i++) bulbs += '<td align="center" style="color:' + luces[i % 4] + '">&#9679;</td>';
      return '<tr><td bgcolor="#5C1116" style="background-color:#5C1116;border-top:2px solid #D97706;border-bottom:2px solid #D97706;padding:4px 14px 8px">' +
        '<table cellpadding="0" cellspacing="0" width="100%" style="border-top:1px dashed #94A3B8;font-size:11px;line-height:11px"><tr>' + bulbs + '</tr></table>' +
        '<div style="font-family:' + F + ';font-size:11.5px;color:#F8FAFC;margin-top:4px;text-align:center"><strong style="color:#FDE68A;letter-spacing:1.4px">' + tit + '</strong> &middot; ' + msg + '</div></td></tr>';
    }
    if (t.estilo === 'papel_picado') {
      var b = '';
      for (var k = 0; k < 6; k++) b += '<td align="center" bgcolor="' + luces[k % 4] + '" style="border-radius:0 0 5px 5px">&#10070;</td>';
      return '<tr><td bgcolor="#071E33" style="background-color:#071E33;border-top:2px solid #D97706;padding:0 10px 8px">' +
        '<table cellpadding="0" cellspacing="3" width="100%" style="color:#fff;font-size:8px;line-height:13px"><tr>' + b + '</tr></table>' +
        '<div style="font-family:Georgia,serif;font-size:11.5px;color:#F8FAFC;margin-top:4px;text-align:center"><strong style="color:#FDE68A;letter-spacing:1.4px">&#10047; ' + tit + ' &#10047;</strong> &nbsp; ' + msg + '</div></td></tr>';
    }
    if (t.estilo === 'bandera') {
      return '<tr><td bgcolor="#5C1116" style="background-color:#5C1116;border-top:2px solid #D97706;border-bottom:2px solid #D97706;padding:8px 14px;text-align:center;font-family:' + F + ';font-size:11.5px;color:#F8FAFC"><span style="color:#FDE68A">&#10022;</span> <strong style="font-family:Georgia,serif;color:#FDE68A;letter-spacing:1.6px">' + tit + '</strong> <span style="color:#FDE68A">&#10022;</span> &nbsp;&middot;&nbsp; ' + msg + '</td></tr>';
    }
    if (t.estilo === 'gala') {
      return '<tr><td bgcolor="#051324" style="background-color:#051324;border-top:2px solid #D97706;border-bottom:2px solid #D97706;padding:8px 14px;text-align:center;font-family:' + F + ';font-size:11.5px;color:#E2E8F0"><span style="color:#FDE68A">&#10022;</span> <strong style="font-family:Georgia,serif;color:#FDE68A;letter-spacing:1.8px">' + tit + '</strong> <span style="color:#FDE68A">&#10022;</span> &nbsp;&middot;&nbsp; ' + msg + '</td></tr>';
    }
    if (t.estilo === 'valentin') {
      return '<tr><td bgcolor="#5C1116" style="background-color:#5C1116;border-top:2px solid #D97706;border-bottom:2px solid #D97706;padding:8px 14px;text-align:center;font-family:' + F + ';font-size:11.5px;color:#F8FAFC"><span style="color:#F87171">&#9829;</span> <strong style="font-family:Georgia,serif;color:#FDE68A;letter-spacing:1.6px">' + tit + '</strong> <span style="color:#F87171">&#9829;</span> &nbsp;&middot;&nbsp; ' + msg + '</td></tr>';
    }
    return '<tr><td bgcolor="#071E33" style="background-color:#071E33;border-top:2px solid #D97706;padding:7px 12px;text-align:center;font-family:' + F + ';font-size:11.5px;color:#F8FAFC"><strong style="color:#FDE68A;letter-spacing:1.2px">' + tit + '</strong> &middot; ' + msg + '</td></tr>';
  }

  function isClassicOutlookWindows() {
    try {
      if (typeof document === 'undefined') return true;
      var mb = Office.context && Office.context.mailbox;
      var host = (mb && mb.diagnostics && mb.diagnostics.hostName) || '';
      var plat = (Office.context && Office.context.diagnostics && Office.context.diagnostics.platform)
        || (Office.context && Office.context.platform)
        || '';
      return host === 'Outlook' && String(plat) !== 'Mac';
    } catch (e) {
      return false;
    }
  }

  function buildSignatureHtml(profile, empresa, tema) {
    var F = "'Segoe UI',Calibri,Arial,sans-serif";
    var emp = empresa || EMPRESA_DEFAULT;
    var t = tema || resolveTemporada(TEMPORADAS_DEFAULT);
    var bgPng = t.bgUrl || (ASSETS_BASE + '/bg-' + t.id + '.png');

    var badgeCss = t.estilo === 'gala'
      ? 'background-color:#0F2942;border:1px solid #F59E0B;color:#FDE68A'
      : t.estilo === 'papel_picado'
        ? 'background-color:#7F1D1D;border:1px solid #F59E0B;color:#FDE68A'
        : 'background-color:#7F1D1D;border:1px solid #FCA5A5;color:#FFFFFF';
    var boxBg = t.estilo === 'gala' ? '#102C4D' : '#13436E';
    var boxBd = t.estilo === 'gala' ? '#2B5380' : '#2E6291';

    var icT = '<img src="' + ASSETS_BASE + '/ic-t.png" alt="" width="13" style="display:block;border:0">';
    var icM = '<img src="' + ASSETS_BASE + '/ic-m.png" alt="" width="13" style="display:block;border:0">';
    var icW = '<img src="' + ASSETS_BASE + '/ic-w.png" alt="" width="13" style="display:block;border:0">';
    var wmTd = '<td width="88" align="right" valign="middle" style="padding-left:10px"><img src="' + esc(emp.watermarkOscuroUrl) + '" alt="" height="76" style="height:76px;width:auto;display:block;border:0"></td>';

    var nom = esc(profile.nombre || '');
    var cargo = esc(profile.cargo || '');
    var tel = esc(profile.telefono || '');
    var mail = esc(profile.correo || '');
    var empNom = esc(emp.nombre);

    var cargoLine = cargo
      ? '<strong style="color:#FDE68A">' + cargo + '</strong> &nbsp;|&nbsp; ' + empNom
      : empNom;
    var telRow = tel
      ? '<tr><td style="padding-right:7px">' + icT + '</td><td><a href="tel:' + tel + '" style="color:#F8FAFC;text-decoration:none;white-space:nowrap">' + tel + '</a></td></tr>'
      : '';

    var darkBg = safeHex(t.darkBg, '#0A3458');
    var webUrlSafe = safeHttpUrl(emp.webUrl, EMPRESA_DEFAULT.webUrl);

    if (isClassicOutlookWindows()) {
      var classicTopRow = (t.id && t.id !== 'ninguna')
        ? '<tr><td bgcolor="' + darkBg + '" align="center" style="background-color:' + darkBg + ';padding:0;line-height:0;font-size:0"><img src="' + ASSETS_BASE + '/top-' + esc(t.id) + '.png?v=2" alt="" height="48" style="display:block;width:100%;height:48px;border:0"></td></tr>'
        : '';
      return '<br><table cellpadding="0" cellspacing="0" width="100%" align="center" style="border-collapse:collapse;font-family:' + F + ';width:100%;margin:0 auto;border-radius:10px;overflow:hidden;border:1px solid #0A3458">' +
        classicTopRow +
        '<tr><td bgcolor="' + darkBg + '" style="background-color:' + darkBg + ';padding:' + (classicTopRow ? '4px 16px 14px 16px' : '14px 16px') + '">' +
          '<table cellpadding="0" cellspacing="0" width="100%" style="border-collapse:collapse;width:100%"><tr>' +
            '<td width="132" valign="middle" style="width:132px;padding:4px 12px 4px 0">' +
              '<table cellpadding="0" cellspacing="0" width="100%"><tr>' +
                '<td align="center" valign="middle"><img src="' + esc(emp.logoOscuroUrl) + '" alt="' + empNom + '" height="58" style="height:58px;width:auto;display:block;border:0;margin:0 auto;color:#FFFFFF;font-size:11px;font-weight:700"></td>' +
                '<td width="10" valign="middle" style="padding-left:10px"><table cellpadding="0" cellspacing="0" height="78"><tr><td width="3" bgcolor="#D61F26">&nbsp;</td><td width="2">&nbsp;</td><td width="2" bgcolor="#EF4444">&nbsp;</td><td width="2">&nbsp;</td><td width="1" bgcolor="#FCA5A5">&nbsp;</td></tr></table></td>' +
              '</tr></table>' +
            '</td>' +
            '<td valign="middle" style="width:100%">' +
              '<table cellpadding="0" cellspacing="0" width="100%" style="width:100%"><tr><td align="left" valign="middle"><div style="font-size:16px;font-weight:700;color:#FFFFFF;line-height:20px">' + nom + '</div></td><td align="right" valign="top" style="padding-left:8px;white-space:nowrap"><span style="display:inline-block;' + badgeCss + ';font-size:8.5px;font-weight:700;letter-spacing:1px;padding:2px 6px;border-radius:3px;white-space:nowrap">' + esc(t.badge || '') + '</span></td></tr></table>' +
              '<div style="font-size:12px;color:#CBD5E1;margin-top:2px">' + cargoLine + '</div>' +
              '<table cellpadding="0" cellspacing="0" width="100%" bgcolor="' + boxBg + '" style="width:100%;margin-top:8px;background-color:' + boxBg + ';border:1px solid ' + boxBd + ';border-radius:6px"><tr><td style="padding:7px 10px"><table cellpadding="0" cellspacing="0" style="font-size:12px;line-height:19px;color:#F8FAFC">' + telRow + '<tr><td style="padding-right:7px">' + icM + '</td><td><a href="mailto:' + mail + '" style="color:#F8FAFC;text-decoration:none;word-break:break-all">' + mail + '</a></td></tr><tr><td style="padding-right:7px">' + icW + '</td><td><a href="' + esc(webUrlSafe) + '" style="color:#FDE68A;text-decoration:none;font-weight:600">' + esc(emp.web) + '</a></td></tr></table></td>' + wmTd + '</tr></table>' +
            '</td>' +
          '</tr></table>' +
        '</td></tr>' + buildStrip(t) + '</table>';
    }

    var msoTopRow = (t.id && t.id !== 'ninguna')
      ? '<!--[if mso]><tr><td bgcolor="' + darkBg + '" style="padding:0;line-height:0;font-size:0"><img src="' + ASSETS_BASE + '/top-' + esc(t.id) + '.png" alt="" width="100%" style="display:block;width:100%;height:auto;border:0"></td></tr><![endif]-->'
      : '';

    return '<br><table cellpadding="0" cellspacing="0" width="100%" align="center" style="border-collapse:collapse;font-family:' + F + ';width:100%;margin:0 auto;border-radius:10px;overflow:hidden;border:1px solid #0A3458">' +
      msoTopRow +
      '<tr><td bgcolor="' + darkBg + '" background="' + esc(bgPng) + '" style="background-color:' + darkBg + ';background-image:url(' + esc(bgPng) + ');background-size:cover;background-position:center top;background-repeat:no-repeat;padding:14px 16px">' +
        '<!--[if mso]><table cellpadding="0" cellspacing="0" width="100%"><tr><td width="132" valign="middle"><![endif]-->' +
        '<div style="display:inline-block;vertical-align:middle;width:130px;padding:4px 10px 8px 0">' +
          '<table cellpadding="0" cellspacing="0" width="100%"><tr>' +
            '<td align="center" valign="middle"><img src="' + esc(emp.logoOscuroUrl) + '" alt="' + empNom + '" height="58" style="height:58px;width:auto;display:block;border:0;margin:0 auto;color:#FFFFFF;font-size:11px;font-weight:700"></td>' +
            '<td width="10" valign="middle" style="padding-left:10px"><table cellpadding="0" cellspacing="0" height="78"><tr><td width="3" bgcolor="#D61F26">&nbsp;</td><td width="2">&nbsp;</td><td width="2" bgcolor="#EF4444">&nbsp;</td><td width="2">&nbsp;</td><td width="1" bgcolor="#FCA5A5">&nbsp;</td></tr></table></td>' +
          '</tr></table>' +
        '</div>' +
        '<!--[if mso]></td><td valign="middle"><![endif]-->' +
        '<div style="display:inline-block;vertical-align:middle;width:78%;min-width:250px;max-width:100%">' +
          '<table cellpadding="0" cellspacing="0" width="100%"><tr><td><div style="font-size:16px;font-weight:700;color:#FFFFFF;line-height:20px">' + nom + '</div></td><td align="right" valign="top" style="padding-left:6px"><span style="display:inline-block;' + badgeCss + ';font-size:8.5px;font-weight:700;letter-spacing:1px;padding:2px 6px;border-radius:3px;white-space:nowrap">' + esc(t.badge || '') + '</span></td></tr></table>' +
          '<div style="font-size:12px;color:#CBD5E1;margin-top:2px">' + cargoLine + '</div>' +
          '<table cellpadding="0" cellspacing="0" width="100%" bgcolor="' + boxBg + '" style="margin-top:8px;background-color:' + boxBg + ';border:1px solid ' + boxBd + ';border-radius:6px"><tr><td style="padding:7px 10px"><table cellpadding="0" cellspacing="0" style="font-size:12px;line-height:19px;color:#F8FAFC">' + telRow + '<tr><td style="padding-right:7px">' + icM + '</td><td><a href="mailto:' + mail + '" style="color:#F8FAFC;text-decoration:none;word-break:break-all">' + mail + '</a></td></tr><tr><td style="padding-right:7px">' + icW + '</td><td><a href="' + esc(webUrlSafe) + '" style="color:#FDE68A;text-decoration:none;font-weight:600">' + esc(emp.web) + '</a></td></tr></table></td>' + wmTd + '</tr></table>' +
        '</div>' +
        '<!--[if mso]></td></tr></table><![endif]-->' +
      '</td></tr>' + buildStrip(t) + '</table>';
  }

  function getStoredProfile() {
    var user = (Office.context && Office.context.mailbox && Office.context.mailbox.userProfile) || {};
    var rs = Office.context && Office.context.roamingSettings;
    var saved = (rs && rs.get('hdFirmaProfile')) || {};
    return {
      nombre: saved.nombre || user.displayName || '',
      cargo: saved.cargo || '',
      telefono: saved.telefono || '',
      correo: saved.correo || user.emailAddress || '',
      syncedAt: saved.syncedAt || 0
    };
  }

  function fetchConfigAsync(callback) {
    if (typeof fetch !== 'function') {
      callback(EMPRESA_DEFAULT, TEMPORADAS_DEFAULT);
      return;
    }
    var done = false;
    var timer = setTimeout(function () {
      if (!done) { done = true; callback(EMPRESA_DEFAULT, TEMPORADAS_DEFAULT); }
    }, 2500);
    fetch(TEMPORADAS_URL, { cache: 'no-cache' })
      .then(function (r) { return r.ok ? r.json() : null; })
      .then(function (cfg) {
        if (done) return;
        done = true;
        clearTimeout(timer);
        if (cfg && cfg.temporadas && cfg.temporadas.length) {
          callback(cfg.empresa || EMPRESA_DEFAULT, cfg.temporadas);
        } else {
          callback(EMPRESA_DEFAULT, TEMPORADAS_DEFAULT);
        }
      })
      .catch(function () {
        if (!done) { done = true; clearTimeout(timer); callback(EMPRESA_DEFAULT, TEMPORADAS_DEFAULT); }
      });
  }

  function tryFetchGraphProfile(baseProfile, callback) {
    if (!ENTRA_CLIENT_ID || typeof msal === 'undefined' || !msal.createNestablePublicClientApplication) {
      callback(baseProfile, 'msal_no_disponible');
      return;
    }
    msal.createNestablePublicClientApplication({
      auth: { clientId: ENTRA_CLIENT_ID, authority: 'https://login.microsoftonline.com/' + ENTRA_TENANT_ID }
    }).then(function (pca) {
      var req = { scopes: ['User.Read'] };
      var accts = pca.getAllAccounts && pca.getAllAccounts();
      if (accts && accts.length) req.account = accts[0];
      else if (baseProfile && baseProfile.correo) req.loginHint = baseProfile.correo;
      return pca.acquireTokenSilent(req);
    }).then(function (tokenResp) {
      return fetch('https://graph.microsoft.com/v1.0/me?$select=displayName,jobTitle,mobilePhone,businessPhones,mail,userPrincipalName', {
        headers: { Authorization: 'Bearer ' + tokenResp.accessToken }
      });
    }).then(function (r) {
      if (!r.ok) throw new Error('graph_http_' + r.status);
      return r.json();
    }).then(function (me) {
        if (!me) { callback(baseProfile, 'graph_vacio'); return; }
        var tel = me.mobilePhone || (me.businessPhones && me.businessPhones[0]) || baseProfile.telefono || '';
        var merged = {
          nombre: me.displayName || baseProfile.nombre,
          cargo: me.jobTitle || baseProfile.cargo,
          telefono: tel,
          correo: me.mail || me.userPrincipalName || baseProfile.correo,
          syncedAt: Date.now()
        };
        try {
          if (Office.context && Office.context.roamingSettings) {
            Office.context.roamingSettings.set('hdFirmaProfile', merged);
            Office.context.roamingSettings.saveAsync();
          }
        } catch (e) {}
        callback(merged, null);
      })
      .catch(function (err) {
        callback(baseProfile, (err && (err.errorCode || err.message)) || 'error_entra');
      });
  }

  function applySignature(profile, doneCb) {
    fetchConfigAsync(function (emp, lista) {
      var tema = resolveTemporada(lista);
      var html = buildSignatureHtml(profile, emp, tema);
      var item = Office.context && Office.context.mailbox && Office.context.mailbox.item;
      if (item && item.body && typeof item.body.setSignatureAsync === 'function') {
        item.body.setSignatureAsync(html, { coercionType: Office.CoercionType.Html }, function () {
          if (doneCb) doneCb(html, tema);
        });
      } else if (doneCb) {
        doneCb(html, tema);
      }
    });
  }

  function onNewMessageComposeHandler(event) {
    try {
      var base = getStoredProfile();
      var finish = function () {
        try { event.completed(); } catch (e) {}
      };
      var stale = !base.syncedAt || (Date.now() - base.syncedAt) > PROFILE_TTL_MS;
      if (ENTRA_CLIENT_ID && ((!base.cargo && !base.telefono) || stale)) {
        tryFetchGraphProfile(base, function (prof) {
          applySignature(prof, finish);
        });
      } else {
        applySignature(base, finish);
      }
    } catch (e) {
      try { event.completed(); } catch (err) {}
    }
  }

  if (typeof window !== 'undefined') {
    window.HD_FIRMA = {
      getStoredProfile: getStoredProfile,
      fetchConfigAsync: fetchConfigAsync,
      resolveTemporada: resolveTemporada,
      buildSignatureHtml: buildSignatureHtml,
      applySignature: applySignature,
      tryFetchGraphProfile: tryFetchGraphProfile
    };
  }

  if (typeof Office !== 'undefined') {
    Office.onReady(function () {
      if (Office.actions && typeof Office.actions.associate === 'function') {
        Office.actions.associate('onNewMessageComposeHandler', onNewMessageComposeHandler);
      }
    });
  }
})();
