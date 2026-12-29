// Exportador ModInge · panel (habla con ModingeExportador.py)
(function () {
  'use strict';
  var $ = function (id) { return document.getElementById(id); };

  // ------------------------------------------------------------ estado
  var datos = null;              // lo que devuelve «iniciar»
  var estado = {
    destino: 'cliente',          // cliente | cults3d | qvapay
    modoVersion: 'nueva',        // nueva | repetir | manual
    carpetaLibre: '',            // otra carpeta elegida con el botón de carpeta
    formatos: ['step', 'stl', '3mf']
  };
  var ultimoPlan = null;

  // ------------------------------------------------------------ comunicación con Fusion
  var pendientes = {}, siguienteId = 0;
  function resolver(o) {
    var f = o && pendientes[o._id];
    if (f) { delete pendientes[o._id]; f(o); }
  }
  function llamar(accion, args) {
    args = args || {};
    args._id = ++siguienteId;
    return new Promise(function (ok) {
      pendientes[args._id] = ok;
      try {
        var r = window.adsk.fusionSendData(accion, JSON.stringify(args));
        Promise.resolve(r).then(function (t) {
          if (t && typeof t === 'string') { try { resolver(JSON.parse(t)); } catch (e) { /* llega por «respuesta» */ } }
        });
      } catch (e) {
        delete pendientes[args._id];
        ok({ errores: ['No se pudo hablar con Fusion: ' + e] });
      }
    });
  }
  window.fusionJavaScriptHandler = {
    handle: function (accion, texto) {
      try {
        var o = JSON.parse(texto);
        if (accion === 'respuesta') resolver(o);
        else if (accion === 'progreso') pintarProgreso(o);
      } catch (e) { /* nada */ }
      return 'OK';
    }
  };

  // ------------------------------------------------------------ utilidades
  function limpiar(t) {
    t = (t || '').normalize('NFKD').replace(/[\u0300-\u036f]/g, '');
    return t.split(/[^A-Za-z0-9]+/).filter(Boolean)
      .map(function (p) { return p.charAt(0).toUpperCase() + p.slice(1); }).join('-');
  }
  function esc(t) {
    return String(t).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; });
  }
  function marcarVersion(nombre) {
    return esc(nombre).replace(/(_v\d{2,})(?=[._])/, '<span class="v">$1</span>');
  }
  function opcion(valor, texto) {
    var o = document.createElement('option'); o.value = valor; o.textContent = texto; return o;
  }
  function presionar(grupo, boton) {
    grupo.querySelectorAll('button').forEach(function (b) { b.setAttribute('aria-pressed', String(b === boton)); });
  }

  // ------------------------------------------------------------ tema (igual que el panel de ModInge)
  function ponerTema(t) {
    document.documentElement.setAttribute('data-tema', t);
    $('tema').textContent = t === 'oscuro' ? 'TEMA CLARO' : 'TEMA OSCURO';
    try { localStorage.setItem('modinge-exportador-tema', t); } catch (e) { /* nada */ }
  }
  var temaGuardado = 'claro';
  try { temaGuardado = localStorage.getItem('modinge-exportador-tema') || 'claro'; } catch (e) { /* nada */ }
  if (location.hash === '#oscuro' || location.hash === '#claro') temaGuardado = location.hash.slice(1);
  ponerTema(temaGuardado);
  $('tema').onclick = function () {
    ponerTema(document.documentElement.getAttribute('data-tema') === 'oscuro' ? 'claro' : 'oscuro');
  };

  // ------------------------------------------------------------ formulario
  function proyectoElegido() {
    if (!datos) return null;
    var c = $('proyecto').value;
    return datos.proyectos.filter(function (p) { return p.carpeta === c; })[0] || null;
  }
  function modeloElegido() {
    if (!datos || estado.destino === 'cliente') return null;
    var c = $('modelo').value;
    return (datos[estado.destino] || []).filter(function (m) { return m.carpeta === c; })[0] || null;
  }
  function piezaActual() {
    var m = estado.carpetaLibre ? null : modeloElegido();
    return m ? m.pieza : limpiar($('pieza').value);
  }

  function rellenarModelos() {
    var sel = $('modelo'); sel.innerHTML = '';
    (datos[estado.destino] || []).forEach(function (m) {
      sel.appendChild(opcion(m.carpeta, m.pieza + ' · v' + String(m.version).padStart(2, '0')));
    });
    sel.appendChild(opcion('', '+ Modelo nuevo (v01)'));
  }

  function argumentos() {
    var p = proyectoElegido(), m = estado.carpetaLibre ? null : modeloElegido();
    return {
      destino: estado.destino,
      codigo: estado.destino === 'cliente' && p ? p.codigo : '',
      carpeta: estado.carpetaLibre || (estado.destino === 'cliente' ? (p ? p.carpeta : '') : (m ? m.carpeta : '')),
      carpeta_libre: !!estado.carpetaLibre,
      pieza: piezaActual(),
      version_modelo: m ? m.version : 1,
      modo_version: estado.modoVersion,
      version_manual: estado.modoVersion === 'manual' ? $('v-manual').value : '',
      por_componentes: $('por-componentes').checked,
      con_fecha: $('con-fecha').checked,
      formatos: estado.formatos.slice(),
      completa: $('completa').checked,
      por_cuerpos: $('por-cuerpos').checked
    };
  }

  function pintarCajetin(plan) {
    var p = proyectoElegido(), cli = estado.destino === 'cliente';
    var codigo = plan && plan.codigo ? plan.codigo : (p ? p.codigo : '');
    var cliente = p && (!estado.carpetaLibre || codigo === p.codigo) ? p.cliente : '';
    $('c-proyecto').textContent = cli ? (codigo || '—') : 'ModInge';
    $('c-cliente').textContent = cli ? (cliente || '—') : (estado.destino === 'qvapay' ? 'QvaPay' : 'Cults3D');
    $('c-pieza').textContent = piezaActual() || '—';
    var v = plan ? plan.version : '—';
    var ex = plan ? plan.existentes : [];
    if (plan && cli && estado.modoVersion === 'nueva' && ex.length) v = ex[ex.length - 1] + ' → ' + plan.version;
    $('c-version').textContent = v;
    $('c-fecha').textContent = datos ? datos.fecha : '—';
    $('c-autor').textContent = datos ? datos.autor : '—';
  }

  function pintarPlan(plan) {
    ultimoPlan = plan;
    pintarCajetin(plan);
    var cli = estado.destino === 'cliente';
    var ex = plan.existentes || [];
    var ultima = ex.length ? ex[ex.length - 1] : null;
    var siguiente = ultima ? 'v' + String(parseInt(ultima.slice(1), 10) + 1).padStart(2, '0') : 'v01';
    $('v-nueva').textContent = cli ? 'Nueva ' + siguiente : 'Del modelo';
    $('v-repetir').textContent = ultima ? 'Repetir ' + ultima : 'Repetir';
    $('v-repetir').disabled = !cli || !ultima;
    if (estado.modoVersion !== 'manual') $('v-manual').placeholder = plan.version.slice(1);

    // árbol de carpetas
    var base = plan.base || '';
    $('donde').textContent = 'Se guardará en ' + base;
    var grupos = {};
    plan.archivos.forEach(function (rel) {
      var partes = rel.split(/[\\/]/), nombre = partes.pop(), carpeta = partes.join('\\');
      (grupos[carpeta] = grupos[carpeta] || []).push(nombre);
    });
    var lineas = [];
    Object.keys(grupos).forEach(function (carpeta) {
      if (carpeta) lineas.push(esc(carpeta) + '\\');
      grupos[carpeta].forEach(function (n, i) {
        lineas.push((carpeta ? (i === grupos[carpeta].length - 1 ? '└── ' : '├── ') : '') + marcarVersion(n));
      });
    });
    $('arbol').innerHTML = lineas.length ? lineas.join('\n') : 'Elige al menos un formato.';

    // lo que se archiva antes
    var n = plan.archivar.length;
    $('archivar').hidden = n === 0;
    $('archivar-titulo').textContent = 'Antes se moverán ' + n + ' archivo' + (n === 1 ? '' : 's') + ' anterior' + (n === 1 ? '' : 'es') + ' a ' + plan.carpeta_archivo;
    $('archivar-lista').textContent = plan.archivar.join('\n');

    var falta = !plan.pieza ? 'Escribe el nombre de la pieza.' : (cli && !proyectoElegido() && !estado.carpetaLibre ? 'Elige un proyecto o una carpeta.' : '');
    var aviso = cli && estado.carpetaLibre && !plan.codigo ? 'Esa carpeta no es de un proyecto MOD-: los nombres irán sin código. ' : '';
    $('nota').textContent = falta || (aviso + (n ? 'Nada se borra: lo anterior queda en ' + plan.carpeta_archivo + '.' : ''));
    $('nota').className = falta ? 'nota falta' : 'nota';
    var total = plan.archivos.length;
    $('exportar').disabled = !!falta || total === 0 || (datos && !datos.hay_diseno);
    $('exportar').textContent = 'Exportar ' + total + ' archivo' + (total === 1 ? '' : 's');
  }

  var temporizador = null;
  function actualizar() {
    var limpia = limpiar($('pieza').value);
    $('ayuda-pieza').textContent = $('pieza').value && $('pieza').value !== limpia ? 'Se guardará como: ' + (limpia || '—') : 'Sin espacios, tildes ni ñ: se corrige solo.';
    pintarCajetin(ultimoPlan);
    clearTimeout(temporizador);
    temporizador = setTimeout(function () {
      if (!datos) return;
      llamar('plan', argumentos()).then(function (r) { if (r && r.archivos) pintarPlan(r); });
    }, 150);
  }

  function ponerDestino(d) {
    estado.destino = d;
    presionar(document.querySelector('.pestanas'), document.querySelector('[data-destino="' + d + '"]'));
    var cli = d === 'cliente';
    $('campo-proyecto').hidden = !cli;
    $('campo-modelo').hidden = cli;
    if (!cli) rellenarModelos();
    ponerCarpetaLibre('');
    if (!cli && estado.modoVersion === 'repetir') ponerModo('nueva');
  }

  function ponerCarpetaLibre(ruta) {
    estado.carpetaLibre = ruta || '';
    $('carpeta-libre').hidden = !estado.carpetaLibre;
    $('carpeta-libre-ruta').textContent = estado.carpetaLibre;
    $('proyecto').disabled = $('modelo').disabled = !!estado.carpetaLibre;
    $('campo-pieza').hidden = estado.destino !== 'cliente' && !estado.carpetaLibre && !!modeloElegido();
    actualizar();
  }
  function buscarCarpeta() {
    var p = proyectoElegido(), m = modeloElegido();
    var inicial = estado.carpetaLibre || (estado.destino === 'cliente' ? (p ? p.carpeta : datos && datos.raiz_freelance) : (m ? m.carpeta : datos && datos['raiz_' + estado.destino])) || '';
    llamar('elegir_carpeta', { inicial: inicial }).then(function (r) { if (r && r.carpeta) ponerCarpetaLibre(r.carpeta); });
  }
  function ponerModo(modo) {
    estado.modoVersion = modo;
    $('v-nueva').setAttribute('aria-pressed', String(modo === 'nueva'));
    $('v-repetir').setAttribute('aria-pressed', String(modo === 'repetir'));
    $('v-manual-caja').setAttribute('aria-pressed', String(modo === 'manual'));
    if (modo !== 'manual') $('v-manual').value = '';
    actualizar();
  }

  document.querySelectorAll('[data-destino]').forEach(function (b) {
    b.onclick = function () { ponerDestino(b.getAttribute('data-destino')); };
  });
  $('proyecto').onchange = actualizar;
  $('modelo').onchange = function () { $('campo-pieza').hidden = !!modeloElegido(); actualizar(); };
  $('buscar-proyecto').onclick = $('buscar-modelo').onclick = buscarCarpeta;
  $('quitar-carpeta').onclick = function () { ponerCarpetaLibre(''); };
  $('por-componentes').onchange = actualizar;
  $('con-fecha').onchange = actualizar;
  $('v-manual').oninput = function () {
    var t = $('v-manual').value.replace(/\D/g, '').slice(0, 3);
    if (t !== $('v-manual').value) $('v-manual').value = t;
    if (t && parseInt(t, 10) > 0) ponerModo('manual'); else if (!t) ponerModo('nueva');
  };
  $('pieza').oninput = actualizar;
  $('completa').onchange = actualizar;
  $('por-cuerpos').onchange = actualizar;
  $('v-nueva').onclick = function () { ponerModo('nueva'); };
  $('v-repetir').onclick = function () { ponerModo('repetir'); };
  document.querySelectorAll('#formatos .chip').forEach(function (b) {
    b.onclick = function () {
      var f = b.getAttribute('data-f'), i = estado.formatos.indexOf(f);
      if (i >= 0) estado.formatos.splice(i, 1); else estado.formatos.push(f);
      b.setAttribute('aria-pressed', String(i < 0));
      actualizar();
    };
  });
  $('contacto').onclick = $('contacto2').onclick = function () { llamar('contacto', {}); };

  // ------------------------------------------------------------ exportar
  function mostrar(vista) {
    ['formulario', 'trabajando', 'resultado'].forEach(function (v) { $(v).hidden = v !== vista; });
    window.scrollTo(0, 0);
  }
  function pintarProgreso(o) {
    $('t-archivo').textContent = o.archivo || 'Terminando…';
    $('t-barra').style.width = (o.total ? Math.round(100 * o.hecho / o.total) : 0) + '%';
    $('t-cuenta').textContent = o.hecho + ' de ' + o.total + ' archivos';
  }
  var ultimaBase = '';
  $('exportar').onclick = function () {
    mostrar('trabajando');
    pintarProgreso({ hecho: 0, total: ultimoPlan ? ultimoPlan.archivos.length : 0, archivo: 'Preparando…' });
    llamar('exportar', argumentos()).then(function (r) {
      ultimaBase = r.base || '';
      var errores = r.errores || [];
      $('r-etq').textContent = errores.length ? 'Terminado con avisos' : 'Listo';
      $('r-titulo').textContent = (r.ok || 0) + ' archivo' + (r.ok === 1 ? '' : 's') + ' en ' + (r.version || '');
      $('r-titulo').className = errores.length ? 'mal' : '';
      var lista = (r.archivos || []).map(function (a) { return '✓ ' + marcarVersion(a); });
      if (r.archivados) lista.push('', esc(r.archivados + ' anterior' + (r.archivados === 1 ? '' : 'es') + ' movido' + (r.archivados === 1 ? '' : 's') + ' a ' + r.carpeta_archivo));
      $('r-lista').innerHTML = lista.join('\n') || 'Nada exportado.';
      $('r-errores-caja').hidden = !errores.length;
      $('r-errores').textContent = errores.join('\n');
      $('abrir').hidden = !ultimaBase;
      mostrar('resultado');
    });
  };
  $('abrir').onclick = function () { llamar('abrir', { ruta: ultimaBase }); };
  $('otra').onclick = function () { mostrar('formulario'); actualizar(); };

  // ------------------------------------------------------------ arranque
  function arrancar(d) {
    datos = d;
    var sel = $('proyecto'); sel.innerHTML = '';
    sel.appendChild(opcion('', 'Elige un proyecto…'));
    d.proyectos.forEach(function (p) { sel.appendChild(opcion(p.carpeta, p.codigo + ' · ' + p.proyecto.replace(/-/g, ' ') + ' (' + p.cliente + ')')); });
    $('txt-cuerpos').textContent = 'Cuerpo por cuerpo (' + d.cuerpos.length + ')';
    $('por-cuerpos').disabled = d.cuerpos.length < 2;
    $('txt-fecha').textContent = 'Poner la fecha después de la versión (_' + d.fecha + ')';
    var nc = (d.componentes || []).length;
    $('txt-componentes').textContent = 'Componente por componente (' + nc + ')';
    $('por-componentes').disabled = nc < 1;

    var r = d.recordado;
    if (r) {                                   // el diseño recuerda su proyecto
      $('pieza').value = r.pieza || '';
      if (r.formatos && r.formatos.length) {
        estado.formatos = r.formatos.slice();
        document.querySelectorAll('#formatos .chip').forEach(function (b) {
          b.setAttribute('aria-pressed', String(estado.formatos.indexOf(b.getAttribute('data-f')) >= 0));
        });
      }
      $('completa').checked = r.completa !== false;
      $('por-cuerpos').checked = !!r.por_cuerpos && d.cuerpos.length >= 2;
      $('por-componentes').checked = !!r.por_componentes && nc >= 1;
      if (typeof r.con_fecha === 'boolean') $('con-fecha').checked = r.con_fecha;
      var dest = r.destino || 'cliente';
      ponerDestino(dest);
      var lista = dest === 'cliente' ? d.proyectos : (d[dest] || []);
      var enLista = lista.some(function (x) { return x.carpeta === r.carpeta; });
      if (enLista) { $(dest === 'cliente' ? 'proyecto' : 'modelo').value = r.carpeta; ponerCarpetaLibre(''); }
      else if (r.carpeta) ponerCarpetaLibre(r.carpeta);  // el diseño recuerda una carpeta elegida a mano
    } else {
      $('pieza').value = d.pieza_sugerida || '';
      ponerDestino('cliente');
    }
    if (!d.hay_diseno) { $('nota').textContent = 'Abre un diseño en Fusion para poder exportar.'; $('nota').className = 'nota falta'; }
  }

  // Datos de muestra para ver el panel fuera de Fusion (abrir panel.html en el navegador)
  var MUESTRA = {
    proyectos: [{ codigo: 'MOD-2026-010', cliente: 'Walter Dario Pintos', proyecto: 'Sillin', carpeta: 'D:\\Freelance\\MOD-2026-010_Walter-Dario-Pintos_Sillin' }],
    cults3d: [{ pieza: 'Ford-Fusion-Snorkel', version: 1, carpeta: 'D:\\ModInge\\modelos-cults3d\\ModInge_Ford-Fusion-Snorkel_v01' }],
    qvapay: [], recordado: { destino: 'cliente', carpeta: 'D:\\Freelance\\MOD-2026-010_Walter-Dario-Pintos_Sillin', pieza: 'Sillin', formatos: ['step', 'stl', '3mf'], completa: true, por_cuerpos: false }, diseno: 'Sillin v3', pieza_sugerida: 'Sillin',
    cuerpos: ['Carcasa', 'Interior', 'Tapa'], componentes: ['Carcasa', 'Tapa'], hay_diseno: true, fecha: '2026-12-29', autor: 'R. Díaz Savón'
  };

  var intentos = 0;
  (function esperarFusion() {
    if (window.adsk && window.adsk.fusionSendData) {
      llamar('iniciar', {}).then(function (d) { if (d && d.proyectos) arrancar(d); else $('nota').textContent = (d.errores || ['No se pudo leer la lista de proyectos.']).join(' '); });
    } else if (++intentos < 30) {
      setTimeout(esperarFusion, 100);
    } else {                                   // fuera de Fusion: vista previa
      window.adsk = { fusionSendData: function (accion, t) {
        var a = JSON.parse(t), r = { _id: a._id };
        if (accion === 'plan') {
          var v = a.version_manual ? 'v' + String(parseInt(a.version_manual, 10)).padStart(2, '0') : a.destino === 'cliente' ? (a.modo_version === 'nueva' ? 'v04' : 'v03') : 'v01';
          var cod = a.codigo, p = a.pieza || 'Pieza', lst = [];
          a.formatos.forEach(function (f) {
            var sub = a.destino !== 'cliente' ? '' : (['step', 'iges', 'f3d'].indexOf(f) >= 0 ? '01_CAD\\' : '02_Fabricacion\\') + f.toUpperCase() + '\\';
            var vf = v + (a.con_fecha ? '_' + MUESTRA.fecha : '');
            var nom = function (c) { return a.destino === 'cliente' ? cod + '_' + p + (c ? '-' + c : '') + '_' + vf + '.' + f : 'ModInge_' + p + '_' + vf + (c ? '_' + c : '') + '.' + f; };
            if (a.completa) lst.push(sub + nom(''));
            if (a.por_componentes) MUESTRA.componentes.forEach(function (c) { lst.push(sub + nom(c)); });
            if (a.por_cuerpos && ['stl', '3mf'].indexOf(f) >= 0) MUESTRA.cuerpos.forEach(function (c) { lst.push(sub + nom(c)); });
          });
          Object.assign(r, { codigo: cod, pieza: p, base: a.carpeta || 'D:\\ModInge\\modelos-cults3d\\ModInge_' + p + '_v01', version: v, existentes: a.destino === 'cliente' ? ['v03'] : [], archivos: lst,
            archivar: a.destino === 'cliente' ? ['02_Fabricacion\\STL\\MOD-2026-010_Sillin_v03.stl', '02_Fabricacion\\3MF\\MOD-2026-010_Sillin_v03.3mf'] : [],
            carpeta_archivo: a.destino === 'cliente' ? '99_Archivo' : 'versiones-anteriores' });
        } else if (accion === 'exportar') {
          Object.assign(r, { ok: 3, archivos: ['01_CAD\\STEP\\MOD-2026-010_Sillin_v04.step'], archivados: 2, carpeta_archivo: '99_Archivo', errores: [], base: a.carpeta, version: 'v04' });
        }
        return JSON.stringify(r);
      } };
      arrancar(MUESTRA);
    }
  })();
})();
