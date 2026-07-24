function actualizarSelectFichas(){
  // Actualizar select en Llamado a Lista
  var sel=document.getElementById('ficha-select');
  if(sel){
    var fichas=getFichasInfo();
    var enCurso=fichas.filter(function(f){return f.estado==='en curso';});
    sel.innerHTML='<option value="">Seleccionar ficha…</option>';
    enCurso.forEach(function(f){
      var opt=document.createElement('option');
      opt.value=f.ficha.replace(/-[A-Z]$/,'');
      opt.textContent=f.ficha+' — '+f.formacion.substring(0,35)+(f.formacion.length>35?'…':'');
      sel.appendChild(opt);
    });
  }
  // También actualizar select en Admin
  actualizarSelectFichasAdmin();
  // Mostrar planillas cargadas
  renderAdminPlanillasLista();
}

// ══════════════════════════════════════════
//  ADMIN: Cargar múltiples planillas
// ══════════════════════════════════════════
function adminCargarMultiples(input){
  var files = Array.from(input.files);
  if(!files.length) return;
  var status = document.getElementById('admin-planilla-status');
  if(status) status.textContent = 'Procesando '+files.length+' archivo(s)…';

  var procesados = 0;
  var errores = 0;

  files.forEach(function(file){
    var reader = new FileReader();
    reader.onload = function(e){
      try{
        var resultado = leerPlanillaSENA(e.target.result, file.name, file.name.toLowerCase().endsWith('.csv'));
        if(resultado.rows.length > 0){
          var fichasDB = getFichasDB();
          var fichaKey = resultado.ficha || file.name.replace(/\.[^.]+$/,'');
          fichasDB[fichaKey] = resultado.rows;
          saveFichasDB(fichasDB);
          procesados++;
        } else {
          errores++;
        }
      } catch(err){
        console.error('Error en '+file.name+':', err);
        errores++;
      }

      // Cuando terminen todos
      if(procesados + errores === files.length){
        var msg = '✓ '+procesados+' planilla(s) cargada(s)';
        if(errores > 0) msg += ' · '+errores+' con error';
        if(status) status.textContent = msg;
        renderBloquesPorJornada();
        renderReportesFichas();
        actualizarSelectFichas();
        var cnt = document.getElementById('admin-planillas-count');
        var total = Object.keys(getFichasDB()).length;
        if(cnt){ cnt.textContent = total+' fichas'; cnt.style.display='inline-flex'; }
        toast(procesados+' planilla(s) cargadas correctamente ✓');
      }
    };
    if(file.name.toLowerCase().endsWith('.csv')) reader.readAsText(file,'UTF-8');
    else reader.readAsArrayBuffer(file);
  });
}

// Leer una planilla SENA y devolver {ficha, jornada, rows}
function leerPlanillaSENA(data, filename, isCSV){
  var rows = [];
  var ficha = '';
  var jornada = 'Noche';

  if(isCSV){
    var lines = data.split('\n').filter(function(l){return l.trim();});
    var start = (lines[0]&&lines[0].toLowerCase().includes('nombre'))?1:0;
    for(var i=start;i<lines.length;i++){
      var cols=lines[i].split(/[,;]/).map(function(c){return c.trim().replace(/^"|"$/g,'');});
      if(cols[0]) rows.push({nombre:cols[0],doc:String(cols[1]||''),turno:cols[2]||'Noche',asistencia:'P'});
    }
    jornada = rows.length>0 ? (rows[0].turno||'Noche') : 'Noche';
  } else {
    var wb   = XLSX.read(new Uint8Array(data),{type:'array',cellDates:true});
    var ws   = wb.Sheets[wb.SheetNames[0]];
    var json = XLSX.utils.sheet_to_json(ws,{header:1,defval:null,raw:false});

    // Leer ficha y jornada del encabezado
    for(var r=0;r<Math.min(10,json.length);r++){
      var row=json[r]; if(!row) continue;
      for(var c=0;c<row.length;c++){
        var cell=String(row[c]||'').trim();
        var cellU=cell.toUpperCase();
        // Número de ficha
        if(cellU.includes('FICHA')&&row[c+1]) ficha=String(row[c+1]).replace(/-[A-Z]$/,'').trim();
        // Jornada
        if(cellU==='MAÑANA'||cellU==='MANANA') jornada='Mañana';
        else if(cellU==='TARDE') jornada='Tarde';
        else if(cellU==='NOCHE') jornada='Noche';
        // Buscar MAÑANA/TARDE/NOCHE dentro de celdas con más texto
        if(cellU.includes('JORNADA')&&row[c+1]){
          var j=String(row[c+1]).toUpperCase();
          if(j.includes('MAÑANA')||j.includes('MANANA')) jornada='Mañana';
          else if(j.includes('TARDE')) jornada='Tarde';
          else if(j.includes('NOCHE')) jornada='Noche';
        }
      }
    }

    // Encontrar encabezado NOMBRES/APELLIDOS
    var headerRow=-1, colNom=-1, colApe=-1, colDoc=-1;
    for(var r=0;r<Math.min(15,json.length);r++){
      var row=json[r]; if(!row) continue;
      for(var c=0;c<row.length;c++){
        var cell=String(row[c]||'').trim().toUpperCase();
        if(cell==='NOMBRES')   {colNom=c;headerRow=r;}
        if(cell==='APELLIDOS') {colApe=c;headerRow=r;}
        if(cell.includes('NUMERO')&&cell.includes('DOC')) colDoc=c;
      }
      if(headerRow===r&&colNom>=0) break;
    }
    if(colDoc<0&&headerRow>=0){
      var hrow=json[headerRow];
      for(var c=0;c<hrow.length;c++){
        if(String(hrow[c]||'').toUpperCase().includes('DOC')){colDoc=c;break;}
      }
    }

    if(headerRow>=0&&colNom>=0){
      for(var r=headerRow+1;r<json.length;r++){
        var row=json[r]; if(!row) continue;
        var nom=String(row[colNom]||'').trim();
        var ape=colApe>=0?String(row[colApe]||'').trim():'';
        var doc=colDoc>=0?String(row[colDoc]||'').trim():'';
        if(!nom||nom==='null'||nom.toLowerCase().includes('total')) continue;
        rows.push({
          nombre:(nom+' '+ape).trim(),
          doc:doc.replace(/\.0$/,''),
          turno:jornada,
          asistencia:'P'
        });
      }
    }
    // Si no encontró ficha en el Excel, usar nombre del archivo
    if(!ficha) ficha=filename.replace(/\.[^.]+$/,'').replace(/[^0-9]/g,'').substring(0,10)||filename.replace(/\.[^.]+$/,'');
  }

  return {ficha:ficha, jornada:jornada, rows:rows};
}

// Render bloques por jornada (Mañana / Tarde / Noche)
function renderBloquesPorJornada(){
  var container = document.getElementById('admin-bloques-jornada');
  if(!container) return;
  var fichasDB   = getFichasDB();
  var fichasInfo = getFichasInfo();
  var keys = Object.keys(fichasDB);

  if(keys.length===0){
    container.innerHTML='<div style="font-size:.78rem;color:var(--text-3);padding:12px 0">'+
      'No hay planillas cargadas aún. Arrastra los archivos arriba.</div>';
    return;
  }

  // Clasificar por jornada
  var jornadas = {
    'Mañana': {label:'Mañana', cls:'man', color:'#1D6FA4', bg:'#E8F4FD', border:'#BEE0F5', fichas:[]},
    'Tarde':  {label:'Tarde',  cls:'tar', color:'#B06B00', bg:'#FFF7E6', border:'#FFE0A0', fichas:[]},
    'Noche':  {label:'Noche',  cls:'noc', color:'#5B34C4', bg:'#F0ECFF', border:'#CABFFF', fichas:[]}
  };

  keys.forEach(function(f){
    var lista = fichasDB[f];
    var info  = fichasInfo.find(function(fi){return fi.ficha.replace(/-[A-Z]$/,'')===f;})||{};
    // Determinar jornada desde los datos
    var jornadaKey = 'Noche';
    if(lista.length>0){
      var t=String(lista[0].turno||'').toUpperCase();
      if(t.includes('MA')||t.includes('MAN')) jornadaKey='Mañana';
      else if(t.includes('TARD')) jornadaKey='Tarde';
      else if(t.includes('NOCH')) jornadaKey='Noche';
    }
    if(info.jornada){
      var ij=info.jornada.toUpperCase();
      if(ij.includes('MA')||ij.includes('MAN')) jornadaKey='Mañana';
      else if(ij.includes('TARD')) jornadaKey='Tarde';
      else if(ij.includes('NOCH')) jornadaKey='Noche';
    }
    if(!jornadas[jornadaKey]) jornadaKey='Noche';
    jornadas[jornadaKey].fichas.push({key:f, lista:lista, info:info});
  });

  var html='';
  ['Mañana','Tarde','Noche'].forEach(function(jKey){
    var jData = jornadas[jKey];
    if(jData.fichas.length===0) return;

    html += '<div style="margin-bottom:24px">';
    // Encabezado de jornada
    html += '<div style="display:flex;align-items:center;gap:10px;margin-bottom:12px">'+
      '<span class="jornada '+jData.cls+'" style="font-size:.78rem;font-weight:700">'+jData.label+'</span>'+
      '<span style="font-size:.72rem;color:var(--text-3)">'+jData.fichas.length+' ficha(s)</span>'+
      '<div style="flex:1;height:1px;background:var(--border)"></div>'+
      '</div>';

    // Grid de tarjetas
    html += '<div style="display:grid;grid-template-columns:repeat(auto-fill,minmax(260px,1fr));gap:12px">';
    jData.fichas.forEach(function(fd){
      var pres = fd.lista.filter(function(a){return a.asistencia==='P';}).length;
      var aus  = fd.lista.filter(function(a){return a.asistencia==='A';}).length;
      var tard = fd.lista.filter(function(a){return a.asistencia==='T';}).length;
      var pct  = fd.lista.length>0?Math.round(pres/fd.lista.length*100):0;
      var formacion = fd.info.formacion||'Sin información';
      var instructor= fd.info.instructor||'—';

      html += '<div style="background:'+jData.bg+';border:1px solid '+jData.border+';'+
        'border-radius:var(--r-lg);padding:16px;border-left:4px solid '+jData.color+'">';
      html += '<div style="display:flex;align-items:flex-start;justify-content:space-between;margin-bottom:10px">>';
      html += '<div>';
      html += '<div style="font-size:.88rem;font-weight:700;color:var(--text)">Ficha '+fd.key+'</div>';
      html += '<div style="font-size:.7rem;color:var(--text-2);margin-top:2px;line-height:1.4">'+
        formacion.substring(0,50)+(formacion.length>50?'…':'')+'</div>';
      html += '</div>';
      html += '<button onclick="adminEliminarPlanilla(&quot;'+fd.key+'&quot;)" '+
        'style="background:none;border:none;cursor:pointer;color:var(--text-3);font-size:1rem;'+
        'line-height:1;padding:2px 4px;border-radius:4px" title="Eliminar">×</button>';
      html += '</div>';

      // Stats
      html += '<div style="display:flex;gap:6px;margin-bottom:10px">';
      html += '<span style="font-size:.7rem;font-weight:600;background:rgba(255,255,255,.7);'+
        'padding:3px 8px;border-radius:99px;color:var(--green-dark)">'+fd.lista.length+' total</span>';
      html += '<span style="font-size:.7rem;font-weight:600;background:var(--green-light);'+
        'padding:3px 8px;border-radius:99px;color:var(--green-dark)">'+pres+' P</span>';
      if(aus>0) html += '<span style="font-size:.7rem;font-weight:600;background:var(--orange-light);'+
        'padding:3px 8px;border-radius:99px;color:var(--orange)">'+aus+' A</span>';
      if(tard>0) html += '<span style="font-size:.7rem;font-weight:600;background:#FFF7E6;'+
        'padding:3px 8px;border-radius:99px;color:#B06B00">'+tard+' T</span>';
      html += '</div>';

      // Barra progreso
      html += '<div style="height:4px;background:rgba(0,0,0,.08);border-radius:99px;margin-bottom:8px">'+
        '<div style="height:100%;width:'+pct+'%;background:'+jData.color+';border-radius:99px"></div></div>';
      html += '<div style="font-size:.68rem;color:'+jData.color+';font-weight:600">'+pct+'% asistencia</div>';
      if(instructor!=='—') html += '<div style="font-size:.68rem;color:var(--text-3);margin-top:4px">'+instructor+'</div>';
      html += '</div>';
    });
    html += '</div></div>';
  });

  container.innerHTML = html;

  // Actualizar contador
  var cnt=document.getElementById('admin-planillas-count');
  if(cnt){cnt.textContent=keys.length+' fichas';cnt.style.display='inline-flex';}
}

// Alias para compatibilidad
function renderAdminPlanillasLista(){ renderBloquesPorJornada(); }

function adminEliminarPlanilla(ficha){
  var fichasDB = getFichasDB();
  delete fichasDB[ficha];
  saveFichasDB(fichasDB);
  renderAdminPlanillasLista();
  renderReportesFichas();
  toast('Planilla de ficha '+ficha+' eliminada');
}

// Actualizar select de fichas en Admin planillas (igual que el de llamado a lista)
function actualizarSelectFichasAdmin(){
  var sel = document.getElementById('admin-ficha-select');
  if(!sel) return;
  var fichas = getFichasInfo();
  var enCurso = fichas.filter(function(f){return f.estado==='en curso';});
  sel.innerHTML = '<option value="">Seleccionar ficha…</option>';
  enCurso.forEach(function(f){
    var opt = document.createElement('option');
    opt.value = f.ficha.replace(/-[A-Z]$/,'');
    opt.textContent = f.ficha+' — '+f.formacion.substring(0,35)+(f.formacion.length>35?'…':'');
    sel.appendChild(opt);
  });
}

// ══════════════════════════════════════════
//  NOTIFICACIONES EN TIEMPO REAL
// ══════════════════════════════════════════
function actualizarNotificaciones(){
  var list = document.getElementById('notif-list');
  if(!list) return;
  var notifs = [];

  // Revisar fichas cargadas
  var fichasInfo = getFichasInfo();
  if(fichasInfo.length > 0){
    var enCurso = fichasInfo.filter(function(f){return f.estado==='en curso';});
    notifs.push({
      color:'green',
      titulo: enCurso.length+' fichas activas en el sistema',
      sub: 'Última actualización: '+new Date().toLocaleDateString('es-CO')
    });
  }

  // Revisar aprendices registrados
  var users = getUsers();
  var aprendicesReg = users.filter(function(u){return u.rol==='aprendiz';});
  if(aprendicesReg.length > 0){
    notifs.push({
      color:'green',
      titulo: aprendicesReg.length+' aprendices registrados',
      sub: 'Último: '+( aprendicesReg[aprendicesReg.length-1].name || '—' )
    });
  }

  // Revisar listas de asistencia guardadas
  var fichasDB = getFichasDB();
  var fichasConLista = Object.keys(fichasDB);
  if(fichasConLista.length > 0){
    fichasConLista.forEach(function(f){
      var lista = fichasDB[f];
      var ausentes = lista.filter(function(a){return a.asistencia==='A';});
      if(ausentes.length > 0){
        notifs.push({
          color:'orange',
          titulo: ausentes.length+' ausentes en ficha '+f,
          sub: ausentes.slice(0,3).map(function(a){return a.nombre;}).join(', ')+(ausentes.length>3?'…':'')
        });
      }
    });
  }

  if(notifs.length === 0){
    list.innerHTML='<div style="padding:24px;text-align:center;font-size:.8rem;color:var(--text-3)">No hay notificaciones nuevas</div>';
    var badge0=document.getElementById('ud-notif-count'); if(badge0) badge0.style.display='none';
    return;
  }

  var html = '';
  notifs.forEach(function(n, i){
    html += '<div class="activity-item" style="padding:12px 0'+(i===notifs.length-1?';border-bottom:none':'')+'">'+
      '<div class="act-dot '+(n.color==='orange'?'orange':'')+'"></div>'+
      '<div class="act-body"><strong>'+n.titulo+'</strong><span>'+n.sub+'</span></div>'+
      '</div>';
  });
  list.innerHTML = html;

  // Actualizar badge
  var dot = document.querySelector('.tb-notif-dot');
  if(dot) dot.style.display = notifs.some(function(n){return n.color==='orange';}) ? 'block' : 'none';
  var badge=document.getElementById('ud-notif-count');
  if(badge){ badge.style.display=''; badge.textContent=notifs.length; }
}

// ══════════════════════════════════════════
//  DETALLE DE FICHA (modal)
// ══════════════════════════════════════════
var fichaDetalleActual = null;
var fotosGuardadas = {};

function abrirDetalleFicha(fichaNum, fichaInfo){
  fichaDetalleActual = fichaNum;

  // Título
  var title = document.getElementById('fd-title');
  if(title) title.textContent = 'Ficha '+fichaNum;
  var sub = document.getElementById('fd-sub');
  if(sub) sub.textContent = (fichaInfo.formacion||'') + ' · ' + (fichaInfo.jornada||'') + ' · ' + (fichaInfo.instructor||'');

  // Info ficha
  var infoEl = document.getElementById('fd-info-content');
  if(infoEl){
    var campos = [
      ['Número de ficha', fichaInfo.ficha],
      ['Formación', fichaInfo.formacion],
      ['Nivel', fichaInfo.nivel],
      ['Jornada', fichaInfo.jornada],
      ['Horario', fichaInfo.horario],
      ['Ambiente', fichaInfo.ambiente],
      ['Municipio', fichaInfo.municipio],
      ['Instructor Líder', fichaInfo.instructor],
      ['Fecha inicio', fichaInfo.fechaInicio],
      ['Fecha fin', fichaInfo.fechaFin],
      ['Estado', fichaInfo.estado]
    ];
    infoEl.innerHTML = campos.filter(function(c){return c[1];}).map(function(c){
      return '<div style="display:flex;gap:12px;padding:8px 0;border-bottom:1px solid var(--border)">'+
        '<span style="font-size:.75rem;font-weight:600;color:var(--text-2);min-width:130px;text-transform:uppercase;letter-spacing:.04em">'+c[0]+'</span>'+
        '<span style="font-size:.8rem;color:var(--text)">'+c[1]+'</span>'+
        '</div>';
    }).join('');
  }

  // Cargar lista de aprendices
  var fichasDB = getFichasDB();
  var lista = fichasDB[fichaNum] || [];
  renderFichaDetalleLista(lista);

  // Cargar fotos guardadas
  renderFichaDetallesFotos(fichaNum);

  // Ir al tab lista
  fdTab('lista');

  openOverlay('ficha-detail');
}

function renderFichaDetalleLista(lista){
  var pres = lista.filter(function(a){return a.asistencia==='P';}).length;
  var aus  = lista.filter(function(a){return a.asistencia==='A';}).length;
  var tard = lista.filter(function(a){return a.asistencia==='T';}).length;

  var t=document.getElementById('fd-total');  if(t) t.textContent=lista.length;
  var p=document.getElementById('fd-pres');   if(p) p.textContent=pres;
  var a=document.getElementById('fd-aus');    if(a) a.textContent=aus;
  var tr=document.getElementById('fd-tarde'); if(tr) tr.textContent=tard;

  var tbody = document.getElementById('fd-tbody');
  if(!tbody) return;

  if(lista.length === 0){
    tbody.innerHTML='<tr><td colspan="5" style="padding:24px;text-align:center;color:var(--text-3);font-size:.8rem">No hay aprendices cargados para esta ficha.<br/>Sube el Excel en <strong>Llamado a lista</strong>.</td></tr>';
    return;
  }

  var jc={'MAÑANA':'man','Mañana':'man','TARDE':'tar','Tarde':'tar','NOCHE':'noc','Noche':'noc'};
  var rows='';
  lista.forEach(function(a,i){
    var jClass = jc[a.turno]||'man';
    var asist  = a.asistencia==='P' ? '<span class="badge ok">Presente</span>'
                : a.asistencia==='A' ? '<span class="badge pend">Ausente</span>'
                : a.asistencia==='T' ? '<span style="background:#FFF7E6;color:#B06B00;border:1px solid #FFE0A0;padding:3px 8px;border-radius:99px;font-size:.68rem;font-weight:600">Tarde</span>'
                : '<span style="color:var(--text-3);font-size:.75rem">—</span>';
    rows += '<tr style="border-bottom:1px solid var(--border)">';
    rows += '<td style="padding:9px 12px;color:var(--text-3);font-size:.7rem">'+(i+1).toString().padStart(3,'0')+'</td>';
    rows += '<td style="padding:9px 12px;font-weight:500;font-size:.8rem">'+a.nombre+'</td>';
    rows += '<td style="padding:9px 12px;font-size:.75rem;color:var(--text-2)">'+( a.doc||'—' )+'</td>';
    rows += '<td style="padding:9px 12px"><span class="jornada '+jClass+'">'+a.turno+'</span></td>';
    rows += '<td style="padding:9px 12px">'+asist+'</td>';
    rows += '</tr>';
  });
  tbody.innerHTML = rows;
}

function renderFichaDetallesFotos(fichaNum){
  var grid = document.getElementById('fd-fotos-grid');
  if(!grid) return;
  var fotos = fotosGuardadas[fichaNum] || [];
  if(fotos.length === 0){
    grid.innerHTML='<div style="text-align:center;padding:32px;color:var(--text-3);font-size:.78rem;grid-column:1/-1">No hay fotos aún — sube evidencias del aseo</div>';
    return;
  }
  grid.innerHTML = fotos.map(function(f,i){
    return '<div style="border-radius:var(--r);overflow:hidden;border:1px solid var(--border);position:relative">'+
      '<img src="'+f.src+'" style="width:100%;height:110px;object-fit:cover;display:block"/>'+
      '<div style="padding:5px 7px;font-size:.65rem;color:var(--text-3)">'+f.nombre+'<br/>'+f.fecha+'</div>'+
      '<button onclick="eliminarFoto(&quot;'+fichaNum+'&quot;,'+i+')" style="position:absolute;top:4px;right:4px;background:rgba(0,0,0,.5);border:none;border-radius:50%;width:20px;height:20px;color:#fff;cursor:pointer;font-size:.7rem;display:flex;align-items:center;justify-content:center">×</button>'+
      '</div>';
  }).join('');
}

function subirFotos(input){
  var files = input.files;
  if(!files||!fichaDetalleActual) return;
  var ficha = fichaDetalleActual;
  if(!fotosGuardadas[ficha]) fotosGuardadas[ficha]=[];
  var count = 0;
  Array.from(files).forEach(function(file){
    var reader = new FileReader();
    reader.onload = function(e){
      fotosGuardadas[ficha].push({
        src: e.target.result,
        nombre: file.name,
        fecha: new Date().toLocaleDateString('es-CO')+' '+new Date().toLocaleTimeString('es-CO',{hour:'2-digit',minute:'2-digit'})
      });
      count++;
      if(count===files.length){
        renderFichaDetallesFotos(ficha);
        toast(count+' foto(s) subida(s) ✓');
      }
    };
    reader.readAsDataURL(file);
  });
}

function eliminarFoto(ficha, idx){
  if(fotosGuardadas[ficha]) fotosGuardadas[ficha].splice(idx,1);
  renderFichaDetallesFotos(ficha);
}

function fdTab(tab){
  ['lista','fotos','info'].forEach(function(t){
    var panel = document.getElementById('fd-panel-'+t);
    var btn   = document.getElementById('fd-tab-'+t);
    if(panel) panel.style.display = t===tab ? 'block' : 'none';
    if(btn)   btn.classList.toggle('active', t===tab);
  });
  if(tab==='fotos' && fichaDetalleActual) renderFichaDetallesFotos(fichaDetalleActual);
}

function exportarFichaDetalle(){
  if(!fichaDetalleActual){ toast('Sin ficha seleccionada','warn'); return; }
  var fichasDB = getFichasDB();
  var lista = fichasDB[fichaDetalleActual]||[];
  if(!lista.length){ toast('No hay aprendices para exportar','warn'); return; }
  var csv='N°,Nombre,Documento,Jornada,Asistencia\n';
  lista.forEach(function(a,i){
    csv+=(i+1)+','+a.nombre+','+( a.doc||'' )+','+a.turno+','+(a.asistencia||'—')+'\n';
  });
  var blob=new Blob([csv],{type:'text/csv;charset=utf-8;'});
  var url=URL.createObjectURL(blob);
  var link=document.createElement('a');
  link.href=url;
  link.download='ficha_'+fichaDetalleActual+'_'+new Date().toISOString().slice(0,10)+'.csv';
  link.click();
  URL.revokeObjectURL(url);
  toast('Lista exportada ✓');
}

var AMBIENTES = {
  'Sede Principal': [
    'Bloque A - Amb. 301-A (Tapete)','Bloque A - Amb. 302-A (Bilingüismo)',
    'Bloque A - Amb. 304-A (Enfermería)','Bloque A - Amb. 305-A',
    'Bloque A - Amb. 306-A','Bloque A - Amb. 307-A','Bloque A - Amb. 308-A',
    'Bloque A - Amb. 309-A','Bloque A - Amb. 310-A','Bloque A - Amb. 311-A',
    'Taller Soldadura','Amb. 401 (Fotovoltaicos)','Supervisión de Redes','Biblioteca',
    'Bloque B - Amb. 101-B (Cocina A)','Bloque B - Amb. 101-B (Cocina B)',
    'Bloque B - Amb. 201-B','Bloque B - Amb. 202-B (Gimnasio)',
    'Bloque B - Amb. 301-B','Bloque B - Amb. 302-B','Bloque B - Amb. 303-B'
  ],
  'Sede Centro': [
    'Centro - Amb. 101 (Panificación)','Centro - Amb. 201','Centro - Amb. 202',
    'Centro - Amb. 203','Centro - Amb. 301 (Modistería)','Centro - Amb. 302 (Modistería)',
    'Centro - Amb. 303','Centro - Amb. 401','Centro - Amb. 402','Centro - Amb. 403',
    'Centro - Amb. 501','Centro - Amb. 502','Centro - Amb. Mecánico','Centro - Amb. Laboratorio'
  ],
  'Sede La Mesa': [
    'La Mesa - 101','La Mesa - 102','La Mesa - 201','La Mesa - 202','La Mesa - 203','La Mesa - 204'
  ],
  'Sede El Colegio': [
    'El Colegio - 101','El Colegio - 102','El Colegio - 201',
    'El Colegio - 202','El Colegio - 203','El Colegio - 204'
  ]
};

// ══════════════════════════════════════════
//  SUPERUSUARIO
// ══════════════════════════════════════════
var SUPER_DOC = 'admin';   // doc del superusuario
var SUPER_PASS = 'sena2026'; // contraseña por defecto
var DB_SUPER_PASS_OVERRIDE = 'aseoclase_super_pass_override';
function getSuperPassActual(){
  return localStorage.getItem(DB_SUPER_PASS_OVERRIDE) || SUPER_PASS;
}
function setSuperPassOverride(nueva){
  localStorage.setItem(DB_SUPER_PASS_OVERRIDE, nueva);
}

// Superusuario NO se guarda en localStorage ni aparece en registro
// Solo existe en memoria — acceso por código secreto en login

function iniciarApp(user){
  var authEl=document.getElementById('auth-screen');
  if(authEl) authEl.classList.remove('show');
  var rolesEl=document.getElementById('roles-screen');
  if(rolesEl) rolesEl.classList.remove('show');
  var appEl=document.getElementById('app');
  if(appEl) appEl.classList.add('on');

  var initials=user.name.split(' ').slice(0,2).map(function(n){return n[0]||'';}).join('').toUpperCase();
  document.querySelectorAll('.sb-avatar').forEach(function(el){el.textContent=initials;});
  document.querySelectorAll('.user-name').forEach(function(el){el.textContent=user.name;});
  document.querySelectorAll('.user-role-label').forEach(function(el){
    el.textContent=rolNombres[user.rol]||user.rol;
  });

  var navAdmin = document.getElementById('nav-admin');
  if(user.rol==='superusuario'){
    // Superusuario ve todo + admin
    document.querySelectorAll('.nav-link[data-view]').forEach(function(l){l.style.display='';});
    if(navAdmin) navAdmin.style.display='';
    renderAdminAmbientes();
    renderAdminFichas();
  } else {
    if(navAdmin) navAdmin.style.display='none';
    var allowed = navPerRol[user.rol]||['inicio'];
    document.querySelectorAll('.nav-link[data-view]').forEach(function(link){
      link.style.display=allowed.indexOf(link.dataset.view)>=0?'':'none';
    });
  }

  animateKPIs();
  animateProgress();
  renderReportesFichas();
  renderTurnoHoy();
  renderCumplimiento();
  renderActividadReciente();
  actualizarNotificaciones();
  toast('Bienvenido, '+user.name.split(' ')[0]+' 👋');
}

// ── ADMIN: Cargar Excel de fichas ─────────────────────────────────────
function adminCargarFichas(input){
  var file=input.files[0]; if(!file) return;
  var status=document.getElementById('admin-fichas-status');
  if(status) status.textContent='Leyendo archivo…';
  var reader=new FileReader();
  reader.onload=function(e){
    try{
      var data=new Uint8Array(e.target.result);
      var wb=XLSX.read(data,{type:'array'});
      var ws=wb.Sheets[wb.SheetNames[0]];
      var json=XLSX.utils.sheet_to_json(ws,{header:1,defval:''});

      // Saltar filas de título hasta encontrar encabezado
      var startRow=0;
      for(var r=0;r<Math.min(5,json.length);r++){
        var row0=String(json[r][0]||'').toLowerCase();
        if(row0.includes('ficha')||row0.includes('número')){ startRow=r+1; break; }
      }

      var fichasInfo=[];
      for(var i=startRow;i<json.length;i++){
        var row=json[i];
        if(!row[0]) continue;
        fichasInfo.push({
          ficha:      String(row[0]||'').trim(),
          formacion:  String(row[1]||'').trim(),
          nivel:      String(row[2]||'').trim(),
          horario:    String(row[3]||'').trim(),
          municipio:  String(row[4]||'').trim(),
          ambiente:   String(row[5]||'').trim(),
          jornada:    String(row[6]||'').trim(),
          fechaInicio:String(row[7]||'').trim(),
          fechaFin:   String(row[8]||'').trim(),
          instructor: String(row[10]||'').trim(),
          estado:     String(row[11]||'').trim()
        });
      }

      saveFichasInfo(fichasInfo);

      if(status) status.textContent='✓ '+fichasInfo.length+' fichas cargadas correctamente desde "'+file.name+'"';
      var card=document.getElementById('admin-fichas-card');
      if(card) card.style.display='block';
      var count=document.getElementById('admin-fichas-count');
      if(count){ count.textContent=fichasInfo.length+' fichas'; count.style.display='inline-flex'; }

      renderAdminFichas();
      renderReportesFichas();
      actualizarSelectFichas();
      toast(fichasInfo.filter(function(f){return f.estado==='en curso';}).length+' fichas en curso cargadas ✓');

    }catch(err){
      console.error(err);
      if(status) status.textContent='Error: '+err.message;
      toast('Error al leer el archivo','warn');
    }
  };
  reader.readAsArrayBuffer(file);
}

function renderAdminFichas(filtro){
  var tbody=document.getElementById('admin-fichas-body');
  if(!tbody) return;
  var fichas=getFichasInfo();
  if(fichas.length===0){ tbody.innerHTML='<tr><td colspan="7" style="text-align:center;color:var(--text-3);padding:24px;font-size:.8rem">No hay fichas cargadas aún</td></tr>'; return; }
  var filtered=filtro&&filtro!=='todas' ? fichas.filter(function(f){return f.estado===filtro;}) : fichas;
  var jc={'MAÑANA':'man','TARDE':'tar','NOCHE':'noc'};
  var rows='';
  filtered.forEach(function(f){
    var j=jc[f.jornada.trim().toUpperCase()]||'man';
    var est=f.estado==='en curso'?'<span class="badge ok">En curso</span>':'<span class="badge pend">Finalizada</span>';
    rows+='<tr>';
    rows+='<td><div class="cell-main">'+f.ficha+'</div></td>';
    rows+='<td style="font-size:.78rem">'+f.formacion.substring(0,45)+(f.formacion.length>45?'…':'')+'</td>';
    rows+='<td style="font-size:.75rem;color:var(--text-2)">'+f.nivel+'</td>';
    rows+='<td><span class="jornada '+j+'">'+f.jornada+'</span></td>';
    rows+='<td style="font-size:.75rem;color:var(--text-2)">'+f.ambiente+'</td>';
    rows+='<td style="font-size:.75rem;color:var(--text-2)">'+f.instructor+'</td>';
    rows+='<td>'+est+'</td>';
    rows+='</tr>';
  });
  tbody.innerHTML=rows;
}

function adminFiltrarFichas(filtro, el){
  document.querySelectorAll('#view-admin .card-actions .chip').forEach(function(c){c.classList.remove('active');});
  if(el) el.classList.add('active');
  renderAdminFichas(filtro==='todas'?null:filtro);
}

function renderAdminAmbientes(){
  var grid=document.getElementById('admin-ambientes-grid');
  if(!grid) return;
  var html='';
  Object.keys(AMBIENTES).forEach(function(sede){
    html+='<div style="background:var(--bg);border:1px solid var(--border);border-radius:var(--r);padding:12px">';
    html+='<div style="font-size:.72rem;font-weight:700;color:var(--green-dark);text-transform:uppercase;letter-spacing:.06em;margin-bottom:8px">'+sede+'</div>';
    AMBIENTES[sede].forEach(function(a){
      html+='<div style="font-size:.75rem;color:var(--text-2);padding:3px 0;border-bottom:1px solid var(--border)">'+a+'</div>';
    });
    html+='</div>';
  });
  grid.innerHTML=html;
}

// ── REPORTES: poblar tabla con fichasInfo ─────────────────────────────
function renderReportesFichas(filtro){
  var tbody=document.getElementById('rep-fichas-body');
  if(!tbody) return;
  var fichas=getFichasInfo();
  var enCurso=fichas.filter(function(f){return f.estado==='en curso';});

  // Update stat numbers
  var repF=document.getElementById('rep-fichas');
  if(repF) repF.textContent=enCurso.length||'—';
  var repA=document.getElementById('rep-aprendices');
  if(repA){
    var fichasDB=getFichasDB();
    var total=0;
    Object.keys(fichasDB).forEach(function(k){total+=fichasDB[k].length;});
    repA.textContent=total||'—';
  }

  if(fichas.length===0){
    tbody.innerHTML='<tr><td colspan="7" style="text-align:center;color:var(--text-3);padding:32px;font-size:.82rem">Carga el Excel de fichas en <strong>Administración</strong> para ver los datos aquí.</td></tr>';
    return;
  }

  var filtered = filtro&&filtro!=='todas' ? fichas.filter(function(f){return f.jornada.toUpperCase()===filtro.toUpperCase()&&f.estado==='en curso';}) : enCurso;
  var jc={'MAÑANA':'man','TARDE':'tar','NOCHE':'noc'};
  var rows='';
  filtered.forEach(function(f){
    var j=jc[f.jornada.trim().toUpperCase()]||'man';
    rows+='<tr>';
    rows+='<td><div class="cell-main">'+f.ficha+'</div></td>';
    rows+='<td style="font-size:.78rem">'+f.formacion.substring(0,50)+(f.formacion.length>50?'…':'')+'</td>';
    rows+='<td style="font-size:.75rem;color:var(--text-2)">'+f.nivel+'</td>';
    rows+='<td><span class="jornada '+j+'">'+f.jornada+'</span></td>';
    rows+='<td style="font-size:.75rem;color:var(--text-2)">'+f.ambiente+'</td>';
    rows+='<td style="font-size:.75rem;color:var(--text-2)">'+f.instructor+'</td>';
    rows+='<td><span class="badge ok">En curso</span></td>';
    rows+='</tr>';
  });
  tbody.innerHTML=rows||'<tr><td colspan="7" style="text-align:center;color:var(--text-3);padding:24px;font-size:.8rem">No hay fichas con esa jornada</td></tr>';

  // Barras por jornada
  var man=enCurso.filter(function(f){return f.jornada.toUpperCase()==='MAÑANA';}).length;
  var tar=enCurso.filter(function(f){return f.jornada.toUpperCase()==='TARDE';}).length;
  var noc=enCurso.filter(function(f){return f.jornada.toUpperCase()==='NOCHE';}).length;
  var tot=enCurso.length||1;
  var pm=Math.round(man/tot*100), pt=Math.round(tar/tot*100), pn=Math.round(noc/tot*100);
  setTimeout(function(){
    var bm=document.getElementById('rep-bar-man');if(bm)bm.style.width=pm+'%';
    var bt=document.getElementById('rep-bar-tar');if(bt)bt.style.width=pt+'%';
    var bn=document.getElementById('rep-bar-noc');if(bn)bn.style.width=pn+'%';
    var pm2=document.getElementById('rep-pct-man');if(pm2)pm2.textContent=man+' fichas ('+pm+'%)';
    var pt2=document.getElementById('rep-pct-tar');if(pt2)pt2.textContent=tar+' fichas ('+pt+'%)';
    var pn2=document.getElementById('rep-pct-noc');if(pn2)pn2.textContent=noc+' fichas ('+pn+'%)';
  },200);
}

function filtrarFichas(filtro, el){
  document.querySelectorAll('#view-reportes .card-actions .chip').forEach(function(c){c.classList.remove('active');});
  if(el) el.classList.add('active');
  renderReportesFichas(filtro);
}


// ══════════════════════════════════════════
//  BASE DE DATOS LOCAL
// ══════════════════════════════════════════
var DB_USERS   = 'aseoclase_users';
var DB_FICHAS  = 'aseoclase_fichas';   // lista de aprendices por ficha (del Excel de aprendices)
var DB_FICHAS_INFO = 'aseoclase_fichas_info'; // info de fichas (del Excel general SENA)
var DB_SESSION = 'aseoclase_session';

function getUsers(){ try{return JSON.parse(localStorage.getItem(DB_USERS)||'[]');}catch(e){return[];} }
function saveUsers(u){ localStorage.setItem(DB_USERS, JSON.stringify(u)); }
function getFichasDB(){ try{return JSON.parse(localStorage.getItem(DB_FICHAS)||'{}');}catch(e){return{};} }
function saveFichasDB(d){ localStorage.setItem(DB_FICHAS, JSON.stringify(d)); }
function getFichasInfo(){ try{return JSON.parse(localStorage.getItem(DB_FICHAS_INFO)||'[]');}catch(e){return[];} }
function saveFichasInfo(d){ localStorage.setItem(DB_FICHAS_INFO, JSON.stringify(d)); }
function getSession(){
  try{
    var superSes = JSON.parse(sessionStorage.getItem('aseoclase_super')||'null');
    if(superSes) return superSes;
  }catch(e){}
  try{return JSON.parse(localStorage.getItem(DB_SESSION)||'null');}catch(e){return null;}
}
function saveSession(s){ localStorage.setItem(DB_SESSION, JSON.stringify(s)); }
function clearSession(){ localStorage.removeItem(DB_SESSION); }

// ══════════════════════════════════════════
//  MI PERFIL
// ══════════════════════════════════════════
function renderPerfil(){
  var session=getSession();
  if(!session) return;
  var initials=session.name.split(' ').slice(0,2).map(function(n){return n[0]||'';}).join('').toUpperCase();
  var avatarEl=document.getElementById('perfil-avatar'); if(avatarEl) avatarEl.textContent=initials;
  var nombreEl=document.getElementById('perfil-nombre'); if(nombreEl) nombreEl.textContent=session.name;
  var rolEl=document.getElementById('perfil-rol'); if(rolEl) rolEl.textContent=rolNombres[session.rol]||session.rol;
  var docEl=document.getElementById('perfil-doc'); if(docEl) docEl.textContent=session.doc||'—';

  var fichaRow=document.getElementById('perfil-ficha-row');
  var fichaEl=document.getElementById('perfil-ficha');
  if(session.ficha){
    if(fichaRow) fichaRow.style.display='';
    if(fichaEl) fichaEl.textContent=session.ficha.replace(/-[A-Z]$/,'');
  } else {
    if(fichaRow) fichaRow.style.display='none';
  }

  var fechaEl=document.getElementById('perfil-fecha');
  if(fechaEl){
    if(session.rol==='superusuario'){
      fechaEl.textContent='Acceso por credenciales';
    } else if(session.createdAt){
      var d=new Date(session.createdAt);
      fechaEl.textContent=d.toLocaleDateString('es-CO',{day:'numeric',month:'long',year:'numeric'});
    } else {
      fechaEl.textContent='—';
    }
  }
}

// ══════════════════════════════════════════
//  CONFIGURACIÓN — cambiar contraseña
// ══════════════════════════════════════════
function resetConfigForm(){
  ['config-pass-actual','config-pass-nueva'].forEach(function(id){
    var el=document.getElementById(id); if(el){el.value='';el.type='password';}
  });
  document.querySelectorAll('#config-pass-actual, #config-pass-nueva').forEach(function(inp){
    var btn=inp.parentElement.querySelector('.pw-toggle');
    if(btn) btn.innerHTML='<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M1 12s4-7 11-7 11 7 11 7-4 7-11 7-11-7-11-7z"/><circle cx="12" cy="12" r="3"/></svg>';
  });
  ['config-error','config-ok'].forEach(function(id){
    var el=document.getElementById(id); if(el){el.classList.remove('show');el.textContent='';}
  });
  var pwStrength=document.getElementById('config-pw-strength'); if(pwStrength) pwStrength.style.display='none';
}

function cambiarPassword(){
  var session=getSession();
  if(!session){ showAuthErr('config-error','Sesión no válida.'); return; }
  var actual=document.getElementById('config-pass-actual').value;
  var nueva=document.getElementById('config-pass-nueva').value;

  if(!actual||!nueva){ showAuthErr('config-error','Completa los dos campos.'); return; }
  if(nueva.length<6){ showAuthErr('config-error','La nueva contraseña debe tener mínimo 6 caracteres.'); return; }

  if(session.rol==='superusuario'){
    if(actual!==getSuperPassActual()){ showAuthErr('config-error','La contraseña actual no es correcta.'); return; }
    setSuperPassOverride(nueva);
    showAuthOk('config-ok','Contraseña actualizada correctamente.');
    document.getElementById('config-pass-actual').value='';
    document.getElementById('config-pass-nueva').value='';
    return;
  }

  var users=getUsers();
  var idx=-1;
  for(var i=0;i<users.length;i++){
    if(String(users[i].doc).trim()===String(session.doc).trim()){ idx=i; break; }
  }
  if(idx===-1){ showAuthErr('config-error','No se encontró tu cuenta.'); return; }
  if(users[idx].pass!==btoa(actual)){ showAuthErr('config-error','La contraseña actual no es correcta.'); return; }

  users[idx].pass=btoa(nueva);
  saveUsers(users);
  showAuthOk('config-ok','Contraseña actualizada correctamente.');
  document.getElementById('config-pass-actual').value='';
  document.getElementById('config-pass-nueva').value='';
}

function buscarDocEnFichas(doc){
  var fichasDB = getFichasDB();
  var docN = String(doc).trim().toLowerCase();
  for(var ficha in fichasDB){
    var lista = fichasDB[ficha];
    for(var i=0;i<lista.length;i++){
      if(String(lista[i].doc||'').trim().toLowerCase()===docN){
        return {ficha:ficha, aprendiz:lista[i]};
      }
    }
  }
  return null;
}

// ══════════════════════════════════════════
//  AUTH TABS
// ══════════════════════════════════════════
function authTab(tab){
  ['login','register','forgot'].forEach(function(t){
    var el=document.getElementById('form-'+t);
    if(el) el.classList.toggle('hidden', t!==tab);
  });
  ['login','register'].forEach(function(t){
    var btn=document.getElementById('tab-btn-'+t);
    if(btn) btn.classList.toggle('active', t===tab);
  });
  ['login-error','reg-error','reg-ok','forgot-ok','forgot-error'].forEach(function(id){
    var el=document.getElementById(id);
    if(el){el.classList.remove('show');el.textContent='';}
  });
  document.querySelectorAll('.role-card-reg').forEach(function(c){c.classList.remove('selected');});
  var hiddenRol=document.getElementById('reg-rol-value'); if(hiddenRol) hiddenRol.value='';
  var pwStrength=document.getElementById('reg-pw-strength'); if(pwStrength) pwStrength.style.display='none';
}

function showAuthErr(id,msg){
  var el=document.getElementById(id);
  if(el){el.textContent=msg;el.classList.add('show');}
}
function showAuthOk(id,msg){
  var el=document.getElementById(id);
  if(el){el.textContent=msg;el.classList.add('show');}
}

// ══════════════════════════════════════════
//  MOSTRAR/OCULTAR CONTRASEÑA
// ══════════════════════════════════════════
function togglePwVisibility(inputId, btn){
  var input=document.getElementById(inputId);
  if(!input) return;
  var showing = input.type==='text';
  input.type = showing ? 'password' : 'text';
  btn.innerHTML = showing
    ? '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M1 12s4-7 11-7 11 7 11 7-4 7-11 7-11-7-11-7z"/><circle cx="12" cy="12" r="3"/></svg>'
    : '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M17.9 17.9A10.6 10.6 0 0112 19c-7 0-11-7-11-7a19 19 0 015-5.6M9.9 4.2A10.4 10.4 0 0112 4c7 0 11 7 11 7a19 19 0 01-2.7 3.6M14.1 14.1a3 3 0 11-4.2-4.2"/><line x1="1" y1="1" x2="23" y2="23"/></svg>';
}

// ══════════════════════════════════════════
//  GRID DE ROLES (registro)
// ══════════════════════════════════════════
function seleccionarRolReg(rol, el){
  document.querySelectorAll('.role-card-reg').forEach(function(c){c.classList.remove('selected');});
  el.classList.add('selected');
  var hidden=document.getElementById('reg-rol-value');
  if(hidden) hidden.value=rol;
  var err=document.getElementById('reg-error');
  if(err) err.classList.remove('show');
}

// ══════════════════════════════════════════
//  MEDIDOR DE FORTALEZA DE CONTRASEÑA
// ══════════════════════════════════════════
function actualizarFortalezaPass(){
  actualizarFortaleza('reg-pass','reg-pw-strength','reg-pw-fill','reg-pw-label');
}
function actualizarFortalezaPassConfig(){
  actualizarFortaleza('config-pass-nueva','config-pw-strength','config-pw-fill','config-pw-label');
}
function actualizarFortaleza(inputId, wrapId, fillId, labelId){
  var passEl=document.getElementById(inputId);
  var wrap=document.getElementById(wrapId);
  var fill=document.getElementById(fillId);
  var label=document.getElementById(labelId);
  if(!passEl||!wrap||!fill||!label) return;
  var pass=passEl.value;
  if(!pass){ wrap.style.display='none'; return; }
  wrap.style.display='flex';
  var score=0;
  if(pass.length>=6) score++;
  if(pass.length>=10) score++;
  if(/[A-Z]/.test(pass)) score++;
  if(/[0-9]/.test(pass)) score++;
  if(/[^A-Za-z0-9]/.test(pass)) score++;
  var pct=Math.min(100, score/5*100);
  var color='#DC2626', txt='Muy débil';
  if(score>=4){ color='#39A900'; txt='Fuerte'; }
  else if(score>=3){ color='#FF6600'; txt='Media'; }
  else if(score>=2){ color='#FFB347'; txt='Débil'; }
  fill.style.width=pct+'%';
  fill.style.background=color;
  label.textContent='Fortaleza: '+txt;
}

// ══════════════════════════════════════════
//  LOGIN
// ══════════════════════════════════════════
function doLogin(){
  var doc  = document.getElementById('login-doc').value.trim();
  var pass = document.getElementById('login-pass').value;
  var errEl = document.getElementById('login-error');
  if(errEl) errEl.classList.remove('show');

  if(!doc||!pass){ showAuthErr('login-error','Completa todos los campos.'); return; }

  // Acceso secreto al superusuario — no registrado, solo en código
  if(doc === SUPER_DOC && pass === getSuperPassActual()){
    var superUser = {
      id:'__super__',
      name:'Administrador SENA',
      doc: SUPER_DOC,
      ficha:'', rol:'superusuario',
      createdAt: new Date().toISOString()
    };
    // No guardar en localStorage — sesión temporal en memoria
    sessionStorage.setItem('aseoclase_super', JSON.stringify(superUser));
    iniciarApp(superUser);
    return;
  }

  var users = getUsers();
  var user  = null;
  for(var i=0;i<users.length;i++){
    if(String(users[i].doc).trim()===doc && users[i].pass===btoa(pass)){
      user=users[i]; break;
    }
  }
  if(!user){ showAuthErr('login-error','Documento o contraseña incorrectos.'); return; }
  saveSession(user);
  iniciarApp(user);
}

// ══════════════════════════════════════════
//  REGISTER — doc detecta rol automático
// ══════════════════════════════════════════
// Al escribir doc, detectar si es aprendiz
document.addEventListener('DOMContentLoaded', function(){
  var docInput = document.getElementById('reg-doc');
  if(docInput){
    docInput.addEventListener('blur', function(){
      var doc = this.value.trim();
      if(!doc) return;
      var encontrado = buscarDocEnFichas(doc);
      var rolField = document.getElementById('reg-rol-field');
      var nameInput = document.getElementById('reg-name');
      if(encontrado){
        // Es aprendiz — prellenar nombre si está disponible
        if(encontrado.aprendiz.nombre && nameInput){
          nameInput.value = encontrado.aprendiz.nombre;
        }
        if(rolField) rolField.style.display='none';
        var hiddenRol=document.getElementById('reg-rol-value'); if(hiddenRol) hiddenRol.value='';
        document.querySelectorAll('.role-card-reg').forEach(function(c){c.classList.remove('selected');});
      } else {
        // No está en lista → puede ser instructor
        if(rolField) rolField.style.display='block';
      }
    });
  }

  // Drag & drop zona
  // Drag & drop admin (múltiples archivos)
  var adz=document.getElementById('admin-drop-zone');
  if(adz){
    adz.addEventListener('dragover',function(e){
      e.preventDefault();
      adz.style.borderColor='var(--green)';
      adz.style.background='var(--green-light)';
    });
    adz.addEventListener('dragleave',function(){
      adz.style.borderColor='var(--border)';
      adz.style.background='var(--bg)';
    });
    adz.addEventListener('drop',function(e){
      e.preventDefault();
      adz.style.borderColor='var(--border)';
      adz.style.background='var(--bg)';
      if(e.dataTransfer.files.length>0){
        adminCargarMultiples({files:e.dataTransfer.files});
      }
    });
  }
});

function doRegister(){
  var doc  = document.getElementById('reg-doc').value.trim();
  var name = document.getElementById('reg-name').value.trim();
  var pass = document.getElementById('reg-pass').value;
  var rolValEl = document.getElementById('reg-rol-value');
  var rolFieldVisible = document.getElementById('reg-rol-field').style.display !== 'none';
  var rol  = rolValEl ? rolValEl.value : '';

  if(!doc||!name||!pass){ showAuthErr('reg-error','Completa todos los campos.'); return; }
  if(pass.length<6){ showAuthErr('reg-error','La contraseña debe tener mínimo 6 caracteres.'); return; }

  var users = getUsers();
  for(var i=0;i<users.length;i++){
    if(String(users[i].doc).trim()===doc){
      showAuthErr('reg-error','Ya existe una cuenta con ese documento.'); return;
    }
  }

  var ficha   = '';
  var rolFinal = '';
  var encontrado = buscarDocEnFichas(doc);

  if(encontrado){
    rolFinal = 'aprendiz';
    ficha    = encontrado.ficha;
  } else {
    if(!rol){ showAuthErr('reg-error','No encontramos tu documento en ninguna ficha. Si eres instructor, selecciona tu rol.'); return; }
    rolFinal = rol;
  }

  var newUser = {
    id: Date.now().toString(),
    name: name, doc: doc, ficha: ficha,
    rol: rolFinal, pass: btoa(pass),
    createdAt: new Date().toISOString()
  };
  users.push(newUser);
  saveUsers(users);
  registrarActividad('info', name+' — Cuenta creada', (rolNombres[rolFinal]||rolFinal)+(ficha?' · Ficha '+ficha.replace(/-[A-Z]$/,''):''), ficha);
  showAuthOk('reg-ok','¡Cuenta creada! Iniciando sesión…');
  setTimeout(function(){ saveSession(newUser); iniciarApp(newUser); }, 1000);
}

// ══════════════════════════════════════════
//  FORGOT
// ══════════════════════════════════════════
function doForgot(){
  var doc = document.getElementById('forgot-doc').value.trim();
  if(!doc){ showAuthErr('forgot-error','Ingresa tu documento.'); return; }
  var users = getUsers();
  var user = null;
  for(var i=0;i<users.length;i++){
    if(String(users[i].doc).trim()===doc){user=users[i];break;}
  }
  if(!user){ showAuthErr('forgot-error','No encontramos una cuenta con ese documento.'); return; }
  var temp = Math.random().toString(36).slice(-6).toUpperCase();
  user.pass = btoa(temp);
  saveUsers(users);
  var fe=document.getElementById('forgot-error');if(fe)fe.classList.remove('show');
  showAuthOk('forgot-ok','Contraseña temporal: '+temp+' — anótala y cámbiala al ingresar.');
}

// ══════════════════════════════════════════
//  INICIAR APP SEGÚN ROL
// ══════════════════════════════════════════
var rolNombres={'superusuario':'Administrador',
  'aprendiz':'Aprendiz',
  'vocero':'Vocero',
  'instructor-lider':'Instructor Líder',
  'instructor-transversal':'Instructor Transversal'
};
var navPerRol={
  'aprendiz':              ['inicio','lista'],
  'vocero':                ['inicio','lista','registros'],
  'instructor-transversal':['inicio','registros','lista','reportes'],
  'instructor-lider':      ['inicio','programacion','registros','lista','reportes'],
  'superusuario':          ['inicio','programacion','registros','lista','reportes','admin'],
};

window.addEventListener('DOMContentLoaded', function(){
  // Revisar sesión super (sessionStorage — se borra al cerrar el navegador)
  var superSes = null;
  try{ superSes = JSON.parse(sessionStorage.getItem('aseoclase_super')||'null'); }catch(e){}
  if(superSes){
    var authEl=document.getElementById('auth-screen');
    if(authEl) authEl.classList.remove('show');
    iniciarApp(superSes);
    return;
  }
  // Sesión normal (localStorage)
  var session = getSession();
  if(session){
    var authEl = document.getElementById('auth-screen');
    if(authEl) authEl.classList.remove('show');
    iniciarApp(session);
  }
});

// ══════════════════════════════════════════
//  SPLASH
// ══════════════════════════════════════════
function enterApp(){
  var sp = document.getElementById('splash');
  sp.classList.add('away');
  setTimeout(function(){
    sp.style.display='none';
    var authEl = document.getElementById('auth-screen');
    if(authEl) authEl.classList.add('show');
  },520);
}

// ══════════════════════════════════════════
//  NAVEGACIÓN
// ══════════════════════════════════════════
var viewTitles={inicio:'Panel',programacion:'Programación',registros:'Registros',lista:'Llamado a lista',reportes:'Reportes',admin:'Administración'};
document.querySelectorAll('.nav-link').forEach(function(link){
  link.addEventListener('click',function(){
    var v=link.dataset.view;
    document.querySelectorAll('.nav-link').forEach(function(l){l.classList.remove('active');});
    link.classList.add('active');
    document.querySelectorAll('.view').forEach(function(el){el.classList.remove('active');});
    var viewEl = document.getElementById('view-'+v);
    if(viewEl) viewEl.classList.add('active');
    var tbt=document.getElementById('tbTitle');if(tbt)tbt.textContent=viewTitles[v]||v;
    if(v==='inicio')setTimeout(function(){renderTurnoHoy();renderCumplimiento();renderActividadReciente();},80);
    if(v==='programacion')setTimeout(function(){poblarSelectsProgramacion();renderProgramacionTabla();},80);
    if(v==='reportes')setTimeout(function(){renderReportesFichas();animateProgress();},80);
    if(v==='admin')setTimeout(function(){renderAdminAmbientes();renderAdminFichas();renderBloquesPorJornada();actualizarSelectFichasAdmin();},80);
  });
});

// ══════════════════════════════════════════
//  KPIs + ANIMACIONES
// ══════════════════════════════════════════
function animateKPIs(){
  var targets=[['kpi-amb',12],['kpi-ok',9],['kpi-pend',3],['kpi-pct',75,'%']];
  targets.forEach(function(t){
    var id=t[0],val=t[1],suffix=t[2]||'';
    var el=document.getElementById(id); if(!el)return;
    var cur=0;var step=Math.ceil(val/24);
    var iv=setInterval(function(){cur=Math.min(cur+step,val);el.textContent=cur+suffix;if(cur>=val)clearInterval(iv);},35);
  });
}
function animateProgress(){
  setTimeout(function(){
    document.querySelectorAll('.prog-fill').forEach(function(el){el.style.width=(el.dataset.w||0)+'%';});
  },100);
}
function animateBars(){
  document.querySelectorAll('#barChart .bar-fill').forEach(function(b){b.style.height=b.dataset.h+'px';});
}

// ══════════════════════════════════════════
//  FILTRAR TABLA TURNO
// ══════════════════════════════════════════
function filtrarTabla(type,el){
  document.querySelectorAll('.card-actions .chip').forEach(function(c){c.classList.remove('active','orange');});
  el.classList.add('active');
  document.querySelectorAll('#turnoBody tr').forEach(function(tr){
    tr.style.display=(type==='all'||tr.dataset.st===type)?'':'none';
  });
}

// ══════════════════════════════════════════
//  PROGRAMACIÓN — Turnos de aseo (persistencia real)
// ══════════════════════════════════════════
var DB_TURNOS = 'aseoclase_turnos';
function getTurnos(){ try{return JSON.parse(localStorage.getItem(DB_TURNOS)||'[]');}catch(e){return [];} }
function saveTurnos(arr){ localStorage.setItem(DB_TURNOS, JSON.stringify(arr)); }
function hoyISO(){
  var d=new Date();
  return d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0');
}

// ¿Esta ficha le corresponde al usuario en sesión? (admin ve todas; instructores solo las suyas; aprendiz solo la propia)
function esFichaDeUsuario(fichaInfo, session){
  if(!session) return true;
  if(session.rol==='superusuario') return true;
  if(session.rol==='instructor-lider' || session.rol==='instructor-transversal'){
    return String(fichaInfo.instructor||'').trim().toLowerCase() === String(session.name||'').trim().toLowerCase();
  }
  if(session.rol==='aprendiz'){
    return String(fichaInfo.ficha||'').trim() === String(session.ficha||'').trim();
  }
  return true;
}

// Llenar los selects de Ambiente y Ficha con datos reales (ambientes fijos del centro + fichas en curso del instructor)
function poblarSelectsProgramacion(){
  var selAmb=document.getElementById('f-amb');
  if(selAmb && selAmb.options.length<=1){
    var html='<option value="">Seleccionar ambiente…</option>';
    Object.keys(AMBIENTES).forEach(function(sede){
      html+='<optgroup label="'+sede+'">';
      AMBIENTES[sede].forEach(function(a){ html+='<option>'+a+'</option>'; });
      html+='</optgroup>';
    });
    selAmb.innerHTML=html;
  }
  var selFich=document.getElementById('f-fich');
  if(selFich){
    var session=getSession();
    var fichas=getFichasInfo().filter(function(f){return f.estado==='en curso';});
    fichas=fichas.filter(function(f){return esFichaDeUsuario(f, session);});
    var html2='<option value="">Seleccionar ficha…</option>';
    fichas.forEach(function(f){
      html2+='<option>'+f.ficha.replace(/-[A-Z]$/,'')+'</option>';
    });
    selFich.innerHTML=html2;
  }
  var fFecha=document.getElementById('f-fecha');
  if(fFecha && !fFecha.value) fFecha.value=hoyISO();
}

// Tabla "Asignaciones del día" (vista Programación) — solo las del instructor en sesión (admin ve todas)
function renderProgramacionTabla(){
  var tbody=document.getElementById('progBody');
  if(!tbody) return;
  var session=getSession();
  var turnos=getTurnos().filter(function(t){ return esFichaDeUsuarioTurno(t, session); });
  turnos.sort(function(a,b){ return (a.fecha<b.fecha)?1:-1; });

  if(turnos.length===0){
    tbody.innerHTML='<tr><td colspan="6" style="text-align:center;padding:24px;color:var(--text-3);font-size:.82rem">'
      +'Aún no hay tareas de aseo asignadas. Usa el formulario de arriba para crear la primera.</td></tr>';
  } else {
    tbody.innerHTML = turnos.map(function(t){
      var jc={'Mañana':'man','Tarde':'tar','Noche':'noc'}[t.jornada]||'man';
      var badge = t.estado==='completado'
        ? '<span class="badge ok">Completado</span>'
        : '<span class="badge pend">Pendiente</span>';
      var accion = t.estado==='completado'
        ? ''
        : '<button class="chip" onclick="marcarOk(\''+t.id+'\')" style="font-size:.68rem">Marcar OK</button>';
      return '<tr><td><div class="cell-main">'+t.ambiente+'</div><div class="cell-sub">'+(t.fecha||'')+'</div></td>'
        +'<td>'+t.responsable+'</td><td>'+(t.ficha||'—')+'</td>'
        +'<td><span class="jornada '+jc+'">'+t.jornada+'</span></td>'
        +'<td>'+badge+'</td><td>'+accion+'</td></tr>';
    }).join('');
  }

  var pendCount = turnos.filter(function(t){return t.estado!=='completado';}).length;
  var chip=document.getElementById('prog-pend-count');
  if(chip){
    if(pendCount>0){ chip.style.display=''; chip.textContent=pendCount+' pendientes'; }
    else{ chip.style.display='none'; }
  }
}

// Igual que esFichaDeUsuario pero recibe un turno (tiene .ficha, no el objeto completo de ficha)
function esFichaDeUsuarioTurno(turno, session){
  if(!session) return true;
  if(session.rol==='superusuario') return true;
  if(session.rol==='instructor-lider' || session.rol==='instructor-transversal'){
    var fichas=getFichasInfo();
    var fi=fichas.find(function(f){ return f.ficha.replace(/-[A-Z]$/,'')===String(turno.ficha||'').trim(); });
    if(!fi) return false;
    return String(fi.instructor||'').trim().toLowerCase() === String(session.name||'').trim().toLowerCase();
  }
  if(session.rol==='aprendiz'){
    return String(turno.ficha||'').trim() === String(session.ficha||'').trim();
  }
  return true;
}

// Tabla "Turno de hoy" (Panel) — solo hoy, filtrado por instructor/aprendiz en sesión
function renderTurnoHoy(){
  var tbody=document.getElementById('turnoBody');
  if(!tbody) return;
  var session=getSession();
  var hoy=hoyISO();
  var turnos=getTurnos().filter(function(t){ return t.fecha===hoy; });
  turnos=turnos.filter(function(t){ return esFichaDeUsuarioTurno(t, session); });

  if(turnos.length===0){
    tbody.innerHTML='<tr><td colspan="4" style="text-align:center;padding:24px;color:var(--text-3);font-size:.82rem">'
      +'Aún no hay tareas de aseo programadas para hoy. Un Instructor Líder puede crearlas desde Programación.</td></tr>';
    return;
  }
  tbody.innerHTML = turnos.map(function(t){
    var jc={'Mañana':'man','Tarde':'tar','Noche':'noc'}[t.jornada]||'man';
    var st = t.estado==='completado' ? 'ok' : 'pend';
    var badge = t.estado==='completado'
      ? '<span class="badge ok">Completado</span>'
      : '<span class="badge pend">Pendiente</span>';
    return '<tr data-st="'+st+'"><td><div class="cell-main">'+t.ambiente+'</div><div class="cell-sub">Ficha '+(t.ficha||'—')+'</div></td>'
      +'<td>'+t.responsable+'</td><td><span class="jornada '+jc+'">'+t.jornada+'</span></td><td>'+badge+'</td></tr>';
  }).join('');
}

// Widget "Cumplimiento por ficha" — % de turnos completados por ficha, solo las fichas del instructor en sesión
function renderCumplimiento(){
  var cont=document.getElementById('cumplimiento-body');
  if(!cont) return;
  var titleEl=document.getElementById('cumplimiento-title');
  if(titleEl){
    var meses=['Enero','Febrero','Marzo','Abril','Mayo','Junio','Julio','Agosto','Septiembre','Octubre','Noviembre','Diciembre'];
    var now=new Date();
    titleEl.textContent='Cumplimiento por ficha — '+meses[now.getMonth()]+' '+now.getFullYear();
  }

  var session=getSession();
  var fichas=getFichasInfo().filter(function(f){return f.estado==='en curso';});
  fichas=fichas.filter(function(f){return esFichaDeUsuario(f, session);});
  var turnos=getTurnos();

  var datos = fichas.map(function(f){
    var numFicha=f.ficha.replace(/-[A-Z]$/,'');
    var propios=turnos.filter(function(t){ return String(t.ficha||'').trim()===numFicha; });
    var completados=propios.filter(function(t){return t.estado==='completado';}).length;
    var pct = propios.length ? Math.round(completados/propios.length*100) : null;
    return {ficha:numFicha, pct:pct, total:propios.length};
  }).filter(function(d){ return d.total>0; });

  if(datos.length===0){
    cont.innerHTML='<div style="text-align:center;padding:16px;color:var(--text-3);font-size:.82rem">'
      +'Aún no hay datos de cumplimiento. Se calculan automáticamente cuando el Instructor Líder registra turnos de aseo en Programación.</div>';
    return;
  }

  cont.innerHTML = datos.map(function(d){
    var color = d.pct>=80 ? 'var(--green)' : 'var(--orange)';
    var fillClass = d.pct>=80 ? '' : 'orange';
    return '<div><div style="display:flex;justify-content:space-between;margin-bottom:4px">'
      +'<span style="font-size:.8rem;font-weight:500">Ficha '+d.ficha+'</span>'
      +'<span style="font-size:.78rem;color:'+color+';font-weight:600">'+d.pct+'%</span></div>'
      +'<div class="prog"><div class="prog-fill '+fillClass+'" data-w="'+d.pct+'" style="width:'+d.pct+'%"></div></div></div>';
  }).join('');
}

// ══════════════════════════════════════════
//  ACTIVIDAD RECIENTE (Panel)
// ══════════════════════════════════════════
var DB_ACTIVIDAD = 'aseoclase_actividad';
function getActividad(){ try{return JSON.parse(localStorage.getItem(DB_ACTIVIDAD)||'[]');}catch(e){return [];} }
function saveActividad(arr){ localStorage.setItem(DB_ACTIVIDAD, JSON.stringify(arr)); }
function registrarActividad(tipo, titulo, sub, ficha){
  var arr = getActividad();
  arr.unshift({ id:'a'+Date.now()+Math.random().toString(36).slice(2,6), tipo:tipo, titulo:titulo, sub:sub||'', ficha:ficha||'', ts:Date.now() });
  if(arr.length>50) arr = arr.slice(0,50);
  saveActividad(arr);
}
function tiempoRelativo(ts){
  var min = Math.floor((Date.now()-ts)/60000);
  if(min<1) return 'ahora';
  if(min<60) return min+' min';
  var h = Math.floor(min/60), restMin = min%60;
  if(h<24) return h+'h'+(restMin>0?' '+restMin+'m':'');
  return Math.floor(h/24)+'d';
}
function renderActividadReciente(){
  var cont=document.getElementById('actividad-reciente-body');
  if(!cont) return;
  var session=getSession();
  var eventos=getActividad().filter(function(e){
    if(!session || session.rol==='superusuario' || !e.ficha) return true;
    if(session.rol==='instructor-lider' || session.rol==='instructor-transversal'){
      var fichas=getFichasInfo();
      var fi=fichas.find(function(f){return f.ficha.replace(/-[A-Z]$/,'')===String(e.ficha).trim();});
      return fi ? String(fi.instructor||'').trim().toLowerCase()===String(session.name||'').trim().toLowerCase() : true;
    }
    if(session.rol==='aprendiz') return String(e.ficha).trim()===String(session.ficha||'').trim();
    return true;
  }).slice(0,8);

  if(eventos.length===0){
    cont.innerHTML='<div style="padding:24px;text-align:center;font-size:.8rem;color:var(--text-3)">Aún no hay actividad registrada.</div>';
    return;
  }
  var iconos = {
    ok:'<div class="act-icon green"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" width="13" height="13"><path d="M9 11l3 3L22 4"/></svg></div>',
    info:'<div class="act-icon green"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" width="13" height="13"><circle cx="12" cy="12" r="10"/><path d="M12 8v4l3 2"/></svg></div>',
    warn:'<div class="act-icon orange"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" width="13" height="13"><circle cx="12" cy="12" r="10"/><line x1="12" y1="8" x2="12" y2="12"/><line x1="12" y1="16" x2="12.01" y2="16"/></svg></div>'
  };
  cont.innerHTML = eventos.map(function(e){
    return '<div class="activity-item">'+(iconos[e.tipo]||iconos.info)
      +'<div class="act-body"><strong>'+e.titulo+'</strong><span>'+e.sub+'</span></div>'
      +'<div class="act-time">'+tiempoRelativo(e.ts)+'</div></div>';
  }).join('');
}

function guardar(){
  var a=document.getElementById('f-amb').value;
  var r=document.getElementById('f-resp').value.trim();
  if(!a||!r){toast('Completa el aula y el responsable','warn');return;}
  var f=document.getElementById('f-fich').value||'';
  var h=document.getElementById('f-hora').value||'Mañana';
  var fecha=document.getElementById('f-fecha').value||hoyISO();
  var turnoTipo=document.getElementById('f-turno').value||'Mañana';
  var obs=document.getElementById('f-obs').value.trim();

  var turnos=getTurnos();
  turnos.push({
    id:'t'+Date.now()+Math.random().toString(36).slice(2,7),
    ambiente:a, ficha:f, responsable:r, jornada:h, fecha:fecha, turno:turnoTipo, obs:obs,
    estado:'pendiente'
  });
  saveTurnos(turnos);
  registrarActividad('info', a+' — Turno asignado', r+' · Ficha '+(f||'—')+' · Jornada '+h, f);

  toast('Asignación guardada');
  limpiar();
  renderProgramacionTabla();
  renderTurnoHoy();
  renderCumplimiento();
  renderActividadReciente();
}
function limpiar(){
  ['f-amb','f-fich','f-resp','f-turno'].forEach(function(id){var el=document.getElementById(id);if(el)el.value='';});
  var fh=document.getElementById('f-hora');if(fh)fh.value='Mañana';
  var fo=document.getElementById('f-obs');if(fo)fo.value='';
  var ff=document.getElementById('f-fecha');if(ff)ff.value=hoyISO();
}
function marcarOk(id){
  var turnos=getTurnos();
  var t=turnos.find(function(x){return x.id===id;});
  if(!t) return;
  t.estado='completado';
  saveTurnos(turnos);
  registrarActividad('ok', t.ambiente+' — Tarea completada', t.responsable+' · Ficha '+(t.ficha||'—')+' · Jornada '+t.jornada, t.ficha);
  toast('Tarea marcada como completada');
  renderProgramacionTabla();
  renderTurnoHoy();
  renderCumplimiento();
  renderActividadReciente();
}

// ══════════════════════════════════════════
//  LLAMADO A LISTA — Lee Excel real del SENA
// ══════════════════════════════════════════
var aprendices = [];

// Columnas esperadas en el Excel de aprendices del SENA:
// Puede venir como: Nombre, Documento/Identificación, Ficha, Jornada, etc.
// También soporta el formato general de fichas del centro.

function cargarExcel(input){
  var file = input.files[0];
  if(!file) return;
  var statusEl = document.getElementById('excel-status');
  if(statusEl) statusEl.textContent = 'Leyendo archivo…';

  var reader = new FileReader();
  reader.onload = function(e){
    try{
      var rows = [];
      var meta = { ficha:'', programa:'', competencia:'', instructor:'', ambiente:'', jornada:'NOCHE' };

      if(file.name.toLowerCase().endsWith('.csv')){
        // CSV simple: Nombre,Documento,Jornada
        var text = e.target.result;
        var lines = text.split('\n').filter(function(l){return l.trim();});
        var start = (lines[0]&&lines[0].toLowerCase().includes('nombre')) ? 1 : 0;
        for(var i=start;i<lines.length;i++){
          var cols = lines[i].split(/[,;]/).map(function(c){return c.trim().replace(/^"|"$/g,'');});
          if(cols[0]) rows.push({nombre:cols[0], doc:String(cols[1]||''), turno:cols[2]||'Noche'});
        }
      } else {
        // XLSX — formato planilla SENA
        var data = new Uint8Array(e.target.result);
        var wb   = XLSX.read(data, {type:'array', cellDates:true});
        var ws   = wb.Sheets[wb.SheetNames[0]];
        var json = XLSX.utils.sheet_to_json(ws, {header:1, defval:null, raw:false});

        // Leer metadatos del encabezado
        for(var r=0;r<Math.min(10,json.length);r++){
          var row = json[r];
          if(!row) continue;
          var r0 = String(row[0]||'').toLowerCase();
          var r1 = String(row[1]||'');

          if(r0.includes('programa'))    meta.programa   = r1;
          if(r0.includes('competencia')) meta.competencia = r1;
          if(r0.includes('instructor'))  meta.instructor  = r1;

          // Número de ficha — buscar en toda la fila
          for(var c=0;c<row.length;c++){
            var cell = String(row[c]||'');
            if(cell.toLowerCase().includes('ficha') && row[c+1]){
              meta.ficha = String(row[c+1]).trim();
            }
            if(cell.toLowerCase().includes('ambiente') && row[c+1]){
              meta.ambiente = String(row[c+1]).trim();
            }
          }
        }

        // Encontrar fila de encabezados (donde dice NOMBRES / APELLIDOS)
        var headerRow = -1;
        var colNombres=-1, colApellidos=-1, colDoc=-1;
        for(var r=0;r<Math.min(15,json.length);r++){
          var row=json[r]; if(!row) continue;
          for(var c=0;c<row.length;c++){
            var cell=String(row[c]||'').trim().toUpperCase();
            if(cell==='NOMBRES')   { colNombres=c;   headerRow=r; }
            if(cell==='APELLIDOS') { colApellidos=c; headerRow=r; }
            if(cell==='NUMERO DOC'||cell==='NUMERO DOCUMENTO'||cell==='NUMERO_DOC') colDoc=c;
          }
          if(headerRow===r && colNombres>=0) break;
        }

        // Si no encontró NUMERO DOC en encabezado, buscarlo en misma fila
        if(colDoc<0 && headerRow>=0){
          var hrow=json[headerRow];
          for(var c=0;c<hrow.length;c++){
            var cell=String(hrow[c]||'').trim().toUpperCase();
            if(cell.includes('DOC')&&cell.includes('NUMERO')) colDoc=c;
            else if(cell==='NUMERO DOC') colDoc=c;
          }
        }

        // Si encontró encabezado, leer aprendices desde la siguiente fila
        if(headerRow>=0 && colNombres>=0){
          for(var r=headerRow+1;r<json.length;r++){
            var row=json[r]; if(!row) continue;
            var nom  = String(row[colNombres]||'').trim();
            var ape  = colApellidos>=0 ? String(row[colApellidos]||'').trim() : '';
            var doc  = colDoc>=0 ? String(row[colDoc]||'').trim() : '';
            if(!nom || nom==='' || nom==='null') continue;
            // Ignorar filas de totales o sumatorias
            if(nom.toLowerCase().includes('total')||nom.toLowerCase().includes('suma')) continue;
            var nombreCompleto = (nom+' '+ape).trim();
            rows.push({
              nombre: nombreCompleto,
              doc:    doc.replace(/\.0$/,''), // quitar .0 si viene como float
              turno:  meta.jornada || 'Noche'
            });
          }
        }

        // Guardar meta en la ficha seleccionada
        var fichaSelect = document.getElementById('ficha-select');
        if(fichaSelect && !fichaSelect.value && meta.ficha){
          // Intentar seleccionar automáticamente
          var fichaNum = meta.ficha.replace(/-[A-Z]$/,'');
          for(var i=0;i<fichaSelect.options.length;i++){
            if(fichaSelect.options[i].value===fichaNum){
              fichaSelect.value=fichaNum; break;
            }
          }
        }
      }

      if(rows.length===0){
        if(statusEl) statusEl.textContent='No se encontraron aprendices en el archivo.';
        toast('No se encontraron aprendices válidos','warn');
        return;
      }
      cargarAprendices(rows, file.name);
    } catch(err){
      console.error(err);
      if(statusEl) statusEl.textContent='Error: '+err.message;
      toast('Error al leer el archivo','warn');
    }
  };

  if(file.name.toLowerCase().endsWith('.csv')) reader.readAsText(file,'UTF-8');
  else reader.readAsArrayBuffer(file);
}

function cargarAprendices(lista, filename){
  aprendices = lista.map(function(a){ return Object.assign({},a,{asistencia:'P'}); });

  var fichaSelect = document.getElementById('ficha-select');
  var ficha = fichaSelect ? fichaSelect.value : '';

  // Guardar en DB para que aprendices puedan registrarse
  if(ficha){
    var fichasDB = getFichasDB();
    fichasDB[ficha] = lista;
    saveFichasDB(fichasDB);
  }

  // Mostrar info de la ficha desde la DB general si existe
  var fichasInfo = getFichasInfo();
  var fichaInfo  = null;
  for(var i=0;i<fichasInfo.length;i++){
    if(String(fichasInfo[i].ficha).replace(/-[A-Z]$/,'')===ficha){ fichaInfo=fichasInfo[i]; break; }
  }

  var badge = document.getElementById('lista-ficha-badge');
  if(badge) badge.textContent = ficha ? 'Ficha '+ficha : '';

  // Info extra de la ficha
  var fichaInfoEl = document.getElementById('ficha-info-box');
  if(fichaInfoEl){
    if(fichaInfo){
      fichaInfoEl.style.display='block';
      fichaInfoEl.innerHTML =
        '<strong>'+fichaInfo.formacion+'</strong> · '+fichaInfo.nivel+
        '<br/>'+fichaInfo.jornada+' · '+fichaInfo.ambiente+
        '<br/>Instructor: '+fichaInfo.instructor+' · Estado: '+fichaInfo.estado;
    } else {
      fichaInfoEl.style.display='none';
    }
  }

  var statusEl = document.getElementById('excel-status');
  if(statusEl) statusEl.textContent = '✓ '+lista.length+' aprendices cargados desde "'+filename+'"';

  var ls=document.getElementById('lista-stats');if(ls)ls.style.display='grid';
  var lt=document.getElementById('lista-tabla-card');if(lt)lt.style.display='block';
  renderLista();
  actualizarStats();
  toast(''+lista.length+' aprendices cargados correctamente ✓');
}

// ── TAMBIÉN cargar Excel de fichas del SENA (el general) ─────────────
function cargarExcelFichas(input){
  var file = input.files[0]; if(!file) return;
  var reader = new FileReader();
  reader.onload = function(e){
    try{
      var data = new Uint8Array(e.target.result);
      var wb   = XLSX.read(data, {type:'array'});
      var ws   = wb.Sheets[wb.SheetNames[0]];
      var json = XLSX.utils.sheet_to_json(ws, {header:1, defval:''});

      // Columnas del Excel del SENA:
      // Número de Ficha | Nombre Formación | Nivel | Horario | Municipio | Ambiente | Jornada | F.Inicio | F.Fin | F.Fin Lectiva | Instructor Líder | Estado
      var startRow = 0;
      for(var r=0;r<5;r++){
        var row = json[r];
        if(row && String(row[0]).toLowerCase().includes('ficha')){ startRow=r+1; break; }
        if(row && String(row[0]).toLowerCase().includes('número')){ startRow=r+1; break; }
      }

      var fichasInfo = [];
      for(var i=startRow;i<json.length;i++){
        var row=json[i];
        if(!row[0]) continue;
        fichasInfo.push({
          ficha:       String(row[0]||'').trim(),
          formacion:   String(row[1]||'').trim(),
          nivel:       String(row[2]||'').trim(),
          horario:     String(row[3]||'').trim(),
          municipio:   String(row[4]||'').trim(),
          ambiente:    String(row[5]||'').trim(),
          jornada:     String(row[6]||'').trim(),
          fechaInicio: String(row[7]||'').trim(),
          fechaFin:    String(row[8]||'').trim(),
          instructor:  String(row[10]||'').trim(),
          estado:      String(row[11]||'').trim()
        });
      }
      saveFichasInfo(fichasInfo);

      // Poblar el select de fichas dinámicamente
      var sel = document.getElementById('ficha-select');
      if(sel){
        sel.innerHTML = '<option value="">Seleccionar ficha…</option>';
        fichasInfo.forEach(function(f){
          if(f.estado==='en curso'){
            var opt = document.createElement('option');
            opt.value = f.ficha.replace(/-[A-Z]$/,'');
            opt.textContent = f.ficha+' — '+f.formacion.substring(0,40)+(f.formacion.length>40?'…':'');
            sel.appendChild(opt);
          }
        });
      }
      toast(''+fichasInfo.length+' fichas del SENA cargadas ✓');
    } catch(err){
      console.error(err);
      toast('Error al leer el Excel de fichas','warn');
    }
  };
  reader.readAsArrayBuffer(file);
}

function renderLista(){
  var tbody = document.getElementById('lista-body');
  if(!tbody) return;
  var jornClase={'MAÑANA':'man','Mañana':'man','TARDE':'tar','Tarde':'tar','NOCHE':'noc','Noche':'noc'};
  var rows='';
  aprendices.forEach(function(a,i){
    var jc = jornClase[a.turno]||'man';
    var num = (i+1).toString().padStart(3,'0');
    var clsP=a.asistencia==='P'?'act-p':'';
    var clsA=a.asistencia==='A'?'act-a':'';
    var clsT=a.asistencia==='T'?'act-t':'';
    rows+='<tr>';
    rows+='<td style="color:var(--text-3);font-size:.72rem">'+num+'</td>';
    rows+='<td><div class="cell-main">'+a.nombre+'</div>'+(a.doc?'<div class="cell-sub">'+a.doc+'</div>':'')+'</td>';
    rows+='<td><span class="jornada '+jc+'">'+a.turno+'</span></td>';
    rows+='<td><div style="display:flex;gap:6px">';
    rows+='<button onclick="setAsist('+i+',&quot;P&quot;)" class="btn-asist '+clsP+'" title="Presente">P</button>';
    rows+='<button onclick="setAsist('+i+',&quot;A&quot;)" class="btn-asist '+clsA+'" title="Ausente">A</button>';
    rows+='<button onclick="setAsist('+i+',&quot;T&quot;)" class="btn-asist '+clsT+'" title="Tarde">T</button>';
    rows+='</div></td>';
    rows+='</tr>';
  });
  tbody.innerHTML = rows;
}

function setAsist(i,val){
  if(aprendices[i]) aprendices[i].asistencia=val;
  renderLista();
  actualizarStats();
}
function actualizarStats(){
  var total=aprendices.length;
  var pres=aprendices.filter(function(a){return a.asistencia==='P';}).length;
  var aus=aprendices.filter(function(a){return a.asistencia==='A';}).length;
  var pct=total>0?Math.round(pres/total*100):0;
  ['st-total','st-pres','st-aus','st-pct'].forEach(function(id,i){
    var el=document.getElementById(id);
    if(el) el.textContent=[total,pres,aus,pct+'%'][i];
  });
}
function marcarTodos(val){
  aprendices.forEach(function(a){a.asistencia=val;});
  renderLista();
  actualizarStats();
  toast('Todos marcados');
}
function exportarLista(){
  if(!aprendices.length){toast('No hay datos','warn');return;}
  var ficha=document.getElementById('ficha-select')?document.getElementById('ficha-select').value:'';
  var csv='N\u00b0,Nombre,Documento,Jornada,Asistencia\n';
  aprendices.forEach(function(a,i){
    csv+=(i+1)+','+a.nombre+','+a.doc+','+a.turno+','+a.asistencia+'\n';
  });
  var blob=new Blob([csv],{type:'text/csv;charset=utf-8;'});
  var url=URL.createObjectURL(blob);
  var link=document.createElement('a');
  link.href=url; link.download='lista_'+ficha+'_'+new Date().toISOString().slice(0,10)+'.csv';
  link.click(); URL.revokeObjectURL(url);
  toast('Lista exportada');
}

// ══════════════════════════════════════════
//  CERRAR SESIÓN
// ══════════════════════════════════════════
function cerrarSesion(){
  clearSession();
  sessionStorage.removeItem('aseoclase_super');
  closeOverlay('cerrarSesion');
  var appEl2=document.getElementById('app');if(appEl2)appEl2.classList.remove('on');
  var authEl=document.getElementById('auth-screen');
  if(authEl) authEl.classList.add('show');
  authTab('login');
  var d=document.getElementById('login-doc'); if(d) d.value='';
  var p=document.getElementById('login-pass'); if(p) p.value='';
}

// ══════════════════════════════════════════
//  TOAST
// ══════════════════════════════════════════
var toastTimer;
function toast(msg,type){
  type=type||'ok';
  var el=document.getElementById('toast');
  el.className='toast '+type;
  var tm=document.getElementById('toastMsg');if(tm)tm.textContent=msg;
  el.classList.add('show');
  clearTimeout(toastTimer);
  toastTimer=setTimeout(function(){el.classList.remove('show');},3500);
}

// ══════════════════════════════════════════
//  MODALES
// ══════════════════════════════════════════
function openOverlay(id){
  var el=document.getElementById(id+'-overlay');
  if(el) el.classList.add('open');
  if(id==='notifs') actualizarNotificaciones();
  if(id==='perfil') renderPerfil();
  if(id==='config') resetConfigForm();
}
function closeOverlay(id){var el=document.getElementById(id+'-overlay');if(el)el.classList.remove('open');}
document.addEventListener('keydown',function(e){
  if(e.key==='Escape'){
    document.querySelectorAll('.overlay.open').forEach(function(o){o.classList.remove('open');});
    closeUserMenu();
  }
});
function toggleUserMenu(){var el=document.getElementById('userDropdown');if(el)el.classList.toggle('open');}
function closeUserMenu(){var el=document.getElementById('userDropdown');if(el)el.classList.remove('open');}
document.addEventListener('click',function(e){
  if(!e.target.closest('#tbUserBtn')&&!e.target.closest('#userDropdown'))closeUserMenu();
  if(!e.target.closest('#tbSearchWrap')&&!e.target.closest('#searchDropdown'))cerrarDropdownBusqueda();
});

// ══════════════════════════════════════════
//  BÚSQUEDA
// ══════════════════════════════════════════
function buscarGlobal(q){
  var clear=document.getElementById('searchClear');
  if(clear) clear.style.display=q?'block':'none';
  if(!q){cerrarDropdownBusqueda();return;}
  var dd=document.getElementById('searchDropdown');
  var fichasInfo=getFichasInfo();
  var results=[];
  var ql=q.toLowerCase();
  fichasInfo.filter(function(f){
    return f.ficha.toLowerCase().includes(ql)||f.formacion.toLowerCase().includes(ql)||f.instructor.toLowerCase().includes(ql);
  }).slice(0,6).forEach(function(f){
    results.push({
      icon:f.estado==='en curso'?'ok':'pend',
      nombre:'Ficha '+f.ficha,
      sub:f.formacion.substring(0,50)+' · '+f.jornada
    });
  });
  if(!results.length){
    dd.innerHTML='<div class="sd-empty">Sin resultados para "'+q+'"</div>';
  } else {
    var out='';
    results.forEach(function(r){
      var cls=r.icon==='pend'?'orange':'';
      out+='<div class="sd-item">';
      out+='<div class="sd-item-icon '+cls+'"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M14 2H6a2 2 0 00-2 2v16a2 2 0 002 2h12a2 2 0 002-2V8z"/><polyline points="14 2 14 8 20 8"/></svg></div>';
      out+='<div class="sd-item-txt"><strong>'+r.nombre+'</strong><span>'+r.sub+'</span></div></div>';
    });
    dd.innerHTML=out;
  }
  dd.classList.add('open');
}
function mostrarResultados(){var q=document.getElementById('tbSearchInput').value;if(q)buscarGlobal(q);}
function cerrarDropdownBusqueda(){var dd=document.getElementById('searchDropdown');if(dd)dd.classList.remove('open');}
function limpiarBusqueda(){
  var i=document.getElementById('tbSearchInput');if(i)i.value='';
  var c=document.getElementById('searchClear');if(c)c.style.display='none';
  cerrarDropdownBusqueda();
}
function irA(view){
  limpiarBusqueda();
  var navEl=document.querySelector('.nav-link[data-view="'+view+'"]');
  if(navEl)navEl.click();
}

// ══════════════════════════════════════════
//  RELOJ
// ══════════════════════════════════════════
function actualizarFechaHora(){
  var el=document.getElementById('tbDate'); if(!el)return;
  var now=new Date();
  var dias=['Domingo','Lunes','Martes','Miércoles','Jueves','Viernes','Sábado'];
  var meses=['Ene','Feb','Mar','Abr','May','Jun','Jul','Ago','Sep','Oct','Nov','Dic'];
  var hh=now.getHours().toString().padStart(2,'0');
  var mm=now.getMinutes().toString().padStart(2,'0');
  var ss=now.getSeconds().toString().padStart(2,'0');
  el.innerHTML=dias[now.getDay()]+' '+now.getDate()+' '+meses[now.getMonth()]+' '+now.getFullYear()
    +' &nbsp;·&nbsp; <span style="font-variant-numeric:tabular-nums;color:var(--green-dark);font-weight:600">'+hh+':'+mm+':'+ss+'</span>';
}
actualizarFechaHora();
setInterval(actualizarFechaHora,1000);