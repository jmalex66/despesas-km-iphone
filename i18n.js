// Tradução PT -> ES. A língua segue a do telemóvel (espanhol -> ES; resto -> PT), ou a escolhida em Definições.
const I18N = (() => {
  let pref = 'auto';
  try { pref = localStorage.getItem('idioma') || 'auto'; } catch (_) {}
  const sys = (navigator.languages && navigator.languages[0]) || navigator.language || 'pt';
  const lang = pref === 'auto' ? (/^es\b/i.test(sys) ? 'es' : 'pt') : pref;
  document.documentElement.lang = lang;

  const ES = {
    // Login
    'Entre com a sua conta Microsoft da empresa. As despesas, fotos e relatórios ficam guardados no seu OneDrive.': 'Inicie sesión con su cuenta Microsoft de la empresa. Los gastos, fotos e informes se guardan en su OneDrive.',
    'Entrar com Microsoft': 'Iniciar sesión con Microsoft',
    'Usar sem conta (modo local)': 'Usar sin cuenta (modo local)',
    'A ligação à conta Microsoft da empresa ainda não está ativa nesta versão. Pode usar a app em modo local: os dados ficam no telemóvel e os relatórios são enviados pelo Outlook do telemóvel.': 'La conexión con la cuenta Microsoft de la empresa aún no está activa en esta versión. Puede usar la app en modo local: los datos se quedan en el móvil y los informes se envían con el Outlook del móvil.',
    'Despesas & Km': 'Gastos y Km',
    // Cabeçalho / separadores
    'Despesas': 'Gastos', 'Km': 'Km', 'Relatório': 'Informe', 'Definições': 'Ajustes', 'Mapa de km': 'Hoja de km',
    'Mês anterior': 'Mes anterior', 'Mês seguinte': 'Mes siguiente',
    '📱 Modo local — dados guardados neste telemóvel': '📱 Modo local — datos guardados en este móvil',
    'A sincronizar…': 'Sincronizando…', '☁ Sincronizado com o OneDrive': '☁ Sincronizado con OneDrive',
    '{n} alteração(ões) por enviar': '{n} cambio(s) pendiente(s)', 'Sem ligação': 'Sin conexión', 'tocar para tentar': 'tocar para reintentar',
    // Despesas
    '📷 Fotografar talão': '📷 Fotografiar ticket', '📁 Ficheiro': '📁 Archivo', 'Total do mês': 'Total del mes',
    '+ Despesa sem foto': '+ Gasto sin foto', '{n} despesa': '{n} gasto', '{n} despesas': '{n} gastos', ' · máx. 27 na folha!': ' · ¡máx. 27 en la hoja!',
    'Ainda sem despesas em {mes}.': 'Aún no hay gastos en {mes}.', 'Toque em “Fotografar talão”.': 'Toque en «Fotografiar ticket».',
    'data de {mes}': 'fecha de {mes}',
    // Km
    'Km do mês': 'Km del mes', '+ Linha': '+ Línea', 'Repor semanas do mês': 'Restablecer semanas del mes',
    'Semana {n}': 'Semana {n}', 'De': 'Desde', 'A': 'Hasta', 'Localização': 'Ubicación', 'Km início': 'Km inicio', 'Km fim': 'Km fin',
    'ex.: Lisboa - Cascais - Sintra': 'ej.: Madrid - Alcorcón - Getafe', ' (auto)': ' (auto)', 'Sem linhas.': 'Sin líneas.',
    '{a} de {b} semanas': '{a} de {b} semanas',
    'Remover a semana {n}?': '¿Eliminar la semana {n}?', 'Remover': 'Eliminar',
    'Substituir as linhas deste mês pelas semanas de {mes}? Os km introduzidos serão perdidos.': '¿Sustituir las líneas de este mes por las semanas de {mes}? Se perderán los km introducidos.',
    'Repor': 'Restablecer',
    // Relatório
    'Total a pagar': 'Total a pagar', 'Km percorridos': 'Km recorridos', '📈 Estatísticas do mês': '📈 Estadísticas del mes',
    '📤 Partilhar ficheiros (WhatsApp, email…)': '📤 Compartir archivos (WhatsApp, email…)',
    '💾 Guardar ficheiros no telemóvel': '💾 Guardar archivos en el móvil',
    'Gera o Excel de despesas, o Excel de km e o PDF dos talões.': 'Genera el Excel de gastos, el Excel de km y el PDF de los tickets.',
    '✉️ Enviar pelo Outlook': '✉️ Enviar por Outlook',
    'Abre o Outlook do telemóvel com o assunto, a mensagem e os 3 anexos. Escolha': 'Abre el Outlook del móvil con el asunto, el mensaje y los 3 adjuntos. Elija',
    'na lista e cole o destinatário (': 'en la lista y pegue el destinatario (', ') no campo "Para".': ') en el campo «Para».',
    '(defina em Definições)': '(defínalo en Ajustes)',
    '✉️ Enviar relatório (Outlook)': '✉️ Enviar informe (Outlook)', 'Para': 'Para', 'Assunto': 'Asunto', 'Mensagem': 'Mensaje',
    'Anexos: Excel de despesas, Excel de km e PDF dos talões. Os ficheiros ficam também guardados no OneDrive, na pasta do ano.': 'Adjuntos: Excel de gastos, Excel de km y PDF de los tickets. Los archivos también se guardan en OneDrive, en la carpeta del año.',
    'Guardar rascunho': 'Guardar borrador', 'Enviar': 'Enviar', 'Só guardar ficheiros no OneDrive': 'Solo guardar archivos en OneDrive',
    '⚠ {n} despesas: a folha só tem 27 linhas — as restantes ficam de fora do Excel.': '⚠ {n} gastos: la hoja solo tiene 27 líneas — el resto queda fuera del Excel.',
    '⚠ Há despesas sem valor.': '⚠ Hay gastos sin importe.', '⚠ Há semanas sem km final.': '⚠ Hay semanas sin km final.',
    'Último envio preparado em {d}': 'Último envío preparado el {d}', 'Rascunho criado': 'Borrador creado', '✓ Enviado': '✓ Enviado',
    '{e} em {d} para {p}': '{e} el {d} a {p}',
    'A juntar talões {i}/{n}…': 'Uniendo tickets {i}/{n}…', 'A gerar Excel…': 'Generando Excel…', 'A guardar no OneDrive…': 'Guardando en OneDrive…',
    'A preparar…': 'Preparando…', 'A abrir…': 'Abriendo…', 'A enviar email…': 'Enviando email…', 'A criar rascunho…': 'Creando borrador…',
    'não consegui juntar {n} talão(ões) ao PDF: {l}': 'no pude añadir {n} ticket(s) al PDF: {l}',
    'Preencha primeiro os seus dados.': 'Rellene primero sus datos.',
    'No modo local use "Enviar pelo Outlook" ou "Partilhar ficheiros".': 'En modo local use «Enviar por Outlook» o «Compartir archivos».',
    'Endereço de email inválido.': 'Dirección de email no válida.', 'Enviar o relatório de {mes} para {to}?': '¿Enviar el informe de {mes} a {to}?',
    'Há alterações por sincronizar — verifique a ligação à internet.': 'Hay cambios pendientes de sincronizar — compruebe la conexión a internet.',
    'Email enviado ✓': 'Email enviado ✓', 'Rascunho guardado no Outlook ✓': 'Borrador guardado en Outlook ✓', 'Ficheiros guardados no OneDrive ✓': 'Archivos guardados en OneDrive ✓',
    'Endereço {p} copiado — cole no campo "Para" do Outlook.': 'Dirección {p} copiada — péguela en el campo «Para» de Outlook.',
    'Ficheiros guardados em {o}': 'Archivos guardados en {o}', 'Erro: {m}': 'Error: {m}',
    // Estatísticas
    '🍽️ Refeição média': '🍽️ Comida media', '{n} refeições · mais barata {min} · mais cara {max}': '{n} comidas · más barata {min} · más cara {max}',
    '1 refeição': '1 comida', '{n} despesas · média {m}': '{n} gastos · media {m}', '1 despesa': '1 gasto', '🚗 Km do mês': '🚗 Km del mes', '{n} semana(s) com km': '{n} semana(s) con km',
    'Média por semana': 'Media por semana', '⛽ Gasóleo por 100 km': '⛽ Gasóleo por 100 km', 'Sem dados neste mês': 'Sin datos este mes',
    'Entre parênteses: diferença para {mes}.': 'Entre paréntesis: diferencia con {mes}.',
    // Categorias
    'Comidas': 'Comidas', 'Gasoil': 'Gasoil', 'Hotel': 'Hotel', 'Portagens (Peaje)': 'Peajes', 'Parking': 'Parking',
    'Comboio / Avião / Táxi': 'Tren / Avión / Taxi', 'Convites clientes': 'Invitaciones clientes', 'Manutenção veículo': 'Mantenimiento vehículo',
    'Correio / Fax': 'Correo / Fax', 'Vários': 'Varios',
    // Definições
    '👋 Bem-vindo! Preencha os seus dados uma vez — são usados nas folhas, nos nomes dos ficheiros e no email.': '👋 ¡Bienvenido! Rellene sus datos una vez — se usan en las hojas, en los nombres de archivo y en el email.',
    'Nome completo (aparece nas folhas)': 'Nombre completo (aparece en las hojas)', 'Nome para os ficheiros (só o apelido)': 'Nombre para los archivos (solo el apellido)',
    'Matrícula do carro': 'Matrícula del coche', 'Enviar o relatório para': 'Enviar el informe a', 'Guardar': 'Guardar',
    'Ficheiros: {g} · {k}': 'Archivos: {g} · {k}', 'Idioma': 'Idioma', 'Automático (língua do telemóvel)': 'Automático (idioma del móvil)',
    'Pasta no OneDrive': 'Carpeta en OneDrive', 'Os dados da app ficam em': 'Los datos de la app se guardan en', 'e os relatórios em': 'y los informes en',
    '<pasta>/App Despesas': '<carpeta>/App Despesas', '<pasta>/<ano>': '<carpeta>/<año>',
    'Procurar "Mapa de Gastos"': 'Buscar «Mapa de Gastos»', 'Usar esta pasta': 'Usar esta carpeta',
    '💾 Cópia de segurança': '💾 Copia de seguridad',
    'Guarda todas as despesas, fotos, km e definições num ficheiro .zip. Guarde-o no OneDrive ou Google Drive (escolha a app na lista). Para recuperar noutro telemóvel, use "Restaurar".': 'Guarda todos los gastos, fotos, km y ajustes en un archivo .zip. Guárdelo en OneDrive o Google Drive (elija la app en la lista). Para recuperarlo en otro móvil, use «Restaurar».',
    'Restaurar…': 'Restaurar…', 'Guardar no telemóvel': 'Guardar en el móvil', 'Partilhar cópia': 'Compartir copia',
    'Ligar conta Microsoft': 'Conectar cuenta Microsoft', 'Terminar sessão': 'Cerrar sesión', 'Apagar todos os dados deste telemóvel': 'Borrar todos los datos de este móvil',
    'Versão': 'Versión', 'Última cópia: {d}': 'Última copia: {d}', 'Ainda não fez nenhuma cópia de segurança.': 'Aún no ha hecho ninguna copia de seguridad.',
    'Modo local: os dados ficam neste telemóvel. Faça uma cópia de segurança no fim de cada mês. Se um dia ligar a conta Microsoft, tudo é enviado para o OneDrive.': 'Modo local: los datos se quedan en este móvil. Haga una copia de seguridad a final de cada mes. Si algún día conecta la cuenta Microsoft, todo se enviará a OneDrive.',
    'Sessão: {n}': 'Sesión: {n}',
    'Preencha pelo menos o nome e a matrícula.': 'Rellene al menos el nombre y la matrícula.', 'Email de destino inválido.': 'Email de destino no válido.',
    'Guardado': 'Guardado', 'Encontrada: {p}': 'Encontrada: {p}', 'Não encontrei — escreva o caminho.': 'No la encontré — escriba la ruta.',
    'Indique a pasta.': 'Indique la carpeta.', 'Pasta: {p}': 'Carpeta: {p}',
    'Há alterações por sincronizar na pasta atual. Mudar mesmo assim?': 'Hay cambios pendientes en la carpeta actual. ¿Cambiar de todos modos?', 'Mudar': 'Cambiar',
    'A ligação à Microsoft ainda não está configurada nesta versão.': 'La conexión con Microsoft aún no está configurada en esta versión.',
    'Apagar TODAS as despesas, fotos e km deste telemóvel? Não é possível desfazer (a não ser com uma cópia de segurança).': '¿Borrar TODOS los gastos, fotos y km de este móvil? No se puede deshacer (salvo con una copia de seguridad).',
    'Apagar tudo': 'Borrar todo', 'Terminar sessão neste telemóvel?': '¿Cerrar sesión en este móvil?', 'Terminar': 'Cerrar',
    // Cópia de segurança
    'A juntar fotos {i}/{n}…': 'Uniendo fotos {i}/{n}…', 'A comprimir…': 'Comprimiendo…',
    'Atenção: {n} foto(s) não entraram na cópia ({l}).': 'Atención: {n} foto(s) no entraron en la copia ({l}).',
    'Cópia guardada em {o} ({f})': 'Copia guardada en {o} ({f})', 'Documentos/Despesas Km': 'Documentos/Despesas Km', 'Ficheiros › No iPhone › Despesas & Km': 'Archivos › En mi iPhone › Gastos y Km', 'Transferências': 'Descargas',
    'Este ficheiro não é uma cópia de segurança da app.': 'Este archivo no es una copia de seguridad de la app.',
    'Restaurar a cópia de {d} ({n} despesas)? Os dados atuais deste telemóvel serão substituídos.': '¿Restaurar la copia del {d} ({n} gastos)? Los datos actuales de este móvil se sustituirán.',
    'Restaurar': 'Restaurar', 'Cópia restaurada: {n} despesas': 'Copia restaurada: {n} gastos', 'Erro ao restaurar: {m}': 'Error al restaurar: {m}',
    'Cópia de segurança — Despesas & Km': 'Copia de seguridad — Gastos y Km',
    // Folha de despesa
    '📄 Documento PDF — preencha os campos.': '📄 Documento PDF — rellene los campos.',
    'Data': 'Fecha', 'Valor (€)': 'Importe (€)', 'Categoria': 'Categoría', 'Descrição (Itinerario)': 'Descripción (Itinerario)',
    'Nome Apelido': 'Nombre Apellido', 'Apelido': 'Apellido', 'nome@empresa.com': 'nombre@empresa.com',
    'Comida, Gasoil, Cena con cliente…': 'Comida, Gasoil, Cena con cliente…', 'Incluir no relatório de': 'Incluir en el informe de',
    'Apagar': 'Borrar', 'Cancelar': 'Cancelar', 'Confirmar': 'Confirmar',
    'Não consegui abrir a imagem.': 'No pude abrir la imagen.', 'A preparar o scanner (só na 1.ª vez)…': 'Preparando el escáner (solo la 1.ª vez)…',
    'Scanner indisponível — a usar a câmara.': 'Escáner no disponible — usando la cámara.', 'Câmara: {m}': 'Cámara: {m}',
    'A ler o talão…': 'Leyendo el ticket…', '✓ Lido: {l} — confirme.': '✓ Leído: {l} — confirme.', 'data': 'fecha', 'valor': 'importe', 'categoria': 'categoría',
    'Não consegui ler — preencha à mão.': 'No pude leerlo — rellénelo a mano.', 'Não consegui ler automaticamente — preencha à mão.': 'No pude leerlo automáticamente — rellénelo a mano.',
    'Indique a data.': 'Indique la fecha.', 'Indique o valor.': 'Indique el importe.', 'Despesa guardada': 'Gasto guardado',
    'Apagar esta despesa e a foto?': '¿Borrar este gasto y la foto?', 'Apagada': 'Borrado',
    'Ficheiros prontos: {l}': 'Archivos listos: {l}', 'Partilhar': 'Compartir',
    'Sessão expirada — entre de novo.': 'Sesión caducada — inicie sesión de nuevo.',
    'não foi possível gravar (outro dispositivo estava a gravar)': 'no se pudo guardar (otro dispositivo estaba guardando)',
  };
  const MESES = {
    pt: ['Janeiro','Fevereiro','Março','Abril','Maio','Junho','Julho','Agosto','Setembro','Outubro','Novembro','Dezembro'],
    es: ['Enero','Febrero','Marzo','Abril','Mayo','Junio','Julio','Agosto','Septiembre','Octubre','Noviembre','Diciembre'],
  };

  function t(s, v) {
    let r = (lang === 'es' && Object.prototype.hasOwnProperty.call(ES, s)) ? ES[s] : s;
    if (v) r = r.replace(/\{(\w+)\}/g, (m, k) => (v[k] !== undefined ? v[k] : m));
    return r;
  }

  // Traduz textos fixos do HTML (e o que for inserido depois) que coincidam exatamente com uma entrada do dicionário
  function traduzirNo(root) {
    if (lang !== 'es' || !root) return;
    const tw = document.createTreeWalker(root, NodeFilter.SHOW_TEXT, null);
    const nos = []; while (tw.nextNode()) nos.push(tw.currentNode);
    for (const n of nos) {
      const p = n.parentNode; if (!p || p.nodeName === 'SCRIPT' || p.nodeName === 'STYLE' || p.closest && p.closest('[data-no-i18n]')) continue;
      const k = n.nodeValue.trim(); if (k && Object.prototype.hasOwnProperty.call(ES, k)) n.nodeValue = n.nodeValue.replace(k, ES[k]);
    }
    const els = root.querySelectorAll ? root.querySelectorAll('[placeholder],[aria-label],[title]') : [];
    for (const e of els) for (const a of ['placeholder', 'aria-label', 'title']) {
      const v = e.getAttribute(a); if (v && Object.prototype.hasOwnProperty.call(ES, v)) e.setAttribute(a, ES[v]);
    }
  }
  function iniciar() {
    if (lang !== 'es') return;
    document.title = ES['Despesas & Km'];
    traduzirNo(document.body);
    new MutationObserver(ms => { for (const m of ms) for (const n of m.addedNodes) {
      if (n.nodeType === 1) traduzirNo(n);
      else if (n.nodeType === 3 && n.parentNode) traduzirNo(n.parentNode);
    } }).observe(document.body, { childList: true, subtree: true });
  }
  return { lang, pref, t, meses: MESES[lang], locale: lang === 'es' ? 'es-ES' : 'pt-PT', iniciar, setPref(v) { try { localStorage.setItem('idioma', v); } catch (_) {} } };
})();
const t = I18N.t;
