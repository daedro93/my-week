/*
 * i18n.js: English / Spanish.
 * The app is written in English. When Español is picked (top right), this file swaps the app's
 * own words (buttons, tabs, day names, block names, word times like "After class") for Spanish.
 * The day steps themselves have their Spanish written next to the English in data.js.
 * To add a word: put 'English': 'Español' in ES below.
 */
(function () {
  var KEY = 'week.lang';
  var saved = null;
  try { saved = localStorage.getItem(KEY); } catch (e) {}
  var lang = saved === 'es' || saved === 'en' ? saved
    : ((navigator.language || '').toLowerCase().indexOf('es') === 0 ? 'es' : 'en');
  document.documentElement.lang = lang;

  var ES = {
    // tabs and buttons
    'Day': 'Día', 'Week': 'Semana', 'Workout': 'Ejercicio', 'Food': 'Comida', 'Menu': 'Menú', 'Shopping': 'Compras',
    'Vertical': 'Vertical', 'Horizontal': 'Horizontal',
    'Back one step': 'Un paso atrás', 'Start this day over': 'Empezar el día de nuevo',
    'Done, next step': 'Listo, siguiente paso', 'Finish the day': 'Terminar el día',
    'Day complete. Put the phone down.': 'Día completo. Suelta el teléfono.',
    'of': 'de', 'Guide': 'Guía', 'Clear shopping checks': 'Borrar marcas de compras',
    'Tap through your day, one step at a time. Progress saves on this phone.':
      'Avanza por tu día, un paso a la vez. El progreso se guarda en este teléfono.',
    'Timeline direction': 'Dirección de la línea', 'Sections': 'Secciones', 'Language': 'Idioma',

    'Tap through your day, one step at a time.': 'Avanza por tu día, un paso a la vez.',
    'Settings': 'Ajustes',

    // sign-in, owner lock, plan
    'Almost ready': 'Casi listo',
    'This app is not connected to Microsoft yet. Follow SETUP.md, step 2.': 'Esta app todavía no está conectada a Microsoft. Sigue SETUP.md, paso 2.',
    'Try demo mode': 'Probar modo demo',
    'Your private weekly planner.': 'Tu planificador semanal privado.',
    'Sign in with the Microsoft account that has your OneDrive. Your plan stays in your OneDrive.':
      'Inicia sesión con la cuenta de Microsoft que tiene tu OneDrive. Tu plan se queda en tu OneDrive.',
    'Sign in with Microsoft': 'Iniciar sesión con Microsoft',
    'Sign-in check failed. Please try again.': 'Falló la verificación de inicio de sesión. Inténtalo de nuevo.',
    'Your sign-in expired. Tap below to sign in again.': 'Tu sesión expiró. Toca abajo para entrar de nuevo.',
    'One last step': 'Un último paso',
    'This is your owner code. Send it to Claude, or paste it into config.js as OWNER_HASH. After that, only your account can open this app.':
      'Este es tu código de dueño. Envíaselo a Claude, o pégalo en config.js como OWNER_HASH. Después de eso, solo tu cuenta puede abrir esta app.',
    'Copy code': 'Copiar código', 'Copied ✓': 'Copiado ✓', 'Select the code and copy it.': 'Selecciona el código y cópialo.',
    'Private app': 'App privada', 'This app only works for its owner.': 'Esta app solo funciona para su dueño.',
    'Use a different account': 'Usar otra cuenta',
    'Load your plan': 'Carga tu plan',
    'Pick your plan file (my-week-plan.json). It is saved in your OneDrive under Apps › My Week, so every device you sign in on gets it.':
      'Escoge tu archivo de plan (my-week-plan.json). Se guarda en tu OneDrive en Aplicaciones › My Week, así cada aparato donde entres lo recibe.',
    'Choose plan file': 'Escoger archivo de plan',
    'Could not reach OneDrive. If you already loaded a plan, check your internet and reopen the app.':
      'No se pudo conectar con OneDrive. Si ya cargaste un plan, revisa tu internet y abre la app otra vez.',
    'That file is not a plan file (it is not JSON).': 'Ese archivo no es un archivo de plan (no es JSON).',
    'This is not a My Week plan file.': 'Este no es un archivo de plan de My Week.',
    'Saving…': 'Guardando…', 'Plan loaded ✓': 'Plan cargado ✓',
    'Nothing here yet. Add it to your plan file.': 'Todavía no hay nada aquí. Agrégalo a tu archivo de plan.',

    // OneDrive file picker
    'Choose from OneDrive': 'Escoger de OneDrive', 'Load from this device': 'Cargar desde este aparato',
    'Pick your plan file (my-week-plan.json) from your OneDrive. Every device you sign in on uses that same file, and when you edit it, the app picks up the change.':
      'Escoge tu archivo de plan (my-week-plan.json) de tu OneDrive. Todos los aparatos donde entres usan ese mismo archivo, y cuando lo editas, la app toma el cambio.',
    'Choose your plan file': 'Escoge tu archivo de plan', 'Close': 'Cerrar', 'Loading…': 'Cargando…',
    'Only folders and .json files are shown. The app only reads the file, it never changes it.':
      'Solo se muestran carpetas y archivos .json. La app solo lee el archivo, nunca lo cambia.',
    'Nothing to pick in this folder.': 'No hay nada que escoger en esta carpeta.',
    'Could not open this folder. Check your internet and try again.': 'No se pudo abrir esta carpeta. Revisa tu internet e inténtalo de nuevo.',
    'Could not open that file.': 'No se pudo abrir ese archivo.',
    'To browse your OneDrive, sign in again and allow the app to read your files. It only reads; it never changes them.':
      'Para ver tu OneDrive, inicia sesión otra vez y permite que la app lea tus archivos. Solo lee; nunca los cambia.',
    'Sign in again': 'Iniciar sesión otra vez',
    'Choose a different plan file': 'Escoger otro archivo de plan', 'Plan file': 'Archivo de plan', 'updated': 'actualizado',
    'this device (demo)': 'este aparato (demo)',
    'That plan file is no longer in OneDrive (moved or deleted). The app keeps using the last copy. Choose the file again.':
      'Ese archivo de plan ya no está en OneDrive (se movió o se borró). La app sigue usando la última copia. Escoge el archivo otra vez.',
    'Your plan file has a mistake, so the app keeps using the last good copy.': 'Tu archivo de plan tiene un error, así que la app sigue usando la última copia buena.',
    'To change your plan: edit the plan file in your OneDrive. The app picks up the change on every device next time it opens (or tap Sync now).':
      'Para cambiar tu plan: edita el archivo de plan en tu OneDrive. La app toma el cambio en todos tus aparatos la próxima vez que abra (o toca Sincronizar ahora).',
    'Please sign in again. The app now also asks to read the plan file you pick.':
      'Inicia sesión otra vez. Ahora la app también pide leer el archivo de plan que escojas.',

    // Food tab: meals
    'Breakfast': 'Desayuno', 'Lunch': 'Almuerzo', 'Meal': 'Comida',
    '+ Add a breakfast': '+ Agregar un desayuno', '+ Add a lunch': '+ Agregar un almuerzo', '+ Add a dinner': '+ Agregar una cena',
    'Any day': 'Cualquier día', 'Every day': 'Todos los días', 'Ingredients': 'Ingredientes',
    'No meals here yet. Add one below.': 'Todavía no hay comidas aquí. Agrega una abajo.',
    'No ingredients yet.': 'Todavía sin ingredientes.', 'Edit': 'Editar', 'Remove': 'Quitar',
    'Remove this meal?': '¿Quitar esta comida?', 'Removed': 'Quitada', 'New meal': 'Comida nueva', 'Edit meal': 'Editar comida',
    'Cancel': 'Cancelar', 'Name': 'Nombre', 'Days': 'Días', 'How to make it (optional)': 'Cómo se hace (opcional)',
    'Ingredient': 'Ingrediente', 'Amount': 'Cantidad', 'Group': 'Grupo', 'Remove ingredient': 'Quitar ingrediente',
    '+ Add ingredient': '+ Agregar ingrediente', 'Save meal': 'Guardar comida', 'Saved ✓': 'Guardado ✓',
    'Give the meal a name.': 'Ponle nombre a la comida.', 'Recipes and tips': 'Recetas y consejos',
    'Meat': 'Carne', 'Vegetables': 'Verduras', 'Dairy & eggs': 'Lácteos y huevos', 'Bread & tortillas': 'Pan y tortillas',
    'Pantry': 'Despensa', 'Spices & sauces': 'Especias y salsas', 'Other': 'Otro',
    'To browse your OneDrive and save your meals, sign in again and allow the app to use your files. It only opens your plan file and saves my-week-meals.json next to it.':
      'Para ver tu OneDrive y guardar tus comidas, inicia sesión otra vez y permite que la app use tus archivos. Solo abre tu archivo de plan y guarda my-week-meals.json a su lado.',
    'Please sign in again. The app now also asks to save your meals next to your plan file.':
      'Inicia sesión otra vez. Ahora la app también pide guardar tus comidas junto a tu archivo de plan.',

    // meal steps on the Day timeline
    'no meal picked yet': 'todavía sin comida', 'Recipe': 'Receta', 'Change': 'Cambiar',
    'Pick a breakfast': 'Escoger desayuno', 'Pick a lunch': 'Escoger almuerzo', 'Pick a dinner': 'Escoger cena',
    'How to make it': 'Cómo se hace', 'No recipe yet. Tap Edit recipe to add one.': 'Todavía sin receta. Toca Editar receta para agregarla.',
    'Edit recipe': 'Editar receta', 'Save': 'Guardar',
    // snacks, complements, more than one section per meal
    'Snacks': 'Meriendas', 'Complements': 'Acompañamientos', 'Snack': 'Merienda', 'Complement': 'Acompañamiento',
    '+ Add a snack': '+ Agregar una merienda', '+ Add a complement': '+ Agregar un acompañamiento',
    'Pick a snack': 'Escoger merienda', 'Pick a complement': 'Escoger acompañamiento',
    // shopping lists
    'Current lists': 'Listas actuales', 'Done': 'Hechas', 'New list from the week': 'Nueva lista de la semana', 'Empty list': 'Lista vacía',
    'No lists yet. Make one from the meals of the week, or start an empty one.': 'Todavía no hay listas. Haz una con las comidas de la semana, o empieza una vacía.',
    'Finished lists show up here, so you can use them again.': 'Las listas terminadas aparecen aquí para usarlas otra vez.',
    'New shopping list': 'Nueva lista de compras', 'Pick the days to shop for. The list uses the meals assigned to those days in the Food tab.':
      'Escoge los días para los que compras. La lista usa las comidas asignadas a esos días en la pestaña Comida.',
    'Groceries': 'Súper', 'List': 'Lista', 'Next': 'Siguiente', 'Pick at least one day.': 'Escoge al menos un día.',
    'No ingredients for those days yet. Add things by hand below.': 'Todavía no hay ingredientes para esos días. Agrega cosas a mano abajo.',
    'What do you already have?': '¿Qué ya tienes?', 'Tick what is already at home so you do not buy it twice. Or tap Skip.': 'Marca lo que ya hay en casa para no comprarlo dos veces. O toca Saltar.',
    'Make the list': 'Hacer la lista', 'Skip': 'Saltar', 'Ready in Current lists ✓': 'Lista en Listas actuales ✓',
    'Used in': 'Se usa en', 'day': 'día', 'days': 'días', 'Suggested for the list': 'Sugerido para la lista', 'Only a suggestion: check the recipes.': 'Solo es una sugerencia: revisa las recetas.',
    'found': 'encontrados', 'Finished': 'Terminada', 'To buy': 'Por comprar', 'Found': 'Encontrado', 'Not found': 'No encontrado',
    'All stores': 'Todas las tiendas', 'No store': 'Sin tienda', 'No store yet': 'Todavía sin tienda', 'Store': 'Tienda', 'Name of the store': 'Nombre de la tienda',
    'Done sorting': 'Listo', 'Sort into stores': 'Ordenar por tienda', 'Tap a store above, then tap the things you will buy there.': 'Toca una tienda arriba y luego las cosas que comprarás ahí.',
    'Nothing left to buy here.': 'No queda nada por comprar aquí.', 'This list is empty. Add things below.': 'Esta lista está vacía. Agrega cosas abajo.',
    'Tick things in To buy as you find them.': 'Marca las cosas en Por comprar cuando las encuentres.', 'Things you could not find show up here.': 'Lo que no encontraste aparece aquí.',
    'Add something else (soap, paper towels…)': 'Agregar otra cosa (jabón, papel toalla…)', 'Add': 'Agregar',
    'Finish this list': 'Terminar esta lista', 'Moved to Done ✓': 'Movida a Hechas ✓', 'Delete list': 'Borrar lista', 'Delete this list?': '¿Borrar esta lista?',
    'Use again': 'Usar otra vez', 'Back to current lists': 'Volver a listas actuales', 'meal': 'comida', 'meals': 'comidas',
    'Where do you buy each thing?': '¿Dónde compras cada cosa?', 'Stores': 'Tiendas', 'Assign stores': 'Asignar tiendas',
    'Now tap the things you buy at': 'Ahora toca las cosas que compras en', '1. Pick a store. 2. Tap the things you buy there.': '1. Escoge una tienda. 2. Toca las cosas que compras ahí.',
    'Other store': 'Otra tienda', 'Put the rest in': 'Lo demás a', 'Put all in': 'Todo a', 'Spent so far': 'Gastado hasta ahora',
    'Already on the list.': 'Ya está en la lista.', 'This list is empty. Add things above.': 'Esta lista está vacía. Agrega cosas arriba.',
    'Aisle': 'Pasillo', 'Pick a store first.': 'Primero escoge una tienda.', 'Price': 'Precio', 'last': 'última vez',
    'Assign store': 'Asignar tienda', 'Bulk selection': 'Selección en grupo',
    'Select all without a store': 'Seleccionar todo lo que no tiene tienda', 'Select all': 'Seleccionar todo', 'Unselect all': 'Quitar todo', 'Tap a store button below.': 'Toca el botón de una tienda abajo.',
    'Assign stores automatically': 'Asignar tiendas automáticamente', 'New lists use the store you picked for each thing last time.': 'Las listas nuevas usan la tienda que escogiste para cada cosa la última vez.',
    'On for new lists': 'Activado para listas nuevas', 'Off for new lists': 'Desactivado para listas nuevas',
    'Search the list': 'Buscar en la lista', 'New things, no store yet': 'Cosas nuevas, todavía sin tienda', 'Assign these': 'Asignarlas',
    'Remove from this list': 'Quitar de esta lista',
    'Aisle and price': 'Pasillo y precio', 'Nothing matches.': 'No hay coincidencias.',
    'In the cart': 'En el carrito', '☑ Tick a thing when it is in your cart. Tap ✎ for aisle, price, Not found or Remove.': '☑ Marca una cosa cuando esté en el carrito. Toca ✎ para pasillo, precio, No encontrado o Quitar.',
    'Add an item (toilet paper, soap…)': 'Agregar algo (papel higiénico, jabón…)', 'Add an item': 'Agregar algo',
    'Goes on': 'Va en', 'A new list will be started for it.': 'Se empezará una lista nueva para esto.', 'Toilet paper': 'Papel higiénico',
    'What do you need?': '¿Qué necesitas?', 'e.g. 2 packs': 'p. ej. 2 paquetes', 'How much (optional)': 'Cuánto (opcional)',
    'Store (optional)': 'Tienda (opcional)', 'Add to the list': 'Agregar a la lista', 'Added': 'Agregado',
    'Delete': 'Borrar',
    'thing': 'cosa', 'things': 'cosas', 'This cannot be undone.': 'Esto no se puede deshacer.', 'Yes, delete it': 'Sí, borrarla',
    'No, keep it': 'No, dejarla', 'List deleted': 'Lista borrada', 'Open': 'Abrir', 'Yes, remove it': 'Sí, quitarla',
    'New empty list': 'Nueva lista vacía', '1. Name of the list': '1. Nombre de la lista', 'e.g. Pharmacy, Hardware store': 'p. ej. Farmacia, Ferretería',
    '2. Items (optional), one per line': '2. Cosas (opcional), una por línea', 'Soap': 'Jabón',
    'You can add items later with the + button or the box at the top of the list.': 'Puedes agregar cosas después con el botón + o con la caja arriba de la lista.',
    'Create list': 'Crear lista', 'Give the list a name.': 'Ponle nombre a la lista.', 'List created ✓': 'Lista creada ✓',
    'Total you paid (optional)': 'Total que pagaste (opcional)', 'The prices you wrote add up to': 'Los precios que escribiste suman',
    'Save and finish': 'Guardar y terminar', 'Total': 'Total',
    'More': 'Más',
    'Which meals use it': 'Qué comidas lo usan', 'Back to list': 'Volver a la lista', 'Moved to Not found': 'Movido a No encontrado', 'to': 'a',
    'All 3 meals': 'Las 3 comidas', 'Add a meal': 'Agregar una comida',
    'Pick at least one: breakfast, lunch, dinner, snack or complement.': 'Escoge al menos una: desayuno, almuerzo, cena, merienda o acompañamiento.',
    'Nothing here yet. Tap + Add above.': 'Todavía no hay nada aquí. Toca + Agregar arriba.',
    // recipe sheet, cooking mode, import from a web address
    'Serves': 'Porciones:', 'Cooking mode': 'Modo cocina', 'Keeps the screen on while you cook.': 'Mantiene la pantalla encendida mientras cocinas.',
    'This browser cannot keep the screen on.': 'Este navegador no puede mantener la pantalla encendida.',
    'Steps': 'Pasos', 'steps done': 'pasos hechos', 'Clear the ticks': 'Borrar las marcas',
    'No steps yet. Tap Edit recipe to add them, one per line.': 'Todavía sin pasos. Toca Editar receta para agregarlos, uno por línea.',
    'Original recipe': 'Receta original', 'Open recipe': 'Abrir receta', 'From': 'De',
    'Add from a web address': 'Agregar desde una dirección web', '🔗 Add from a web address': '🔗 Agregar desde una dirección web',
    'The recipe fetcher is not set up yet. Follow SETUP.md, step 4 (Cloudflare).': 'El lector de recetas todavía no está listo. Sigue SETUP.md, paso 4 (Cloudflare).',
    'Paste the link to a recipe page. The app reads the recipe from it, then you check it and save.': 'Pega el enlace de una página de receta. La app lee la receta; luego la revisas y la guardas.',
    'Get recipe': 'Traer receta', 'That does not look like a web address.': 'Eso no parece una dirección web.',
    'Reading the recipe…': 'Leyendo la receta…',
    'No recipe found on that page. You can add it by hand with + Add.': 'No se encontró una receta en esa página. Puedes agregarla a mano con + Agregar.',
    'Could not read that page. Some sites block this; you can add it by hand with + Add.': 'No se pudo leer esa página. Algunos sitios lo bloquean; puedes agregarla a mano con + Agregar.',
    'Check it, pick the days, then Save.': 'Revísala, escoge los días y luego Guarda.',
    'Could not reach the recipe fetcher.': 'No se pudo conectar con el lector de recetas.', 'You are offline.': 'No tienes internet.',
    'Tick the meals for this day. It applies every week; the Food tab shows the same.':
      'Marca las comidas para este día. Aplica todas las semanas; la pestaña Comida muestra lo mismo.',

    // settings and sync
    'Your plan': 'Tu plan', 'Load a plan file': 'Cargar un archivo de plan', 'Download my plan': 'Descargar mi plan',
    'To change your plan: download it, edit it, then load it again. Every device gets the new plan.':
      'Para cambiar tu plan: descárgalo, edítalo y cárgalo otra vez. Todos tus aparatos reciben el plan nuevo.',
    'Account and sync': 'Cuenta y sincronización', 'Sync now': 'Sincronizar ahora', 'Sign out': 'Cerrar sesión',
    'Signed in as': 'Sesión iniciada como', 'loaded': 'cargado', 'never': 'nunca', 'Last sync': 'Última sincronización',
    'Synced': 'Sincronizado', 'Syncing…': 'Sincronizando…', 'Not synced yet': 'Todavía sin sincronizar',
    'Demo': 'Demo', 'Demo mode': 'Modo demo', 'Demo mode: nothing is sent to OneDrive.': 'Modo demo: no se envía nada a OneDrive.',

    // week tab
    'The week at a glance': 'La semana de un vistazo', 'Rules that matter most': 'Las reglas más importantes',
    'Plan': 'Plan', 'Night': 'Noche',

    // day names
    'Monday': 'Lunes', 'Tuesday': 'Martes', 'Wednesday': 'Miércoles', 'Thursday': 'Jueves',
    'Friday': 'Viernes', 'Saturday': 'Sábado', 'Sunday': 'Domingo',
    'Mon': 'Lun', 'Tue': 'Mar', 'Wed': 'Mié', 'Thu': 'Jue', 'Fri': 'Vie', 'Sat': 'Sáb', 'Sun': 'Dom',

    // block names (data.js)
    'Early': 'Temprano', 'Morning': 'Mañana', 'Late morning': 'Media mañana', 'Work': 'Trabajo',
    'Afternoon': 'Tarde', 'Evening': 'Noche',

    // word times (data.js)
    'After class': 'Después de clase', 'Before bed': 'Antes de dormir', 'Dinner': 'Cena',
    'Family up': 'Familia despierta', 'Before 11': 'Antes de las 11', 'Tonight': 'Esta noche'
  };

  // Translate one of the app's own words. Unknown words are left as they are.
  function t(s) { return lang === 'es' && ES[s] != null ? ES[s] : s; }

  // Times: "5:30 AM" becomes "5:30 a.m."; word times go through the list above.
  function time(s) {
    if (lang !== 'es') return s;
    if (ES[s] != null) return ES[s];
    return s.replace(/ AM$/, ' a.m.').replace(/ PM$/, ' p.m.');
  }

  // Pick the Spanish version of your own text when there is one.
  function pick(en, es) { return lang === 'es' && es ? es : en; }

  function set(l) { try { localStorage.setItem(KEY, l); } catch (e) {} location.reload(); }

  // Static page text: elements with data-t get translated; data-lang="en"/"es" blocks show for one language.
  document.querySelectorAll('[data-t]').forEach(function (el) { el.textContent = t(el.textContent.trim()); });
  document.querySelectorAll('[data-t-label]').forEach(function (el) { el.setAttribute('aria-label', t(el.getAttribute('aria-label'))); });
  document.querySelectorAll('[data-lang]').forEach(function (el) { el.hidden = el.getAttribute('data-lang') !== lang; });

  // Language switch in the header.
  document.querySelectorAll('[data-setlang]').forEach(function (b) {
    var l = b.getAttribute('data-setlang');
    b.setAttribute('aria-pressed', l === lang ? 'true' : 'false');
    b.addEventListener('click', function () { if (l !== lang) set(l); });
  });
  var g = document.getElementById('guideLink');
  if (g) g.href = 'guide.html#' + lang;

  window.I18N = { lang: lang, t: t, time: time, pick: pick, set: set };
})();
