/* ==============================================================
   MaintenancePRO · usuarios.js
   ------------------------------------------------------------
   CRUD de usuarios del sistema (Configuración > pestaña Usuarios).

   Nota importante sobre Firebase:
   Crear una cuenta nueva con `auth.createUserWithEmailAndPassword()`
   en la app PRINCIPAL cerraría la sesión del administrador y lo
   dejaría logueado como el usuario recién creado (el SDK de
   cliente solo puede manejar una sesión a la vez). Para evitarlo,
   creamos las cuentas nuevas usando una SEGUNDA instancia de
   Firebase ("app secundaria"), completamente aislada de la
   sesión principal, y la cerramos apenas terminamos.

   Limitación conocida de este enfoque (sin backend/Cloud
   Functions): no es posible borrar la cuenta de Authentication
   de otra persona desde el cliente. Por eso, al "eliminar" un
   usuario, lo que hacemos es borrar su perfil (`usuarios/{uid}`)
   y su mapeo de acceso (`usuario_email/{usuario}`) — con eso ya
   NO puede iniciar sesión, aunque la cuenta técnica siga
   existiendo en Firebase Authentication. Si quieres purgarla del
   todo, tendrías que borrarla manualmente desde la consola
   (Authentication > Users).

   Depende de `db`, `auth`, `firebase` y `APP_CONFIG.firebaseConfig`
   (definidos en config.js), así que config.js debe cargarse antes.
   ============================================================== */

/* ---------- Referencias al DOM ---------- */
let listaUsuariosEl, modalUsuario, formUsuario, modalUsuarioTitulo, modalUsuarioError,
    usuarioUidEdicionInput, campoNombre, campoUsuario, campoRol,
    camposPasswordDiv, campoPassword, campoPasswordConfirmar,
    btnAgregarUsuario, btnGuardarUsuario, campoModulosWrap, campoModulosLista;

function cachearElementosUsuarios() {
  listaUsuariosEl = document.getElementById('listaUsuarios');
  modalUsuario = document.getElementById('modalUsuario');
  formUsuario = document.getElementById('formUsuario');
  modalUsuarioTitulo = document.getElementById('modalUsuarioTitulo');
  modalUsuarioError = document.getElementById('modalUsuarioError');
  usuarioUidEdicionInput = document.getElementById('usuarioUidEdicion');
  campoNombre = document.getElementById('campoNombre');
  campoUsuario = document.getElementById('campoUsuario');
  campoRol = document.getElementById('campoRol');
  camposPasswordDiv = document.getElementById('camposPassword');
  campoPassword = document.getElementById('campoPassword');
  campoPasswordConfirmar = document.getElementById('campoPasswordConfirmar');
  btnAgregarUsuario = document.getElementById('btnAgregarUsuario');
  btnGuardarUsuario = document.getElementById('btnGuardarUsuario');
  campoModulosWrap = document.getElementById('campoModulosWrap');
  campoModulosLista = document.getElementById('campoModulosLista');
}

/* ==============================================================
   App secundaria de Firebase (solo para crear cuentas nuevas
   sin afectar la sesión principal del administrador)
   ============================================================== */
function obtenerAppSecundaria() {
  let appSecundaria = firebase.apps.find(a => a.name === 'secundaria');
  if (!appSecundaria) {
    appSecundaria = firebase.initializeApp(firebaseConfig, 'secundaria');
  }
  return appSecundaria;
}

/* ==============================================================
   Utilidades
   ============================================================== */
function normalizarNombreUsuario(usuario) {
  return usuario.trim().toLowerCase();
}

function inicialesUsuario(nombre) {
  return nombre.split(' ').filter(Boolean).slice(0, 2)
    .map(p => p[0].toUpperCase()).join('') || '--';
}

/* intento 0: usuario@dominio. Si ese correo ya existe en Authentication (porque el usuario se eliminó antes y la cuenta técnica
   no se puede borrar desde el cliente), se prueba con usuario-r1@dominio, usuario-r2@dominio… El inicio de sesión no depende
   del correo: busca el que quedó guardado en usuario_email/{usuario}. */
function correoInternoDesdeUsuario(usuario, intento = 0) {
  return `${usuario}${intento ? '-r' + intento : ''}@${APP_CONFIG.DOMINIO_CORREO_INTERNO}`;
}

function mostrarErrorModal(mensaje) {
  modalUsuarioError.textContent = mensaje;
  modalUsuarioError.hidden = false;
}

function ocultarErrorModal() {
  modalUsuarioError.hidden = true;
  modalUsuarioError.textContent = '';
}

/* ==============================================================
   Permisos y módulos asignables
   ============================================================== */
// Super usuario gestiona a todos (menos la cuenta principal); Administrador solo a los de rol "Usuario".
function puedeGestionar(datos) {
  const R = APP_CONFIG.ROLES;
  if (!sesionActual || (datos.usuario || '').toLowerCase() === APP_CONFIG.SUPER_USUARIO_EMAIL) return false;
  if (sesionActual.rol === R.SUPER) return true;
  return sesionActual.rol === R.ADMIN && datos.rol === R.USUARIO;
}

function prepararRolesYModulos(rol, modulos) {
  const R = APP_CONFIG.ROLES;
  const permitidos = sesionActual && sesionActual.rol === R.SUPER ? [R.SUPER, R.ADMIN, R.USUARIO] : [R.USUARIO];
  campoRol.innerHTML = '';
  permitidos.forEach(r => {
    const o = document.createElement('option');
    o.value = o.textContent = r;
    campoRol.appendChild(o);
  });
  campoRol.value = permitidos.includes(rol) ? rol : R.USUARIO;

  campoModulosLista.innerHTML = '';
  APP_CONFIG.MODULOS.forEach(m => {
    const label = document.createElement('label');
    const cb = document.createElement('input');
    cb.type = 'checkbox';
    cb.value = m.id;
    cb.checked = modulos.includes(m.id);
    label.append(cb, document.createTextNode(m.nombre));
    campoModulosLista.appendChild(label);
  });
  actualizarVisibilidadModulos();
}

function actualizarVisibilidadModulos() {
  campoModulosWrap.hidden = campoRol.value !== APP_CONFIG.ROLES.USUARIO;
}

function modulosSeleccionados() {
  return [...campoModulosLista.querySelectorAll('input:checked')].map(i => i.value);
}

/* ==============================================================
   Renderizar la lista de usuarios
   ============================================================== */
function crearTarjetaUsuario(uid, datos) {
  const div = document.createElement('div');
  div.className = 'persona';
  div.setAttribute('role', 'listitem');
  div.dataset.uid = uid;

  const avatar = document.createElement('div');
  avatar.className = 'p-avatar';
  avatar.setAttribute('aria-hidden', 'true');
  avatar.textContent = inicialesUsuario(datos.nombre || datos.usuario || '');

  const h3 = document.createElement('h3');
  h3.textContent = datos.nombre || '(sin nombre)';

  const spanUsuario = document.createElement('span');
  spanUsuario.className = 'p-dato';
  spanUsuario.textContent = (datos.usuario || '').includes('@') ? datos.usuario : `@${datos.usuario || ''}`;

  const spanRol = document.createElement('span');
  spanRol.className = 'rol';
  spanRol.textContent = datos.rol || '';

  const acciones = document.createElement('div');
  acciones.className = 'doc-acciones';

  const btnEditar = document.createElement('button');
  btnEditar.className = 'btn secundario btn-chico';
  btnEditar.type = 'button';
  btnEditar.textContent = 'Editar';
  btnEditar.addEventListener('click', () => abrirModalEdicion(uid, datos));

  const btnEliminar = document.createElement('button');
  btnEliminar.className = 'btn peligro btn-chico';
  btnEliminar.type = 'button';
  btnEliminar.textContent = 'Eliminar';
  btnEliminar.addEventListener('click', () => eliminarUsuario(uid, datos));

  // Restablecer contraseña: no aplica a cuentas que inician sesión con un correo real (esas la cambian ellas mismas)
  const btnPassword = document.createElement('button');
  btnPassword.className = 'btn secundario btn-chico';
  btnPassword.type = 'button';
  btnPassword.textContent = 'Contraseña';
  btnPassword.title = 'Restablecer la contraseña de este usuario';
  btnPassword.addEventListener('click', () => abrirModalPassword({ uid, datos }));

  if (puedeGestionar(datos)) {
    if (!(datos.usuario || '').includes('@')) acciones.appendChild(btnPassword);
    acciones.appendChild(btnEditar);
    acciones.appendChild(btnEliminar);
  }

  div.appendChild(avatar);
  div.appendChild(h3);
  div.appendChild(spanUsuario);
  div.appendChild(spanRol);
  div.appendChild(acciones);
  return div;
}

function renderizarListaUsuarios(snapshot) {
  listaUsuariosEl.innerHTML = '';

  if (snapshot.empty) {
    const vacio = document.createElement('p');
    vacio.className = 'lista-vacia';
    vacio.textContent = 'Todavía no hay usuarios registrados.';
    listaUsuariosEl.appendChild(vacio);
    return;
  }

  snapshot.forEach(doc => {
    listaUsuariosEl.appendChild(crearTarjetaUsuario(doc.id, doc.data()));
  });
}

/* ---------- Escucha en tiempo real de la colección "usuarios" ---------- */
let desuscribirUsuarios = null;
function detenerEscuchaUsuarios() {
  if (desuscribirUsuarios) { desuscribirUsuarios(); desuscribirUsuarios = null; }
}
function initEscuchaUsuarios() {
  detenerEscuchaUsuarios();
  desuscribirUsuarios = db.collection(APP_CONFIG.COLECCIONES.usuarios)
    .orderBy('nombre')
    .onSnapshot(
      renderizarListaUsuarios,
      err => {
        console.error('Error al cargar usuarios:', err);
        listaUsuariosEl.innerHTML = '<p class="lista-vacia">No se pudo cargar la lista de usuarios.</p>';
      }
    );
}

/* ==============================================================
   Abrir / cerrar el modal
   ============================================================== */
function abrirModalCreacion() {
  formUsuario.reset();
  ocultarErrorModal();
  usuarioUidEdicionInput.value = '';
  modalUsuarioTitulo.textContent = 'Agregar usuario';
  prepararRolesYModulos('', []);
  campoUsuario.disabled = false;
  camposPasswordDiv.hidden = false;
  campoPassword.required = true;
  campoPasswordConfirmar.required = true;
  modalUsuario.hidden = false;
  campoNombre.focus();
}

function abrirModalEdicion(uid, datos) {
  formUsuario.reset();
  ocultarErrorModal();
  usuarioUidEdicionInput.value = uid;
  modalUsuarioTitulo.textContent = 'Editar usuario';
  campoNombre.value = datos.nombre || '';
  campoUsuario.value = datos.usuario || '';
  campoUsuario.disabled = true; // no permitimos cambiar el usuario de acceso desde aquí
  prepararRolesYModulos(datos.rol, datos.modulos || []);
  camposPasswordDiv.hidden = true; // la contraseña no se edita desde este formulario
  campoPassword.required = false;
  campoPasswordConfirmar.required = false;
  modalUsuario.hidden = false;
  campoNombre.focus();
}

function cerrarModalUsuario() {
  modalUsuario.hidden = true;
  formUsuario.reset();
  ocultarErrorModal();
}

/* ==============================================================
   Guardar (crear o editar) usuario
   ============================================================== */
async function manejarSubmitUsuario(e) {
  e.preventDefault();
  ocultarErrorModal();

  const uidEdicion = usuarioUidEdicionInput.value;
  const nombre = campoNombre.value.trim();
  const rol = campoRol.value;
  const modulos = rol === APP_CONFIG.ROLES.USUARIO ? modulosSeleccionados() : [];

  if (!nombre) {
    mostrarErrorModal('Escribe el nombre completo.');
    return;
  }

  btnGuardarUsuario.disabled = true;
  const textoOriginalBoton = btnGuardarUsuario.textContent;
  btnGuardarUsuario.textContent = 'Guardando…';

  try {
    if (uidEdicion) {
      await guardarEdicionUsuario(uidEdicion, { nombre, rol, modulos });
    } else {
      await crearUsuarioNuevo({ nombre, rol, modulos });
    }
    cerrarModalUsuario();
  } catch (err) {
    console.error('Error al guardar usuario:', err);
    mostrarErrorModal(mensajeErrorGuardarUsuario(err));
  } finally {
    btnGuardarUsuario.disabled = false;
    btnGuardarUsuario.textContent = textoOriginalBoton;
  }
}

async function guardarEdicionUsuario(uid, { nombre, rol, modulos }) {
  await db.collection(APP_CONFIG.COLECCIONES.usuarios).doc(uid).update({ nombre, rol, modulos });
}

async function crearUsuarioNuevo({ nombre, rol, modulos }) {
  const usuario = normalizarNombreUsuario(campoUsuario.value);
  const password = campoPassword.value;
  const passwordConfirmar = campoPasswordConfirmar.value;

  if (!usuario || !/^[a-z0-9._-]{3,}$/.test(usuario)) {
    throw { code: 'validacion/usuario', message: 'El usuario debe tener al menos 3 caracteres (letras, números, puntos o guiones, sin espacios).' };
  }
  if (password.length < 6) {
    throw { code: 'validacion/password', message: 'La contraseña debe tener al menos 6 caracteres.' };
  }
  if (password !== passwordConfirmar) {
    throw { code: 'validacion/password-confirmar', message: 'Las contraseñas no coinciden.' };
  }

  // 1. Verificar que el nombre de usuario no esté en uso.
  const refUsuarioEmail = db.collection(APP_CONFIG.COLECCIONES.usuarioEmail).doc(usuario);
  const existente = await refUsuarioEmail.get();
  if (existente.exists) {
    throw { code: 'validacion/usuario-existe', message: 'Ese nombre de usuario ya está en uso.' };
  }

  const appSecundaria = obtenerAppSecundaria();
  const authSecundaria = appSecundaria.auth();

  // 2. Crear la cuenta en Firebase Authentication (en la app secundaria,
  //    así no se cierra la sesión del administrador en la app principal).
  let credencial = null, email = '';
  for (let intento = 0; intento < 20 && !credencial; intento++) {
    email = correoInternoDesdeUsuario(usuario, intento);
    try { credencial = await authSecundaria.createUserWithEmailAndPassword(email, password); }
    catch (err) { if (err.code !== 'auth/email-already-in-use') throw err; }   // cuenta técnica de un usuario eliminado: se prueba otro correo
  }
  if (!credencial) throw { code: 'validacion/usuario-existe', message: 'No se pudo crear el usuario. Prueba con otro nombre de usuario.' };
  const uid = credencial.user.uid;

  // 3. Crear los documentos en Firestore. Si algo falla aquí, deshacemos
  //    la cuenta de Authentication (todavía tenemos su sesión activa en
  //    la app secundaria, así que sí podemos borrarla) para no dejarla
  //    huérfana. Al final, pase lo que pase, cerramos esa sesión secundaria.
  try {
    const batch = db.batch();
    batch.set(refUsuarioEmail, { email });
    batch.set(db.collection(APP_CONFIG.COLECCIONES.usuarios).doc(uid), {
      usuario, nombre, rol, modulos, activo: true,
      creadoEn: firebase.firestore.FieldValue.serverTimestamp()
    });
    await batch.commit();
  } catch (errFirestore) {
    console.error('Falló Firestore tras crear la cuenta de Auth, revirtiendo la cuenta creada:', errFirestore);
    await credencial.user.delete().catch(errDelete => {
      console.error('No se pudo revertir la cuenta de Auth huérfana. Bórrala manualmente desde la consola:', email, errDelete);
    });
    throw errFirestore;
  } finally {
    await authSecundaria.signOut().catch(() => {});
  }
}

function mensajeErrorGuardarUsuario(err) {
  if (err.code && err.code.startsWith('validacion/')) return err.message;
  switch (err.code) {
    case 'auth/email-already-in-use':
      return 'Ese nombre de usuario ya está en uso.';
    case 'auth/weak-password':
      return 'La contraseña es muy débil (mínimo 6 caracteres).';
    case 'auth/network-request-failed':
      return 'No hay conexión con el servidor. Revisa tu internet.';
    default:
      return 'No se pudo guardar el usuario. Inténtalo de nuevo.';
  }
}

/* ==============================================================
   Cambiar / restablecer contraseña
   --------------------------------------------------------------
   · Mi contraseña: se pide la actual (Firebase lo exige), se cambia y se cierran TODAS las sesiones de la cuenta, incluida esta.
   · Contraseña de otro usuario (Super usuario; el Administrador solo para usuarios con rol Usuario): sin backend no se puede cambiar la
     clave de una cuenta ajena, así que se crea una cuenta nueva con la contraseña nueva, se pasa el perfil a ella y se borra el perfil
     anterior. Las sesiones abiertas de esa persona se cierran en el acto y su usuario de acceso sigue siendo el mismo.
   ============================================================== */
let pwObjetivo = null;   // { uid, datos } del usuario cuya contraseña se restablece; null = mi propia contraseña

function pwError(msg) { const e = document.getElementById('modalPasswordError'); e.textContent = msg || ''; e.hidden = !msg; }

function abrirModalPassword(objetivo) {
  pwObjetivo = objetivo || null;
  document.getElementById('formPassword').reset();
  pwError('');
  document.getElementById('modalPasswordTitulo').textContent = pwObjetivo ? `Restablecer contraseña · ${pwObjetivo.datos.nombre || pwObjetivo.datos.usuario}` : 'Cambiar mi contraseña';
  document.getElementById('modalPasswordAyuda').textContent = pwObjetivo
    ? 'Escribe la nueva contraseña. Se cerrarán todas las sesiones abiertas de este usuario y deberá entrar con la nueva.'
    : 'Se cerrarán todas tus sesiones abiertas, incluida esta, y tendrás que entrar con la nueva contraseña.';
  document.getElementById('pwActualWrap').hidden = !!pwObjetivo;
  document.getElementById('modalPassword').hidden = false;
  document.getElementById(pwObjetivo ? 'pwNueva' : 'pwActual').focus();
}

function cerrarModalPassword() {
  document.getElementById('modalPassword').hidden = true;
  document.getElementById('formPassword').reset();
  pwError('');
  pwObjetivo = null;
}

async function cambiarMiPassword(actual, nueva) {
  const user = auth.currentUser;
  if (!user || !user.email) throw { code: 'validacion/sesion', message: 'No hay una sesión activa.' };
  await user.reauthenticateWithCredential(firebase.auth.EmailAuthProvider.credential(user.email, actual));
  await user.updatePassword(nueva);
  // Sube la versión de sesión: las demás sesiones abiertas (y esta) se cierran solas
  try {
    await db.collection(APP_CONFIG.COLECCIONES.usuarios).doc(user.uid).update({
      sesionVersion: firebase.firestore.FieldValue.increment(1),
      passwordCambiadoEn: firebase.firestore.FieldValue.serverTimestamp()
    });
  } catch (err) { console.warn('No se pudo subir la versión de sesión (Firebase igualmente cierra las otras sesiones al renovar su token):', err); }
  await cerrarSesionForzada('Contraseña cambiada. Inicia sesión con la nueva contraseña.');
}

async function restablecerPasswordUsuario(uid, datos, password) {
  const refPerfil = db.collection(APP_CONFIG.COLECCIONES.usuarios).doc(uid);
  const snap = await refPerfil.get();
  if (!snap.exists) throw { code: 'validacion/no-existe', message: 'Ese usuario ya no existe.' };
  const perfil = snap.data();
  const emailViejo = (await buscarEmailPorUsuario(datos.usuario)) || '';
  const authSec = obtenerAppSecundaria().auth();
  let cred = null, emailNuevo = '';
  for (let intento = 0; intento < 30 && !cred; intento++) {
    emailNuevo = correoInternoDesdeUsuario(datos.usuario, intento);
    if (emailNuevo === emailViejo) continue;
    try { cred = await authSec.createUserWithEmailAndPassword(emailNuevo, password); }
    catch (err) { if (err.code !== 'auth/email-already-in-use') throw err; }
  }
  if (!cred) throw { code: 'validacion/sin-correo', message: 'No se pudo preparar la cuenta nueva. Inténtalo de nuevo.' };
  try {
    const batch = db.batch();
    batch.set(db.collection(APP_CONFIG.COLECCIONES.usuarios).doc(cred.user.uid), {
      ...perfil,
      sesionVersion: (perfil.sesionVersion || 0) + 1,
      passwordCambiadoEn: firebase.firestore.FieldValue.serverTimestamp(),
      passwordCambiadoPor: sesionActual ? sesionActual.nombre : ''
    });
    batch.set(db.collection(APP_CONFIG.COLECCIONES.usuarioEmail).doc(datos.usuario), { email: emailNuevo });
    batch.delete(refPerfil);                                  // al borrar el perfil anterior, sus sesiones abiertas se cierran
    await batch.commit();
  } catch (err) {
    await cred.user.delete().catch(() => {});                 // se deshace la cuenta nueva para no dejarla huérfana
    throw err;
  } finally { await authSec.signOut().catch(() => {}); }
}

async function manejarSubmitPassword(e) {
  e.preventDefault();
  const nueva = document.getElementById('pwNueva').value, conf = document.getElementById('pwConfirmar').value;
  const actual = document.getElementById('pwActual').value;
  if (!pwObjetivo && !actual) return pwError('Escribe tu contraseña actual.');
  if (nueva.length < 6) return pwError('La nueva contraseña debe tener al menos 6 caracteres.');
  if (nueva !== conf) return pwError('Las contraseñas no coinciden.');
  if (!pwObjetivo && nueva === actual) return pwError('La nueva contraseña debe ser distinta de la actual.');
  const btn = document.getElementById('btnGuardarPassword');
  btn.disabled = true;
  try {
    if (pwObjetivo) {
      const { uid, datos } = pwObjetivo;
      if (!puedeGestionar(datos)) throw { code: 'validacion/permiso', message: 'No tienes permiso para cambiar la contraseña de este usuario.' };
      await restablecerPasswordUsuario(uid, datos, nueva);
      cerrarModalPassword();
      alert(`Contraseña restablecida para ${datos.nombre || datos.usuario}. Sus sesiones abiertas se cerraron y debe entrar con la nueva contraseña.`);
    } else {
      await cambiarMiPassword(actual, nueva);
      cerrarModalPassword();
    }
  } catch (err) {
    console.error('Error al cambiar la contraseña:', err);
    if (err.code && err.code.startsWith('validacion/')) pwError(err.message);
    else if (['auth/wrong-password', 'auth/invalid-credential'].includes(err.code)) pwError('La contraseña actual no es correcta.');
    else if (err.code === 'auth/weak-password') pwError('La contraseña es muy débil (mínimo 6 caracteres).');
    else if (err.code === 'auth/too-many-requests') pwError('Demasiados intentos. Espera unos minutos e inténtalo de nuevo.');
    else if (err.code === 'auth/network-request-failed') pwError('No hay conexión con el servidor. Revisa tu internet.');
    else if (err.code === 'permission-denied') pwError('Las reglas de Firestore no permiten este cambio.');
    else pwError('No se pudo cambiar la contraseña. Inténtalo de nuevo.');
  } finally { btn.disabled = false; }
}

/* ==============================================================
   Eliminar usuario
   ============================================================== */
async function eliminarUsuario(uid, datos) {
  if (sesionActual && sesionActual.uid === uid) {
    alert('No puedes eliminar tu propio usuario mientras tienes la sesión iniciada.');
    return;
  }

  const confirmado = confirm(
    `¿Eliminar a "${datos.nombre || datos.usuario}"?\n\n` +
    `Dejará de poder iniciar sesión de inmediato. ` +
    `Su cuenta técnica seguirá existiendo en Firebase Authentication ` +
    `(puedes borrarla ahí manualmente si lo necesitas).`
  );
  if (!confirmado) return;

  try {
    const batch = db.batch();
    batch.delete(db.collection(APP_CONFIG.COLECCIONES.usuarios).doc(uid));
    if (datos.usuario) {
      batch.delete(db.collection(APP_CONFIG.COLECCIONES.usuarioEmail).doc(datos.usuario));
    }
    await batch.commit();
  } catch (err) {
    console.error('Error al eliminar usuario:', err);
    alert('No se pudo eliminar el usuario. Inténtalo de nuevo.');
  }
}

/* ==============================================================
   Inicialización
   ============================================================== */
function initUsuarios() {
  cachearElementosUsuarios();

  btnAgregarUsuario.addEventListener('click', abrirModalCreacion);
  formUsuario.addEventListener('submit', manejarSubmitUsuario);
  campoRol.addEventListener('change', actualizarVisibilidadModulos);

  document.getElementById('formPassword').addEventListener('submit', manejarSubmitPassword);
  document.querySelectorAll('[data-cerrar-password]').forEach(el => el.addEventListener('click', cerrarModalPassword));
  document.getElementById('btnCambiarPassword').addEventListener('click', e => { e.preventDefault(); abrirModalPassword(null); });

  modalUsuario.querySelectorAll('[data-cerrar-modal]').forEach(el => {
    el.addEventListener('click', cerrarModalUsuario);
  });
  document.addEventListener('keydown', e => {
    if (e.key === 'Escape' && !modalUsuario.hidden) cerrarModalUsuario();
  });

}

document.addEventListener('DOMContentLoaded', initUsuarios);
