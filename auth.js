
let sesionActual = null; // Perfil del usuario logueado: { uid, usuario, nombre, rol, ... }
let desuscribirPerfil = null;   // escucha en vivo del perfil propio: cierra la sesión si cambian la contraseña o eliminan el usuario
let avisoLogin = null;          // mensaje que se muestra en la pantalla de login tras un cierre forzado
let loginManual = false;        // true justo después de escribir usuario y contraseña (reinicia la versión de sesión de este equipo)

/* Cierra la sesión de este equipo y muestra un aviso en el login. */
async function cerrarSesionForzada(mensaje) {
  avisoLogin = mensaje || null;
  try { await auth.signOut(); } catch (err) { console.error('Error al cerrar sesión:', err); }
}

/* sesionVersion (en usuarios/{uid}) sube cada vez que se cambia la contraseña. Si cambia, todas las sesiones abiertas se cierran. */
function vigilarSesion(perfil) {
  if (desuscribirPerfil) { desuscribirPerfil(); desuscribirPerfil = null; }
  const base = perfil.sesionVersion || 0;
  desuscribirPerfil = db.collection(APP_CONFIG.COLECCIONES.usuarios).doc(perfil.uid).onSnapshot(snap => {
    if (!snap.exists || snap.data().activo === false) { cerrarSesionForzada('Tu acceso fue modificado. Inicia sesión de nuevo.'); return; }
    if ((snap.data().sesionVersion || 0) !== base) cerrarSesionForzada('Se cambió la contraseña de tu cuenta. Inicia sesión con la nueva contraseña.');
  }, err => console.error('No se pudo vigilar la sesión:', err));
}

/* ---------- Referencias al DOM (se llenan en initAuth) ---------- */
let loginScreen, appShell, formLogin, loginUsuarioInput, loginPasswordInput,
    loginError, btnLogin, btnLoginTexto, btnCerrarSesion,
    usuarioNombreEl, usuarioRolEl, usuarioAvatarEl;

function cachearElementosAuth() {
  loginScreen = document.getElementById('loginScreen');
  appShell = document.getElementById('appShell');
  formLogin = document.getElementById('formLogin');
  loginUsuarioInput = document.getElementById('loginUsuario');
  loginPasswordInput = document.getElementById('loginPassword');
  loginError = document.getElementById('loginError');
  btnLogin = document.getElementById('btnLogin');
  btnLoginTexto = document.getElementById('btnLoginTexto');
  btnCerrarSesion = document.getElementById('btnCerrarSesion');
  usuarioNombreEl = document.getElementById('usuarioNombre');
  usuarioRolEl = document.getElementById('usuarioRol');
  usuarioAvatarEl = document.getElementById('usuarioAvatar');
}

/* ==============================================================
   Utilidades
   ============================================================== */
function normalizarUsuario(usuario) {
  return usuario.trim().toLowerCase();
}

function iniciales(nombre) {
  return nombre.split(' ').filter(Boolean).slice(0, 2)
    .map(palabra => palabra[0].toUpperCase()).join('') || '--';
}

function mostrarErrorLogin(mensaje) {
  loginError.textContent = mensaje;
  loginError.hidden = false;
}

function ocultarErrorLogin() {
  loginError.hidden = true;
  loginError.textContent = '';
}

function ponerCargandoLogin(cargando) {
  btnLogin.disabled = cargando;
  btnLoginTexto.textContent = cargando ? 'Ingresando…' : 'Iniciar sesión';
}

/* ==============================================================
   Mostrar / ocultar pantallas
   ============================================================== */
function mostrarApp() {
  loginScreen.hidden = true;
  appShell.hidden = false;
}

function mostrarLogin() {
  appShell.hidden = true;
  loginScreen.hidden = false;
  formLogin.reset();
  ocultarErrorLogin();
  ponerCargandoLogin(false);
  loginUsuarioInput.focus();
}

function ocultarSplash() {
  const splash = document.getElementById('bootSplash');
  if (splash) splash.hidden = true;
}

/* ==============================================================
   Pintar los datos del usuario logueado en la topbar
   ============================================================== */
function pintarUsuarioEnUI(perfil) {
  usuarioNombreEl.textContent = perfil.nombre || perfil.usuario;
  usuarioRolEl.textContent = perfil.rol || '';
  usuarioAvatarEl.textContent = iniciales(perfil.nombre || perfil.usuario);
}

/* ==============================================================
   Firestore: usuario -> correo / perfil
   ============================================================== */
async function buscarEmailPorUsuario(usuario) {
  const doc = await db.collection(APP_CONFIG.COLECCIONES.usuarioEmail).doc(usuario).get();
  if (!doc.exists) return null;
  return doc.data().email || null;
}

async function cargarPerfilUsuario(uid) {
  const doc = await db.collection(APP_CONFIG.COLECCIONES.usuarios).doc(uid).get();
  if (!doc.exists) return null;
  return { uid, ...doc.data() };
}

async function crearPerfilSuperUsuario(firebaseUser) {
  const datos = { usuario: firebaseUser.email.toLowerCase(), nombre: 'Super usuario', rol: APP_CONFIG.ROLES.SUPER, activo: true, modulos: [] };
  try {
    await db.collection(APP_CONFIG.COLECCIONES.usuarios).doc(firebaseUser.uid).set({
      ...datos, creadoEn: firebase.firestore.FieldValue.serverTimestamp()
    });
    return { uid: firebaseUser.uid, ...datos };
  } catch (err) {
    console.error('No se pudo crear el perfil del super usuario (¿publicaste las reglas?):', err);
    return null;
  }
}

/* ==============================================================
   Envío del formulario de login
   ============================================================== */
async function manejarSubmitLogin(e) {
  e.preventDefault();
  ocultarErrorLogin();

  const usuario = normalizarUsuario(loginUsuarioInput.value);
  const password = loginPasswordInput.value;

  if (!usuario || !password) {
    mostrarErrorLogin('Escribe tu usuario y tu contraseña.');
    return;
  }

  ponerCargandoLogin(true);
  try {
    const email = usuario.includes('@') ? usuario : await buscarEmailPorUsuario(usuario);
    if (!email) {
      // Mensaje genérico a propósito: no revelamos si el usuario existe.
      mostrarErrorLogin('Usuario o contraseña incorrectos.');
      return;
    }
    loginManual = true;
    await auth.signInWithEmailAndPassword(email, password);
    // A partir de aquí, onAuthStateChanged (más abajo) se encarga de
    // cargar el perfil y mostrar la aplicación.
  } catch (err) {
    console.error('Error al iniciar sesión:', err);
    mostrarErrorLogin(mensajeErrorAuth(err));
  } finally {
    ponerCargandoLogin(false);
  }
}

function mensajeErrorAuth(err) {
  switch (err.code) {
    case 'auth/wrong-password':
    case 'auth/user-not-found':
    case 'auth/invalid-credential':
    case 'auth/invalid-email':
      return 'Usuario o contraseña incorrectos.';
    case 'auth/too-many-requests':
      return 'Demasiados intentos. Espera unos minutos e inténtalo de nuevo.';
    case 'auth/network-request-failed':
      return 'No hay conexión con el servidor. Revisa tu internet.';
    case 'auth/user-disabled':
      return 'Este usuario está deshabilitado. Contacta a un administrador.';
    default:
      return 'No se pudo iniciar sesión. Inténtalo de nuevo.';
  }
}

/* ==============================================================
   Cerrar sesión
   ============================================================== */
async function manejarCerrarSesion(e) {
  e.preventDefault();
  try {
    await auth.signOut();
    // onAuthStateChanged se encarga de mostrar la pantalla de login.
  } catch (err) {
    console.error('Error al cerrar sesión:', err);
  }
}

/* ==============================================================
   Escucha del estado de sesión (mantiene la sesión al recargar)
   ============================================================== */
function initEscuchaSesion() {
  auth.onAuthStateChanged(async firebaseUser => {
    if (firebaseUser) {
      const esPrincipal = (firebaseUser.email || '').toLowerCase() === APP_CONFIG.SUPER_USUARIO_EMAIL;
      let perfil = null;
      try {
        perfil = await cargarPerfilUsuario(firebaseUser.uid);
        if (!perfil && esPrincipal) perfil = await crearPerfilSuperUsuario(firebaseUser);
      } catch (err) {
        console.error('No se pudo cargar el perfil:', err);
        await auth.signOut().catch(() => {});
        mostrarLogin();
        mostrarErrorLogin('No se pudo cargar tu perfil. Revisa tu conexión e inténtalo de nuevo.');
        ocultarSplash();
        return;
      }
      if (perfil && esPrincipal) perfil.rol = APP_CONFIG.ROLES.SUPER;
      if (!perfil || perfil.activo === false) {
        // Existe una cuenta válida en Firebase Auth pero no tiene
        // perfil en Firestore (usuarios/{uid}) — no debería pasar
        // si seguiste los pasos de creación del usuario semilla.
        console.error('No se encontró el perfil en Firestore para este usuario.');
        await auth.signOut();
        mostrarLogin();
        mostrarErrorLogin('Tu cuenta no tiene un perfil configurado. Contacta a un administrador.');
        ocultarSplash();
        return;
      }
      // Sesión guardada en este equipo: si la contraseña cambió después de abrirla, se cierra (sin tener que esperar a que venza el token)
      const claveVersion = 'adma_sv_' + firebaseUser.uid, versionActual = perfil.sesionVersion || 0;
      let guardada = null;
      try { guardada = loginManual ? null : localStorage.getItem(claveVersion); } catch (e) { /* sin almacenamiento */ }
      loginManual = false;
      if (guardada !== null && Number(guardada) !== versionActual) {
        avisoLogin = 'Se cambió la contraseña de tu cuenta. Inicia sesión con la nueva contraseña.';
        await auth.signOut();
        return;
      }
      try { localStorage.setItem(claveVersion, String(versionActual)); } catch (e) { /* sin almacenamiento */ }
      sesionActual = perfil;
      vigilarSesion(perfil);
      pintarUsuarioEnUI(perfil);
      if (typeof aplicarPermisosPorRol === 'function') aplicarPermisosPorRol(perfil);
      mostrarApp();
    } else {
      sesionActual = null;
      if (desuscribirPerfil) { desuscribirPerfil(); desuscribirPerfil = null; }
      if (typeof alCerrarSesion === 'function') alCerrarSesion();
      mostrarLogin();
      if (avisoLogin) { mostrarErrorLogin(avisoLogin); avisoLogin = null; }
    }
    ocultarSplash();
  });
}

/* ==============================================================
   Inicialización
   ============================================================== */
function initAuth() {
  cachearElementosAuth();
  formLogin.addEventListener('submit', manejarSubmitLogin);
  btnCerrarSesion.addEventListener('click', manejarCerrarSesion);
  initEscuchaSesion();
}

document.addEventListener('DOMContentLoaded', initAuth);
