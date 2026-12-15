/* LIGA PÁDEL G24 — recibe los avisos al móvil (Firebase Cloud Messaging).
   La configuración llega en la dirección con la que la app registra este archivo (?cfg=…), que a su vez la saca de la hoja. */
importScripts('https://www.gstatic.com/firebasejs/13.4.0/firebase-app-compat.js');
importScripts('https://www.gstatic.com/firebasejs/13.4.0/firebase-messaging-compat.js');
let cfg = null;
try { cfg = JSON.parse(new URL(self.location.href).searchParams.get('cfg') || 'null'); } catch (e) {}
if (cfg && cfg.apiKey) {
  firebase.initializeApp(cfg);
  // Con la app cerrada, Firebase enseña el aviso él solo y, al tocarlo, abre la app.
  firebase.messaging();
}
