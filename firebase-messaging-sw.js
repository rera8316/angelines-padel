/* LIGA PÁDEL G24 — recibe los avisos al móvil (Firebase Cloud Messaging, 07-12-2026).
   Solo avisos: no guarda la app ni toca cómo se carga. La configuración de Firebase es pública por diseño. */
importScripts('https://www.gstatic.com/firebasejs/13.4.0/firebase-app-compat.js');
importScripts('https://www.gstatic.com/firebasejs/13.4.0/firebase-messaging-compat.js');
firebase.initializeApp({
  // Pega aquí la configuración web de TU proyecto de Firebase (la misma que FB_CFG en index.html)
  apiKey: '',
  authDomain: '',
  projectId: '',
  storageBucket: '',
  messagingSenderId: '',
  appId: ''
});
// Con la app cerrada, Firebase enseña el aviso él solo y, al tocarlo, abre la app.
firebase.messaging();
