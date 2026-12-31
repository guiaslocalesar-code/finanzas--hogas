"use strict";

self.addEventListener("push", (event) => {
  event.waitUntil(self.registration.showNotification("Finanzas Hogar", {
    body: "Tenés avisos nuevos. Abrí la app para verlos.",
    tag: "finanzas-hogar",
    renotify: false
  }));
});

self.addEventListener("notificationclick", (event) => {
  event.notification.close();
  event.waitUntil((async () => {
    const target = new URL("/?avisos=1", self.location.origin).href;
    const windows = await clients.matchAll({ type: "window", includeUncontrolled: true });
    const app = windows.find(client => new URL(client.url).pathname === "/");
    if (app) {
      await app.focus();
      app.postMessage("abrir-avisos-hogar");
    } else {
      await clients.openWindow(target);
    }
  })());
});
