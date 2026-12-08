/* the apps now live in their own folders (prep/ maker/ cutter/ list/), each with its own offline helper.
   This old one removes itself and its cache. */
self.addEventListener("install",e=>self.skipWaiting());
self.addEventListener("activate",e=>{e.waitUntil(caches.keys().then(k=>Promise.all(k.map(x=>caches.delete(x)))).then(()=>self.registration.unregister()))});
