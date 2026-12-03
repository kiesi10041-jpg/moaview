const scope = self.registration.scope;
const inboxName = 'moaview-shared-files-v1';
self.addEventListener('install', event => event.waitUntil(self.skipWaiting()));
self.addEventListener('activate', event => event.waitUntil(self.clients.claim()));
self.addEventListener('fetch', event => {
  if (event.request.method === 'POST' && event.request.url === new URL('share-file', scope).href) {
    event.respondWith(receiveFiles(event.request));
  }
});
async function receiveFiles(request) {
  const destination = new URL(scope);
  try {
    const files = (await request.formData()).getAll('documents').filter(file => file instanceof File);
    if (!files.length || files.length > 12 || files.some(file => file.size > 60 * 1048576) ||
        files.reduce((total, file) => total + file.size, 0) > 180 * 1048576) throw new Error('Invalid file batch');
    const id = crypto.randomUUID();
    const inbox = await caches.open(inboxName);
    const payload = new FormData();
    for (const file of files) payload.append('documents', file);
    await inbox.put(new URL('shared/' + id, scope), new Response(payload));
    destination.searchParams.set('shared', id);
  } catch {
    destination.searchParams.set('shared', 'error');
  }
  return Response.redirect(destination.href, 303);
}
