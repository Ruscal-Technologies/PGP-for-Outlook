// Under jsdom, TextEncoder still produces Node's own Uint8Array, which is not
// an instance of jsdom's. OpenPGP.js checks instanceof while loading, so give
// jsdom tests the same class. Browsers only have one; this is test-only.
globalThis.Uint8Array = new TextEncoder().encode('').constructor;
