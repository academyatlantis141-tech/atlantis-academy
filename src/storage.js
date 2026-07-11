// Reemplaza el "window.storage" que solo existe dentro de Claude.
// Fuera de Claude, guardamos los datos en el localStorage del navegador
// del celular, así que la información queda en ese dispositivo/navegador.

const localStorageBackend = {
  async get(key) {
    const value = window.localStorage.getItem(key);
    if (value === null) {
      throw new Error(`No existe la clave: ${key}`);
    }
    return { key, value, shared: false };
  },
  async set(key, value) {
    window.localStorage.setItem(key, value);
    return { key, value, shared: false };
  },
  async delete(key) {
    window.localStorage.removeItem(key);
    return { key, deleted: true, shared: false };
  },
  async list(prefix = "") {
    const keys = Object.keys(window.localStorage).filter((k) => k.startsWith(prefix));
    return { keys, prefix, shared: false };
  },
};

if (typeof window !== "undefined" && !window.storage) {
  window.storage = localStorageBackend;
}

export default localStorageBackend;
