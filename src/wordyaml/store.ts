// Remembers the chosen Word template in this browser only (IndexedDB). Storage can be blocked; the app then works without it.
export interface SavedTemplate { name: string; bytes: ArrayBuffer }

function run<Result>(mode: IDBTransactionMode, action: (store: IDBObjectStore) => IDBRequest): Promise<Result | undefined> {
  return new Promise((resolve) => {
    try {
      const open = indexedDB.open('word-template', 1)
      open.onupgradeneeded = () => { open.result.createObjectStore('template') }
      open.onerror = () => resolve(undefined)
      open.onsuccess = () => {
        const transaction = open.result.transaction('template', mode), request = action(transaction.objectStore('template'))
        transaction.oncomplete = () => { open.result.close(); resolve(request.result as Result) }
        transaction.onabort = transaction.onerror = () => { open.result.close(); resolve(undefined) }
      }
    } catch { resolve(undefined) }
  })
}
export const loadTemplate = () => run<SavedTemplate>('readonly', (store) => store.get('word'))
export const saveTemplate = (template: SavedTemplate) => run<IDBValidKey>('readwrite', (store) => store.put(template, 'word'))
export const forgetTemplate = () => run<undefined>('readwrite', (store) => store.delete('word'))
