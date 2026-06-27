import { openDB } from "idb";

const DB_NAME = "excel-maintain-db";
const STORE_NAME = "excel-data";

export const dbPromise = openDB(DB_NAME, 1, {
  upgrade(db) {
    if (!db.objectStoreNames.contains(STORE_NAME)) {
      db.createObjectStore(STORE_NAME);
    }
  },
});

export const saveData = async (key, value) => {
  const db = await dbPromise;
  await db.put(STORE_NAME, value, key);
};

export const getData = async (key) => {
  const db = await dbPromise;
  return db.get(STORE_NAME, key);
};

export const deleteData = async (key) => {
  const db = await dbPromise;
  return db.delete(STORE_NAME, key);
};