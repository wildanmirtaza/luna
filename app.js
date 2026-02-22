// ===== IMPORT FIREBASE =====
import { initializeApp } from "https://www.gstatic.com/firebasejs/10.12.2/firebase-app.js";

import {
  getFirestore,
  collection,
  addDoc,
  getDocs,
  query,
  orderBy,
  Timestamp,
  serverTimestamp,
  doc,
  updateDoc
} from "https://www.gstatic.com/firebasejs/10.12.2/firebase-firestore.js";


// ===== CONFIG FIREBASE =====
const firebaseConfig = {
  apiKey: "AIzaSyBC5YMxa0t4A8F2N7En4Vb--GkJCYLFkpI",
  authDomain: "lunabyowudev.firebaseapp.com",
  projectId: "lunabyowudev",
  storageBucket: "lunabyowudev.firebasestorage.app",
  messagingSenderId: "1085640532832",
  appId: "1:1085640532832:web:81952a6564bfb71a5bf405"
};

const app = initializeApp(firebaseConfig);
const db = getFirestore(app);


// ===== ELEMENT =====
const form = document.getElementById("formJahit");

const tanggalMasuk = document.getElementById("tanggalMasuk");
const namaSales = document.getElementById("namaSales");
const namaCustomer = document.getElementById("namaCustomer");
const alamat = document.getElementById("alamat");
const noHp = document.getElementById("noHp");
const namaProduk = document.getElementById("namaProduk");
const size = document.getElementById("size");
const panjang = document.getElementById("panjang");
const lengan = document.getElementById("lengan");
const lingkarDada = document.getElementById("lingkarDada");
const note = document.getElementById("note");

const listData = document.getElementById("listData");


// ===== SUBMIT DATA =====
form.addEventListener("submit", async (e) => {
  e.preventDefault();

  try {
    const tanggalMasukValue = new Date(tanggalMasuk.value);

    await addDoc(collection(db, "jahit"), {
      tanggalMasuk: Timestamp.fromDate(tanggalMasukValue),

      namaSales: namaSales.value || "",
      namaCustomer: namaCustomer.value,
      alamat: alamat.value || "",
      noHp: noHp.value || "",
      namaProduk: namaProduk.value,
      size: size.value || "",

      panjang: Number(panjang.value) || 0,
      lengan: Number(lengan.value) || 0,
      lingkarDada: Number(lingkarDada.value) || 0,

      note: note.value || "",

      createdAt: serverTimestamp()
    });

    alert("Data berhasil disimpan ✅");

    form.reset();
    loadData();

  } catch (error) {
    console.error(error);
    alert("Terjadi kesalahan.");
  }
});


// ===== LOAD DATA =====
async function loadData() {
  listData.innerHTML = "";

  const q = query(
    collection(db, "jahit"),
    orderBy("createdAt", "desc")
  );

  const snapshot = await getDocs(q);

  snapshot.forEach((document) => {
    const data = document.data();
    const id = document.id;

    const tanggal = data.tanggalMasuk?.toDate().toLocaleDateString("id-ID");

    const row = `
      <tr>
        <td>${tanggal || "-"}</td>
        <td>${data.namaSales || "-"}</td>
        <td>${data.namaCustomer || "-"}</td>
        <td>${data.alamat || "-"}</td>
        <td>${data.noHp || "-"}</td>
        <td>${data.namaProduk || "-"}</td>
        <td>${data.size || "-"}</td>
        <td>${data.panjang || "-"}</td>
        <td>${data.lengan || "-"}</td>
        <td>${data.lingkarDada || "-"}</td>
        <td>${data.note || "-"}</td>
      </tr>
    `;

    listData.innerHTML += row;
  });
}

// ===== EXPORT TO EXCEL (XLSX) =====
window.exportToExcel = async function () {
  const q = query(
    collection(db, "jahit"),
    orderBy("createdAt", "desc")
  );

  const snapshot = await getDocs(q);

  let dataExport = [];

  snapshot.forEach((document) => {
    const data = document.data();

    dataExport.push({
      Tanggal: data.tanggalMasuk?.toDate().toLocaleDateString("id-ID") || "",
      Sales: data.namaSales || "",
      Customer: data.namaCustomer || "",
      Alamat: data.alamat || "",
      "No HP": data.noHp || "",
      Produk: data.namaProduk || "",
      Size: data.size || "",
      PJ: data.panjang || "",
      PL: data.lengan || "",
      LD: data.lingkarDada || "",
      Note: data.note || ""
    });
  });

  const worksheet = XLSX.utils.json_to_sheet(dataExport);
  const workbook = XLSX.utils.book_new();

  XLSX.utils.book_append_sheet(workbook, worksheet, "Data Jahit");

  const today = new Date().toISOString().split("T")[0];
  XLSX.writeFile(workbook, `Data_Jahit_Luna_${today}.xlsx`);
};

// ===== INIT LOAD =====
loadData();