// DATABASE INTERNAL
let dataAset = [];

// FUNGSI FORMAT UANG
const formatRp = (angka) => new Intl.NumberFormat('id-ID').format(Math.round(angka));

// FUNGSI DOWNLOAD TEMPLATE EXCEL
function downloadTemplate() {
    // Menggunakan relative path ke folder 'tempelate'
    const fileUrl = "tempelate/tempelate_asset_JJ.xlsx";
    
    const link = document.createElement("a");
    link.setAttribute("href", fileUrl);
    // Atribut download akan menyarankan nama file saat disimpan
    link.setAttribute("download", "tempelate_asset_JJ.xlsx");
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
}

// FUNGSI TAMBAH MANUAL
function tambahManual() {
    const nama = document.getElementById('m-nama').value;
    const kategori = document.getElementById('m-kategori').value;
    const umurInput = parseInt(document.getElementById('m-umur').value) || 0;
    const satuanUmur = document.getElementById('m-satuan-umur').value;
    const tglStr = document.getElementById('m-tgl').value; 
    const harga = parseFloat(document.getElementById('m-harga').value) || 0;
    const residu = parseFloat(document.getElementById('m-residu').value) || 0;

    if(!nama || !tglStr) return alert("Mohon lengkapi Nama Aset dan Tanggal Perolehan.");

    // Konversi ke Bulan secara seragam
    const umurBulan = satuanUmur === 'Tahun' ? umurInput * 12 : umurInput;

    dataAset.push({ 
        id: Date.now(), 
        nama, kategori, umurBulan, 
        tgl_tampil: tglStr, 
        tgl_kalkulasi: tglStr, 
        harga, residu 
    });
    
    document.getElementById('m-nama').value = ''; 
    document.getElementById('m-harga').value = 0;
    updateFilter(); 
    renderTable();
}

// FUNGSI PROSES PASTE EXCEL
function prosesExcel() {
    const rawText = document.getElementById('excel-input').value;
    const formatTgl = document.getElementById('excel-date-format').value;
    const satuanUmur = document.getElementById('excel-unit-format').value;
    
    if (!rawText.trim()) return;

    const rows = rawText.split('\n');
    rows.forEach(row => {
        const cols = row.split('\t');
        if (cols.length >= 6) {
            // Pembersihan Angka (Hapus titik ribuan, ganti koma jadi titik desimal)
            let hargaMentah = cols[4].replace(/\./g, '').replace(',', '.').replace(/[^0-9.-]/g, '');
            let harga = parseFloat(hargaMentah) || 0;
            
            let residuMentah = cols[5].replace(/\./g, '').replace(',', '.').replace(/[^0-9.-]/g, '');
            let residu = parseFloat(residuMentah) || 0;
            
            let umurInput = parseInt(cols[2]) || 0;
            let umurBulan = satuanUmur === 'Tahun' ? umurInput * 12 : umurInput;

            let tglMentah = cols[3].trim();
            let tglKalkulasi = '';

            // Logika Konversi Tanggal Cerdas
            try {
                let pemisah = tglMentah.includes('/') ? '/' : '-';
                let parts = tglMentah.split(pemisah);
                
                if (parts.length === 3) {
                    if (formatTgl === 'DD/MM/YYYY') {
                        tglKalkulasi = `${parts[2]}-${parts[1]}-${parts[0]}`; 
                    } else if (formatTgl === 'MM/DD/YYYY') {
                        tglKalkulasi = `${parts[2]}-${parts[0]}-${parts[1]}`; 
                    } else {
                        tglKalkulasi = tglMentah; 
                    }
                } else {
                    tglKalkulasi = tglMentah;
                }
            } catch (e) {
                tglKalkulasi = tglMentah;
            }
            
            if (cols[0]) {
                dataAset.push({
                    id: Date.now() + Math.random(),
                    nama: cols[0].trim(),
                    kategori: cols[1].trim(),
                    umurBulan: umurBulan,
                    tgl_tampil: tglMentah,
                    tgl_kalkulasi: tglKalkulasi,
                    harga: harga,
                    residu: residu
                });
            }
        }
    });
    document.getElementById('excel-input').value = '';
    updateFilter(); 
    renderTable();
}

function hapusAset(id) {
    dataAset = dataAset.filter(item => item.id !== id);
    renderTable();
}

function resetData() {
    if(confirm("Yakin ingin menghapus seluruh data dari tabel?")) {
        dataAset = [];
        updateFilter();
        renderTable();
    }
}

function updateFilter() {
    const select = document.getElementById('filter-kategori');
    const currentVal = select.value;
    select.innerHTML = '<option value="Semua">Tampilkan Semua Kategori</option>';
    const unikKat = [...new Set(dataAset.map(item => item.kategori))];
    unikKat.forEach(kat => { select.innerHTML += `<option value="${kat}">${kat}</option>`; });
    select.value = unikKat.includes(currentVal) ? currentVal : "Semua";
}

// FUNGSI COPY TABEL KE EXCEL
function copyTableToExcel() {
    // Sembunyikan kolom aksi agar Excel rapi
    const actionCells = document.querySelectorAll('.col-aksi');
    actionCells.forEach(cell => cell.style.display = 'none');

    const table = document.getElementById("audit-table");
    const range = document.createRange();
    range.selectNode(table);
    window.getSelection().removeAllRanges();
    window.getSelection().addRange(range);
    
    try {
        document.execCommand("copy");
        alert("✅ Tabel berhasil di-copy!\nSilakan buka Excel, klik di sel A1, lalu tekan Ctrl+V.");
    } catch (err) {
        alert("❌ Gagal meng-copy tabel.");
    }

    window.getSelection().removeAllRanges();
    actionCells.forEach(cell => cell.style.display = '');
}

// ENGINE KALKULASI UTAMA
function renderTable() {
    const tbody = document.getElementById('table-body');
    const cutOffStr = document.getElementById('audit-date').value;
    const filterVal = document.getElementById('filter-kategori').value;
    
    if(!cutOffStr) return;
    const tglCutOff = new Date(cutOffStr);
    
    tbody.innerHTML = '';
    let sHarga = 0, sAkum = 0, sNbv = 0;

    dataAset.forEach(aset => {
        if (filterVal !== "Semua" && aset.kategori !== filterVal) return;

        const tglBeli = new Date(aset.tgl_kalkulasi); 
        
        // Validasi Tanggal Error
        if (isNaN(tglBeli.getTime())) {
             tbody.innerHTML += `<tr><td colspan="9" class="text-center text-danger" style="background:#fee2e2">⚠️ Format Tanggal "${aset.tgl_tampil}" pada aset "${aset.nama}" tidak dikenali.</td></tr>`;
             return;
        }

        const isPending = tglBeli > tglCutOff;
        let akumulasi = 0, nbv = 0, bulanBerlalu = 0;
        const maxBulan = aset.umurBulan;

        // LOGIKA ANTI-NaN & BULAN PENUH (+1)
        if (aset.harga === 0 || maxBulan === 0) {
            akumulasi = 0;
            nbv = 0;
            // Tetap tampilkan masa berlalu meski nilai 0
            bulanBerlalu = isPending ? 0 : Math.max(0, (tglCutOff.getFullYear() - tglBeli.getFullYear()) * 12 - tglBeli.getMonth() + tglCutOff.getMonth() + 1);
        } 
        else if (!isPending) {
            // Hitungan +1 untuk memastikan bulan perolehan dihitung 1 bulan penuh
            bulanBerlalu = (tglCutOff.getFullYear() - tglBeli.getFullYear()) * 12 - tglBeli.getMonth() + tglCutOff.getMonth() + 1;
            if(bulanBerlalu <= 0) bulanBerlalu = 0; // Seharusnya tidak terjadi karena sudah di-filter !isPending

            const bulanSusut = Math.min(bulanBerlalu, maxBulan);
            akumulasi = ((aset.harga - aset.residu) / maxBulan) * bulanSusut;
            nbv = Math.max(aset.harga - akumulasi, aset.residu);
        }

        sHarga += aset.harga; sAkum += akumulasi; sNbv += nbv;

        // RENDER BARIS
        tbody.innerHTML += `
            <tr style="${isPending ? 'background-color: #f8fafc; color: #adb5bd;' : ''}">
                <td>${aset.nama}</td>
                <td>${aset.kategori}</td>
                <td>${aset.tgl_tampil}</td>
                <td class="text-right" style="${!isPending ? 'font-weight:600;' : ''}">${formatRp(aset.harga)}</td>
                <td class="text-center">${isPending ? '0' : Math.min(bulanBerlalu, maxBulan)} / ${maxBulan} Bln</td>
                <td class="text-right ${isPending || akumulasi === 0 ? 'text-muted' : 'text-danger'}">${akumulasi === 0 ? '0' : `(${formatRp(akumulasi)})`}</td>
                <td class="text-right ${isPending || nbv === 0 ? 'text-muted' : 'text-success'}" style="${!isPending && nbv !== 0 ? 'font-weight:600;' : ''}">${formatRp(nbv)}</td>
                <td class="text-center">
                    <span class="status-badge ${isPending ? 'bg-pending' : 'bg-active'}">${isPending ? 'Belum Diperoleh' : 'Aktif'}</span>
                </td>
                <td class="text-center col-aksi">
                    <button class="btn btn-danger-sm" onclick="hapusAset(${aset.id})">Hapus</button>
                </td>
            </tr>
        `;
    });

    // UPDATE ANGKA DI KERTAS KERJA
    document.getElementById('tot-harga').innerText = formatRp(sHarga);
    document.getElementById('tot-akum').innerText = `(${formatRp(sAkum)})`;
    document.getElementById('tot-nbv').innerText = formatRp(sNbv);

    // UPDATE KARTU SUMMARY BESAR
    document.getElementById('sum-harga').innerText = `Rp ${formatRp(sHarga)}`;
    document.getElementById('sum-akum').innerText = `(Rp ${formatRp(sAkum)})`;
    document.getElementById('sum-nbv').innerText = `Rp ${formatRp(sNbv)}`;
}

// Inisialisasi Pertama
window.onload = renderTable;