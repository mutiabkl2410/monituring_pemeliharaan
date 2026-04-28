import pandas as pd
import json
import os
from datetime import datetime
import glob

def format_date(val):
    if pd.isna(val): return ""
    if isinstance(val, datetime): return val.strftime("%d/%m/%Y")
    return str(val).strip()

def excel_to_html(excel_file, output_html):
    print("🔍 Mencari file Excel...")
    
    # Auto-detect file Excel
    if not os.path.exists(excel_file):
        excel_files = glob.glob("*.xlsx") + glob.glob("*.xls")
        if excel_files:
            excel_file = excel_files[0]
            print(f"✅ File ditemukan: {excel_file}")
        else:
            print("❌ File Excel tidak ditemukan di folder ini!")
            print("📁 File yang ada di folder:")
            for f in os.listdir('.'):
                print(f"   - {f}")
            return
    
    print(f"📖 Membaca {excel_file}...")
    
    try:
        df = pd.read_excel(excel_file, engine='openpyxl', header=0)
        print(f"✅ Berhasil membaca {len(df)} baris data")
    except Exception as e:
        print(f"❌ Error membaca file: {e}")
        return

    # Mapping kolom
    col_map = {
        'No': 'no', 'Nomor Berkas': 'noBerkas', 'Jenis Permohonan': 'jenis',
        'pemohon': 'pemohon', 'Kuasa dari': 'kuasa', 'Kelurahan': 'kelurahan',
        'No Hak': 'noHak', 'No Akta': 'noAkta', 'Berkas diterima': 'tglTerima',
        'Petugas': 'petugas'
    }
    
    stages = ['periksa','spa','loket','entry','sps','no_sttd','alih_bt','alih_su',
              'catatan','kasubsi','kasi','kakan','petugas2','cetak','loket2','arsip']
    extra = {'Tgl kembali': 'tglKembali', 'Keterangan Berkas kembali': 'alasan'}
    
    # Auto-mapping kolom tahapan
    for i, col in enumerate(df.columns[10:26]):
        if i < 16:
            col_map[col] = stages[i]
    col_map.update(extra)

    df = df.rename(columns=col_map)
    final_cols = list(col_map.values())
    
    # Filter hanya kolom yang ada
    available_cols = [c for c in final_cols if c in df.columns]
    df = df[available_cols]

    # Convert ke JSON
    data = []
    for _, row in df.iterrows():
        d = {}
        for col in available_cols:
            d[col] = format_date(row[col])
        data.append(d)

    json_data = json.dumps(data, ensure_ascii=False)
    
    # Template HTML (sama seperti sebelumnya)
    html_template = f"""<!DOCTYPE html>
<html lang="id">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>Monitoring Pemeliharaan Berkas</title>
  <script src="https://cdn.tailwindcss.com"></script>
  <link href="https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700&display=swap" rel="stylesheet">
  <link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.4.0/css/all.min.css">
  <style>
    :root {{ --bg: #FFFBEB; --card: #FEF9C3; --accent: #EAB308; --text: #422006; }}
    body {{ font-family: 'Plus Jakarta Sans', sans-serif; background: linear-gradient(135deg, #FFFBEB 0%, #FDE68A 40%, #FEF9C3 100%); color: var(--text); min-height: 100vh; }}
    .glass {{ background: rgba(254, 243, 199, 0.65); backdrop-filter: blur(16px); border: 1px solid rgba(250, 204, 21, 0.3); box-shadow: 0 8px 32px rgba(234, 179, 8, 0.15); }}
    .btn-primary {{ background: linear-gradient(135deg, #FBBF24 0%, #D97706 100%); color: #422006; transition: all 0.2s; }}
    .btn-primary:hover {{ transform: translateY(-2px); box-shadow: 0 6px 15px rgba(234, 179, 8, 0.3); }}
    .table-row {{ transition: background 0.15s; cursor: pointer; }}
    .table-row:hover {{ background: rgba(254, 243, 199, 0.8); }}
    input, select {{ background: rgba(255,255,255,0.8); border: 1px solid #FDE68A; }}
    input:focus, select:focus {{ outline: none; border-color: #D97706; box-shadow: 0 0 0 2px rgba(234,179,8,0.2); }}
  </style>
</head>
<body class="p-4 md:p-8">
  <div class="max-w-[95%] mx-auto mb-6">
    <div class="flex flex-col md:flex-row justify-between items-start md:items-center mb-6 gap-4">
      <div>
        <h1 class="text-3xl font-bold text-amber-800 tracking-tight flex items-center gap-2"><i class="fa-solid fa-folder-open text-amber-500"></i> Monitoring Pemeliharaan Berkas</h1>
        <p class="text-amber-700/80 mt-1 text-sm">Sistem pelacakan modern dengan {len(data)} data berkas</p>
      </div>
      <button onclick="exportCSV()" class="bg-white text-amber-800 px-4 py-2.5 rounded-xl border border-amber-200 hover:bg-amber-50 transition shadow-sm flex items-center gap-2"><i class="fa-solid fa-file-export"></i> Export CSV</button>
    </div>

    <div class="grid grid-cols-1 md:grid-cols-4 gap-4 mb-6">
      <div class="glass p-5 rounded-2xl"><p class="text-amber-700 text-sm font-medium">Total Berkas</p><h3 id="stat-total" class="text-3xl font-bold text-amber-900 mt-1">0</h3></div>
      <div class="glass p-5 rounded-2xl"><p class="text-amber-700 text-sm font-medium">Sedang Proses</p><h3 id="stat-proses" class="text-3xl font-bold text-amber-600 mt-1">0</h3></div>
      <div class="glass p-5 rounded-2xl"><p class="text-amber-700 text-sm font-medium">Selesai Cetak</p><h3 id="stat-selesai" class="text-3xl font-bold text-emerald-600 mt-1">0</h3></div>
      <div class="glass p-5 rounded-2xl"><p class="text-amber-700 text-sm font-medium">Dikembalikan</p><h3 id="stat-kembali" class="text-3xl font-bold text-rose-600 mt-1">0</h3></div>
    </div>

    <div class="glass p-4 rounded-2xl mb-6 flex flex-wrap gap-3 items-center">
      <div class="relative flex-1 min-w-[200px]">
        <i class="fa-solid fa-magnifying-glass absolute left-3 top-3 text-amber-400"></i>
        <input id="search" type="text" placeholder="Cari nama, no berkas, kelurahan..." class="w-full pl-10 pr-4 py-2.5 rounded-xl" oninput="applyFilters()">
      </div>
      <select id="f-status" class="px-4 py-2.5 rounded-xl" onchange="applyFilters()"><option value="">Semua Status</option><option>Proses</option><option>Selesai</option><option>Kembali</option></select>
      <select id="f-petugas" class="px-4 py-2.5 rounded-xl" onchange="applyFilters()"><option value="">Semua Petugas</option></select>
      <select id="f-jenis" class="px-4 py-2.5 rounded-xl" onchange="applyFilters()"><option value="">Semua Jenis</option></select>
    </div>

    <div class="glass rounded-2xl overflow-hidden shadow-sm">
      <div class="overflow-x-auto">
        <table class="w-full text-left">
          <thead class="bg-amber-100/50 text-amber-800 text-sm font-semibold border-b border-amber-200">
            <tr><th class="p-4">No</th><th class="p-4">No. Berkas</th><th class="p-4">Jenis</th><th class="p-4">Pemohon</th><th class="p-4">Kelurahan</th><th class="p-4">Petugas</th><th class="p-4">Tgl Terima</th><th class="p-4">Status</th></tr>
          </thead>
          <tbody id="tbody" class="divide-y divide-amber-100"></tbody>
        </table>
      </div>
    </div>
  </div>

  <script>
    const data = {json_data};
    let filtered = [...data];

    function getStatus(d) {{
      if(d.alasan && d.alasan.trim() !== "") return "Kembali";
      return d.arsip ? "Selesai" : "Proses";
    }}

    function render() {{
      const tbody = document.getElementById('tbody');
      tbody.innerHTML = '';
      filtered.forEach((d, idx) => {{
        const status = getStatus(d);
        const cls = status==='Selesai'?'bg-emerald-100 text-emerald-700':status==='Kembali'?'bg-rose-100 text-rose-700':'bg-amber-100 text-amber-700';
        tbody.innerHTML += `<tr class="table-row border-b border-amber-100/50">
          <td class="p-4 font-medium">${{idx+1}}</td>
          <td class="p-4 font-mono font-bold text-amber-800">${{d.noBerkas || '-'}}</td>
          <td class="p-4 text-sm">${{d.jenis}}</td>
          <td class="p-4 font-semibold">${{d.pemohon}}</td>
          <td class="p-4 text-sm">${{d.kelurahan}}</td>
          <td class="p-4"><span class="bg-white/60 px-2 py-1 rounded-md text-xs font-medium border border-amber-200">${{d.petugas || '-'}}</span></td>
          <td class="p-4 text-sm text-amber-800/80">${{d.tglTerima || '-'}}</td>
          <td class="p-4"><span class="px-2.5 py-1 rounded-full text-xs font-bold ${{cls}}">${{status}}</span></td>
        </tr>`;
      }});
      updateStats(); updateFilters();
    }}

    function updateStats() {{
      document.getElementById('stat-total').textContent = data.length;
      document.getElementById('stat-proses').textContent = data.filter(d => getStatus(d)==='Proses').length;
      document.getElementById('stat-selesai').textContent = data.filter(d => getStatus(d)==='Selesai').length;
      document.getElementById('stat-kembali').textContent = data.filter(d => getStatus(d)==='Kembali').length;
    }}

    function updateFilters() {{
      const pet = [...new Set(data.map(d => d.petugas).filter(Boolean))].sort();
      const jen = [...new Set(data.map(d => d.jenis).filter(Boolean))].sort();
      const pSel = document.getElementById('f-petugas');
      const jSel = document.getElementById('f-jenis');
      if(pSel.options.length === 1) pet.forEach(p => pSel.add(new Option(p, p)));
      if(jSel.options.length === 1) jen.forEach(j => jSel.add(new Option(j, j)));
    }}

    function applyFilters() {{
      const q = document.getElementById('search').value.toLowerCase();
      const fStat = document.getElementById('f-status').value;
      const fPet = document.getElementById('f-petugas').value;
      const fJen = document.getElementById('f-jenis').value;
      filtered = data.filter(d => {{
        const matchQ = !q || (d.pemohon && d.pemohon.toLowerCase().includes(q)) || (d.noBerkas && d.noBerkas.toLowerCase().includes(q)) || (d.kelurahan && d.kelurahan.toLowerCase().includes(q));
        return matchQ && (!fStat || getStatus(d)===fStat) && (!fPet || d.petugas===fPet) && (!fJen || d.jenis===fJen);
      }});
      render();
    }}

    function exportCSV() {{
      const headers = ["No","No Berkas","Jenis","Pemohon","Kelurahan","Petugas","Tanggal Terima","Status"];
      const rows = filtered.map((d,i) => [i+1, d.noBerkas, d.jenis, d.pemohon, d.kelurahan, d.petugas, d.tglTerima, getStatus(d)]);
      const csv = [headers, ...rows].map(r => r.join(",")).join("\\n");
      const blob = new Blob([csv], {{type: 'text/csv'}});
      const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = 'monitoring_berkas.csv'; a.click();
    }}

    render();
  </script>
</body>
</html>"""

    with open(output_html, 'w', encoding='utf-8') as f:
        f.write(html_template)
    
    print(f"\n🎉 Selesai!")
    print(f"📄 File HTML: {output_html}")
    print(f"📊 Total data: {len(data)} baris")
    print(f"\n🌐 Buka file {output_html} di browser untuk melihat hasilnya!")

if __name__ == "__main__":
    excel_to_html("monitoring pemeliharaan.xlsx", "index.html")