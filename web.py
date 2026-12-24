"""Antarmuka web lokal. Jalankan: python web.py  (assistant.py harus satu folder)."""
import io
import json
import sys
import threading
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

import assistant as a

PORT = 8765
HOST = f"127.0.0.1:{PORT}"
HALAMAN = Path(getattr(sys, "_MEIPASS", Path(__file__).parent)) / "index.html"
kunci = threading.Lock()  # satu akses Excel dalam satu waktu
draf, info = [], {"pesan": "", "sibuk": False, "id": 0}


def pekerja_radar():
    while True:
        teks = a.antrean_clipboard.get()
        info.update(sibuk=True, pesan="")
        try:
            meta = a.ekstrak(teks)
            if meta.is_metadata:
                info["id"] += 1
                draf.append({"id": info["id"], **a.rapikan(meta).model_dump()})
            else:
                info["pesan"] = "Teks itu bukan metadata video."
        except Exception as e:
            info["pesan"] = a.jelaskan_error(e) + " Klik Ambil clipboard untuk mencoba lagi."
        info["sibuk"] = False


def simpan(d):
    meta = a.Metadata(is_metadata=True, description=d["description"].strip(),
                      keywords=[k.strip() for k in d["keywords"].split(",") if k.strip()],
                      categories=d["categories"])
    meta.keywords = list({k.lower(): k for k in meta.keywords}.values())
    if not 0 < len(meta.description) <= a.MAKS_DESKRIPSI:
        return {"error": "Title harus 1 sampai 200 karakter."}
    if not 7 <= len(meta.keywords) <= 50:
        return {"error": f"Keyword harus 7 sampai 50, sekarang {len(meta.keywords)}."}
    if not 1 <= len(meta.categories) <= 2:
        return {"error": "Pilih 1 atau 2 kategori."}
    with kunci:
        rasio, mirip = a.paling_mirip(meta.description, [b["Description"] for b in a.baca_baris()])
        if rasio >= a.BATAS_MIRIP and not d.get("paksa"):
            return {"mirip": f"{rasio:.0%} mirip dengan: {mirip}"}
        nama = a.tambah_video(meta)
    draf[:] = [x for x in draf if x["id"] != d["id"]]
    return {"ok": f"Tersimpan sebagai {nama}."}


class Server(BaseHTTPRequestHandler):
    def kirim(self, isi, jenis="application/json", kode=200):
        data = isi if isinstance(isi, bytes) else json.dumps(isi).encode()
        self.send_response(kode)
        self.send_header("Content-Type", jenis + "; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self):
        if self.headers.get("Host") != HOST:
            return self.kirim({}, kode=403)
        if self.path == "/":
            return self.kirim(HALAMAN.read_bytes(), "text/html")
        if self.path != "/api/state":
            return self.kirim({}, kode=404)
        try:
            with kunci:
                baris = a.baca_baris()
            self.kirim({"nama": a.NAMA_AI, "baris": baris, "draf": draf[:1],
                        "kategori": a.KATEGORI, **info})
        except Exception as e:
            self.kirim({"error": a.jelaskan_error(e)})

    def do_POST(self):
        # Header khusus mencegah situs lain memerintah server lokal ini.
        if self.headers.get("Host") != HOST or self.headers.get("X-Radar") != "1":
            return self.kirim({}, kode=403)
        try:
            d = json.loads(self.rfile.read(int(self.headers.get("Content-Length", 0))) or b"{}")
            if self.path == "/api/simpan":
                hasil = simpan(d)
            elif self.path == "/api/buang":
                draf[:] = [x for x in draf if x["id"] != d["id"]]
                hasil = {"ok": "Draf dibuang."}
            elif self.path == "/api/tempel":
                teks = a.baca_clipboard()
                if teks and teks.strip():
                    a.antrean_clipboard.put(teks)
                    hasil = {"ok": "Clipboard sedang dibaca."}
                else:
                    hasil = {"error": "Clipboard kosong."}
            elif self.path == "/api/upload":
                with kunci:
                    a.tandai_uploaded("uploaded " + d["file"])
                hasil = {"ok": f"{d['file']} ditandai Uploaded."}
            elif self.path == "/api/tren":
                level = d.get("level") if d.get("level") in ("low", "medium", "high") else "high"
                tema = a.riset_tren(d.get("topik", "").strip(), level)
                hasil = ({"tema": [t.model_dump() for t in tema]} if tema
                         else {"error": "Belum ada tema. Coba lagi sebentar."})
            else:
                return self.kirim({}, kode=404)
        except Exception as e:
            hasil = {"error": a.jelaskan_error(e)}
        self.kirim(hasil)

    def log_message(self, format, *args):
        pass


if __name__ == "__main__":
    if isinstance(sys.stdout, io.TextIOWrapper):
        sys.stdout.reconfigure(errors="replace")
    a.buat_database()
    server = ThreadingHTTPServer(("127.0.0.1", PORT), Server)
    threading.Thread(target=a.pantau_clipboard, args=(threading.Event(),), daemon=True).start()
    threading.Thread(target=pekerja_radar, daemon=True).start()
    print(f"Buka http://{HOST}  (tutup jendela ini untuk berhenti)")
    webbrowser.open(f"http://{HOST}")
    server.serve_forever()
