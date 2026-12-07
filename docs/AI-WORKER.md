# Komunikasi Apps Script dan AI Worker (opsional)

> Sejak pemrosesan otomatis dengan Gemini API (lihat README bagian 7a), AI Worker **tidak wajib**. Dokumen ini tetap berlaku bila suatu saat rekaman ingin diproses di komputer kantor, misalnya untuk rapat rahasia. Pemroses bawaan dan AI Worker aman berjalan bersamaan: setiap antrean hanya bisa diklaim satu pihak.

AI Worker adalah program Python yang nantinya berjalan di komputer kantor (WhisperX, Pyannote, Ollama). Pada Phase 01 worker **belum dibuat**. Yang sudah tersedia adalah sisi Apps Script: antrean, endpoint HTTP, dan status heartbeat.

## Gambaran alur

```
Pengguna  ──unggah──▶  Apps Script  ──simpan──▶  Google Drive (Recordings)
                           │
                           ├─▶ Sheet Meetings (status: queued)
                           └─▶ Sheet ProcessingQueue (status: pending)

AI Worker (komputer kantor)
   1. heartbeat          setiap 1 menit, agar dashboard tahu worker online
   2. claim              ambil antrean tertua yang menunggu
   3. getRecordingChunk  unduh rekaman per potongan (maks 8 MB per panggilan)
   4. updateStatus       transcribing, diarizing, summarizing, dst.
   5. uploadResult       unggah transkrip (.txt) dan dokumen MoM (.docx)
   6. complete / fail    tutup antrean, status meeting jadi completed atau failed
```

Worker selalu yang memulai koneksi (polling). Apps Script tidak bisa menghubungi komputer kantor, jadi komputer kantor tidak perlu IP publik atau port yang dibuka.

## Endpoint

Semua permintaan memakai **HTTP POST** ke URL Web App (`https://script.google.com/macros/s/<DEPLOYMENT_ID>/exec`) dengan body JSON.

Field wajib di setiap permintaan:

| Field | Isi |
|---|---|
| `apiKey` | Nilai Script Property `WORKER_API_KEY` (dibuat otomatis oleh `setup`) |
| `workerId` | Nama komputer, huruf/angka/titik/garis bawah/tanda hubung, mis. `pc-kantor-1` |
| `action` | Salah satu aksi di bawah |
| `version` | Opsional, versi program worker |

Respons selalu HTTP 200 (batasan Apps Script). Periksa field `ok`:

```json
{ "ok": true, "data": { ... } }
{ "ok": false, "error": { "code": "unauthorized", "message": "API key tidak valid." } }
```

Penting untuk klien HTTP: Apps Script membalas POST dengan redirect 302 ke `script.googleusercontent.com`. Ikuti redirect itu dengan **GET** (perilaku bawaan `requests` di Python). Jangan kirim ulang POST ke alamat redirect.

### Aksi

| Aksi | Field tambahan | Hasil `data` |
|---|---|---|
| `heartbeat` | | `{ serverTime }` |
| `claim` | | `{ job: null }` atau `{ job: { queueId, meetingId, title, meetingDate, recording: { fileName, mimeType, sizeBytes } } }` |
| `getRecordingChunk` | `queueId`, `offset`, `length` (maks 8388608) | `{ offset, length, totalBytes, data }` (`data` base64) |
| `updateStatus` | `queueId`, `status` | `status` salah satu: `preprocessing`, `transcribing`, `diarizing`, `summarizing`, `awaiting_review`, `generating_document` |
| `uploadResult` | `queueId`, `kind` (`transcript` atau `mom`), `fileName`, `mimeType`, `data` (base64, maks 25 MB) | `{ meetingId, kind }` |
| `complete` | `queueId`, `status` opsional (`awaiting_review` atau default `completed`) | `{ meetingId, status }` |
| `fail` | `queueId`, `errorMessage` (maks 300 karakter) | `{ meetingId, status: "failed" }` |

Setiap permintaan yang lolos pemeriksaan API key juga dihitung sebagai heartbeat.

Aksi yang memakai `queueId` hanya diterima bila antrean itu sedang diklaim oleh `workerId` yang sama. Worker lain akan mendapat error `conflict`.

## Contoh worker minimal (Python)

Contoh ini hanya untuk menguji koneksi. Proses AI belum ada di Phase 01.

```python
import base64, os, time, requests

URL = os.environ["GASPI_WEBAPP_URL"]        # URL /exec dari deployment
KEY = os.environ["GASPI_WORKER_API_KEY"]    # jangan ditulis di kode
WORKER_ID = "pc-kantor-1"

def call(action, **fields):
    body = {"apiKey": KEY, "workerId": WORKER_ID, "action": action, "version": "0.1", **fields}
    res = requests.post(URL, json=body, timeout=120)
    res.raise_for_status()
    out = res.json()
    if not out["ok"]:
        raise RuntimeError(out["error"]["code"] + ": " + out["error"]["message"])
    return out["data"]

def download(job, path):
    size, offset = job["recording"]["sizeBytes"], 0
    with open(path, "wb") as f:
        while offset < size:
            part = call("getRecordingChunk", queueId=job["queueId"], offset=offset, length=8 * 1024 * 1024)
            f.write(base64.b64decode(part["data"]))
            offset += part["length"]

while True:
    call("heartbeat")
    job = call("claim")["job"]
    if job:
        try:
            download(job, f"/tmp/{job['meetingId']}")
            # Phase 02 dan seterusnya: WhisperX, Pyannote, Ollama, pembuatan DOCX.
            call("fail", queueId=job["queueId"], errorMessage="Mesin AI belum dipasang.")
        except Exception:
            call("fail", queueId=job["queueId"], errorMessage="Worker mengalami kesalahan.")
    time.sleep(60)
```

Catatan: pesan di `errorMessage` tampil ke pengguna dan tersimpan di sheet. Jangan masukkan isi transkrip, path komputer, atau detail teknis yang sensitif.

## Status worker di dashboard

Dashboard membaca `worker_last_heartbeat_at` di sheet SystemSettings:

- **Online**: heartbeat terakhir masih di dalam batas `worker_offline_after_minutes` (default 5 menit).
- **Offline**: pernah mengirim heartbeat, tetapi sudah lewat batas.
- **Belum terhubung**: belum pernah ada heartbeat.

Tidak ada status yang dibuat-buat. Selama worker belum dijalankan, dashboard menampilkan "Belum terhubung".

## Mencoba secara lokal

`npm run dev` menjalankan server lokal dengan endpoint `/exec` yang memakai kode yang sama. Kunci worker lokal dicetak di terminal.

```bash
curl -s -X POST http://localhost:8080/exec \
  -d '{"apiKey":"<kunci dari terminal>","workerId":"pc-uji","action":"heartbeat"}'
```

## Batasan yang perlu diketahui

- Kuota harian Apps Script, terutama total waktu eksekusi dan UrlFetch (dipakai saat mengunduh rekaman). Heartbeat 1 menit sekali berarti sekitar 1.440 panggilan per hari. Jangan lebih sering dari itu.
- Satu panggilan Apps Script maksimal 6 menit. Karena itu rekaman diunduh per potongan.
- API key adalah satu-satunya pengaman endpoint ini. Simpan di environment variable komputer kantor, jangan di GitHub. Bila bocor, ganti nilainya di Script Properties.
