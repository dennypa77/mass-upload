"""Siapkan bahan di Drive bersama tanpa mengambil pekerjaan CorelDRAW."""
import argparse
import json
import os
import sys
import time
from pathlib import Path

import corel


def muat_config(jalur):
    config = json.loads(jalur.read_text(encoding='utf-8-sig'))
    erp = config.get('erp') or {}
    sambungan = {
        'url': str(erp.get('url') or '').rstrip('/'),
        'rahasia': str(erp.get('jwt_secret') or ''),
    }
    if not all(sambungan.values()):
        raise ValueError('Pengaturan ERP belum lengkap di berkas lokal.')
    return config, sambungan


def cek_folder_bersama(sambungan, akar):
    folder_bahan = Path(akar)
    if not folder_bahan.parent.is_dir():
        return 0
    kode, antrean = corel.erp.panggil(
        sambungan, 'GET',
        f'{corel.TABEL}?pekerjaan=eq.cek'
        f'&or=(status.eq.menunggu,and(status.eq.berjalan,diambil_oleh.eq.{corel.NAMA_PC}))'
        '&order=dibuat_at.asc,id.asc&limit=100',
    )
    if kode >= 300:
        raise RuntimeError(f'Antrean cek folder tidak dapat dibaca (HTTP {kode}).')

    jumlah = 0
    for baris in antrean:
        folder = Path(baris['folder_path'] or '')
        parameter = baris.get('parameter')
        hanya_cdr = isinstance(parameter, dict) and parameter.get('format') == 'cdr'
        batas = folder_bahan.parent if hanya_cdr else folder_bahan
        if folder == batas or '..' in folder.parts or not folder.is_relative_to(batas) or not folder.parent.is_dir():
            continue
        pekerjaan = baris if baris['status'] == 'berjalan' else corel.klaim(sambungan, baris)
        if pekerjaan:
            corel.kerjakan_cek(sambungan, pekerjaan)
            jumlah += 1
    return jumlah


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--config', type=Path, required=True, help='Berkas data/lokal.json milik PC.')
    parser.add_argument('--pantau', action='store_true', help='Terus pantau antrean bahan Desain Host.')
    parser.add_argument('--cek-folder', action='store_true', help='Proses cek folder di Drive bersama.')
    args = parser.parse_args()

    try:
        _, sambungan = muat_config(args.config)
    except ValueError as error:
        parser.error(str(error))

    # Kunci download dipisahkan dari kunci CorelDRAW. PC pembuat foto tetap
    # bebas mengambil job sambil Drive menyinkronkan bahan dari PC ini.
    import msvcrt
    state = Path(os.environ.get('LOCALAPPDATA', str(args.config.parent))) / 'HOG' / 'Unduh Bahan Desain Host'
    state.mkdir(parents=True, exist_ok=True)
    lock = state / 'worker.lock'
    with lock.open('a+b') as f:
        f.seek(0)
        try:
            msvcrt.locking(f.fileno(), msvcrt.LK_NBLCK, 1)
        except OSError:
            print('[bahan] Pengambil bahan sudah berjalan.')
            return 0

        print('[bahan] Pengambil bahan Desain Host berjalan di ' + corel.NAMA_PC, flush=True)
        while True:
            try:
                akar = corel.akar_bahan_erp(sambungan, corel.BAHAN_AI_BAWAAN)
                jumlah = corel.sinkron_bahan_ai(sambungan, akar)
                if args.cek_folder:
                    jumlah += cek_folder_bersama(sambungan, akar)
            except Exception as error:
                print('[bahan] Putaran gagal: ' + type(error).__name__, flush=True)
                if not args.pantau:
                    return 1
                jumlah = 0
            if not args.pantau:
                return 0
            time.sleep(3 if jumlah else 20)


if __name__ == '__main__':
    sys.exit(main())
