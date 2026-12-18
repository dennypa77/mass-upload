"""Siapkan bahan di Drive bersama tanpa mengambil pekerjaan CorelDRAW."""
import argparse
import json
import os
import sys
import time
from pathlib import Path

import corel


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--config', type=Path, required=True, help='Berkas data/lokal.json milik PC.')
    parser.add_argument('--pantau', action='store_true', help='Terus pantau antrean bahan Desain Host.')
    args = parser.parse_args()

    config = json.loads(args.config.read_text(encoding='utf-8-sig'))
    erp = config.get('erp') or {}
    sambungan = {
        'url': str(erp.get('url') or '').rstrip('/'),
        'rahasia': str(erp.get('jwt_secret') or ''),
    }
    if not all(sambungan.values()):
        parser.error('Pengaturan ERP belum lengkap di berkas lokal.')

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
