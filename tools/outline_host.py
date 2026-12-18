"""Kerjakan Outline otomatis di PC CorelDRAW yang disiapkan khusus."""
import argparse
import sys
import time
from pathlib import Path

import corel
from unduh_bahan_host import muat_config


def antrean_outline(sambungan, akar):
    kode, antrean = corel.erp.panggil(
        sambungan, 'GET',
        f'{corel.TABEL}?pekerjaan=eq.stiker&jenis=like.STIKER-AI*'
        f'&or=(status.eq.menunggu,and(status.eq.berjalan,diambil_oleh.eq.{corel.NAMA_PC}))'
        '&order=dibuat_at.asc,id.asc&limit=30',
    )
    if kode >= 300:
        raise RuntimeError(f'Antrean Outline tidak dapat dibaca (HTTP {kode}).')

    for baris in antrean:
        param = baris.get('parameter')
        if not isinstance(param, dict) or param.get('uji') or param.get('jalur') != 'png':
            continue
        sumber = Path(baris['folder_path'] or '')
        hasil = Path(param.get('keluar') or '')
        if '..' in sumber.parts or '..' in hasil.parts or not sumber.is_relative_to(akar):
            continue
        if sumber.parent.parent != akar or hasil.parent.parent != akar.parent or hasil.name != sumber.name:
            continue
        if hasil.parent.is_dir() and corel.hitung_bahan(sumber, ('.png', '.jpg', '.jpeg'), False):
            yield baris


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--config', type=Path, required=True, help='Berkas data/lokal.json milik PC.')
    parser.add_argument('--pantau', action='store_true', help='Terus pantau antrean Outline.')
    args = parser.parse_args()
    try:
        config, sambungan = muat_config(args.config)
    except ValueError as error:
        parser.error(str(error))

    import win32com.client

    setelan = config.get('corel') or {}
    pengaturan = {'batas_menit': float(setelan.get('batas_menit') or corel.BATAS_MENIT_BAWAAN),
                  'progid': str(setelan.get('progid') or corel.PROGID_UMUM)}
    corel.PROYEK_GMS = 'HOGOutlineHost'
    corel.NAMA_PC += '-OUTLINE'
    kunci = corel.kunci_satu_pengambil()
    if kunci is None:
        print('[outline] Pengambil Outline sudah berjalan.')
        return 0

    print('[outline] Pengambil Outline berjalan di ' + corel.NAMA_PC, flush=True)
    with kunci:
        while True:
            try:
                akar = Path(corel.akar_bahan_erp(sambungan, corel.BAHAN_AI_BAWAAN))
                baris = next(antrean_outline(sambungan, akar), None) if akar.is_dir() else None
                if baris:
                    corel.sambung_corel(win32com.client, corel.PENANDA_MACRO['stiker'], pengaturan['progid'])
                    pekerjaan = baris if baris['status'] == 'berjalan' else corel.klaim(sambungan, baris)
                    if pekerjaan:
                        corel.kerjakan_stiker(sambungan, config, pengaturan, pekerjaan)
            except Exception as error:
                print('[outline] Putaran gagal: ' + type(error).__name__, flush=True)
                if not args.pantau:
                    return 1
            if not args.pantau:
                return 0
            time.sleep(10)


if __name__ == '__main__':
    sys.exit(main())
