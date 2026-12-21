"""Köprüyü tek başına denemek için: python -m tkgm_kopru.deneme"""
from .kopru import sorgula

if __name__ == "__main__":
    mahalle_id = input("Mahalle ID: ").strip()
    ada = input("Ada (boş bırakılabilir): ").strip()
    parsel = input("Parsel: ").strip()
    try:
        sonuc = sorgula(mahalle_id, ada, parsel, timeout=120)
        print("\nTKGM yanıtı:")
        print(__import__("json").dumps(sonuc, ensure_ascii=False, indent=2))
    except Exception as exc:
        print("\nSorgu başarısız:", exc)
