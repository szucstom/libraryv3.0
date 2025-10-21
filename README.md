# Könyvtárkezelő Alkalmazás

Egy asztali GUI alkalmazás könyvek keresésére és kezelésére a Google Books és OpenLibrary API-k segítségével.

## Funkciók

- **Intelligens keresés**: Automatikus keresési típus felismerés (cím, szerző, ISBN)
- **Dupla API támogatás**: Google Books és OpenLibrary egyidejű lekérdezése
- **Deduplikálás**: Azonos könyvek automatikus összefésülése
- **Szerző szűrés**: Fuzzy matching szerzői egyezésekhez
- **Excel export**: Kiválasztott könyvek exportálása `könyvtár.xlsx` fájlba
- **Több téma**: Sötét, világos és klasszikus témák
- **Részletes nézet**: Dupla kattintással részletes könyv információk
- **Reszponzív UI**: Átméretezhető ablak és táblázat

## Telepítés

### Követelmények
- Python 3.7 vagy újabb
- Internet kapcsolat (API hívásokhoz)

### Csomagok telepítése
```bash
pip install -r requirements.txt
```

Vagy manuálisan:
```bash
pip install requests pandas openpyxl rapidfuzz ttkbootstrap
```

## Használat

### Alkalmazás indítása
```bash
python konyvtar_app.py
```

### Keresési típusok

1. **Automatikus felismerés**:
   - `Pride and Prejudice` → cím keresés
   - `Jane Austen` → szerző keresés  
   - `9780141439518` → ISBN keresés

2. **Explicit típus megadás**:
   - `type:author Jane Austen` → szerző keresés
   - `type:title Pride and Prejudice` → cím keresés
   - `type:isbn 9780141439518` → ISBN keresés

### Funkciók használata

1. **Keresés**: Írja be a keresési kifejezést és nyomja meg az Enter-t vagy a "Keresés" gombot
2. **Kiválasztás**: Kattintson a checkbox oszlopra a könyvek kiválasztásához
3. **Részletes nézet**: Dupla kattintás egy könyv során
4. **Excel export**: Válasszon ki könyveket és kattintson az "Excel export" gombra
5. **Téma váltás**: Használja a téma legördülő menüt

## Tesztelés

A főbb funkciók teszteléséhez:
```bash
python test_konyvtar.py
```

## Fájlstruktúra

- `konyvtar_app.py` - Főalkalmazás
- `test_konyvtar.py` - Teszt script
- `requirements.txt` - Python csomagok listája
- `könyvtár.xlsx` - Exportált könyvtár (automatikusan létrejön)
- `konyvtar_app.log` - Naplófájl

## Hibaelhárítás

### Gyakori problémák

1. **"ModuleNotFoundError"**: Telepítse a hiányzó csomagokat:
   ```bash
   pip install requests pandas openpyxl
   ```

2. **API hibaüzenetek**: Ellenőrizze az internet kapcsolatot

3. **Unicode hiba**: A Windows PowerShell-ben használjon UTF-8 kódolást

### Naplózás

A részletes hibák a `konyvtar_app.log` fájlban találhatók.

## Technikai részletek

- **GUI**: tkinter + ttkbootstrap (opcionális)
- **API-k**: Google Books API, OpenLibrary API
- **Excel**: openpyxl + pandas
- **Fuzzy matching**: rapidfuzz (opcionális, fallback implementációval)
- **Threading**: Háttér API hívások a UI blokkolásának elkerülésére

## Licenc

Ez a projekt nyílt forráskódú, szabadon használható és módosítható.

