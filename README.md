# PDF Editor

Aplikacja do manipulacji plikami PDF z graficznym interfejsem użytkownika.

## Funkcje

- Otwieranie i zapisywanie plików PDF
- Obracanie stron (-90°, +90°, 180°)
- Odbicia lustrzane (poziome, pionowe)
- Dodawanie i usuwanie stron
- Przesuwanie stron w kolejności
- Eksport do formatów: JPG, PNG, TXT, DOCX
- Podgląd stron
- Historia operacji (cofnij/powtórz)
- Zoom

## Wymagania

- Python 3.8+

## Instalacja

```bash
# Utwórz wirtualne środowisko
python -m venv .venv

# Aktywuj środowisko (Linux/macOS)
source .venv/bin/activate

# Aktywuj środowisko (Windows)
.venv\Scripts\activate

# Zainstaluj zależności
pip install -r requirements.txt
```

## Uruchomienie

```bash
python pdf_editor.py
```

## Testy

```bash
python -m pytest test_pdf_editor.py
```

## Licencja

MIT
