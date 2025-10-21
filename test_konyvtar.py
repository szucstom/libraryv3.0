#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Könyvtárkezelő Alkalmazás - Teszt Script
=========================================

Egyszerű teszt a főbb funkciók ellenőrzésére.
"""

import sys
import os

# A főmodul importálása
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

try:
    from konyvtar_app import BookSearchEngine, Book, ThemeManager
    print("OK Modulok importálása sikeres")
except ImportError as e:
    print(f"HIBA Modul importálási hiba: {e}")
    sys.exit(1)

def test_query_parsing():
    """Keresési lekérdezés elemzés tesztelése"""
    print("\n--- Keresési lekérdezés elemzés tesztelése ---")
    
    search_engine = BookSearchEngine()
    
    test_cases = [
        ("Pride and Prejudice", "title", "Pride and Prejudice"),
        ("Jane Austen", "author", "Jane Austen"),
        ("9780141439518", "isbn", "9780141439518"),
        ("type:author Agatha Christie", "author", "Agatha Christie"),
        ("type:title The Great Gatsby", "title", "The Great Gatsby"),
        ("type:isbn 9780743273565", "isbn", "9780743273565"),
        ("Austen, Jane", "author", "Austen, Jane"),
        ("1234567890", "isbn", "1234567890"),
    ]
    
    for query, expected_type, expected_query in test_cases:
        result_type, result_query = search_engine.parse_query(query)
        status = "OK" if result_type == expected_type and result_query == expected_query else "HIBA"
        print(f"{status} '{query}' -> típus: {result_type}, lekérdezés: '{result_query}'")

def test_fuzzy_matching():
    """Fuzzy matching tesztelése"""
    print("\n--- Fuzzy matching tesztelése ---")
    
    search_engine = BookSearchEngine()
    
    test_cases = [
        ("Jane Austen", ["Jane Austen"], True),
        ("jane austen", ["Jane Austen"], True),
        ("Austen, Jane", ["Jane Austen"], True),
        ("J. Austen", ["Jane Austen"], True),
        ("Agatha Christie", ["Agatha Christie"], True),
        ("Jane Austen", ["Charles Dickens"], False),
        ("Austen", ["Jane Austen", "Austen, Jane"], True),
    ]
    
    for query_author, book_authors, expected in test_cases:
        result = search_engine.fuzzy_match_author(query_author, book_authors)
        status = "OK" if result == expected else "HIBA"
        print(f"{status} '{query_author}' vs {book_authors} -> {result}")

def test_theme_manager():
    """Téma kezelő tesztelése"""
    print("\n--- Téma kezelő tesztelése ---")
    
    theme_manager = ThemeManager()
    
    # Alapértelmezett téma
    default_theme = theme_manager.get_theme()
    print(f"OK Alapértelmezett téma: {theme_manager.current_theme}")
    
    # Téma váltás
    theme_manager.set_theme('light_green')
    light_theme = theme_manager.get_theme()
    print(f"OK Világos téma: {theme_manager.current_theme}")
    
    # Téma visszaállítás
    theme_manager.set_theme('dark_green')
    dark_theme = theme_manager.get_theme()
    print(f"OK Sötét téma: {theme_manager.current_theme}")

def test_book_creation():
    """Könyv objektum létrehozás tesztelése"""
    print("\n--- Könyv objektum tesztelése ---")
    
    book = Book(
        title="Pride and Prejudice",
        authors=["Jane Austen"],
        published_year=1813,
        isbn="9780141439518",
        description="A classic novel about love and society.",
        cover_url="https://example.com/cover.jpg",
        source="Google Books",
        page_count=432,
        language="en",
        publisher="Penguin Classics",
        categories=["Fiction", "Romance", "Classic"]
    )
    
    print(f"OK Könyv létrehozva: {book.title}")
    print(f"  Szerző: {', '.join(book.authors)}")
    print(f"  ISBN: {book.isbn}")
    print(f"  Forrás: {book.source}")

def main():
    """Főteszt függvény"""
    print("Könyvtárkezelő Alkalmazás - Teszt Futtatása")
    print("=" * 50)
    
    try:
        test_query_parsing()
        test_fuzzy_matching()
        test_theme_manager()
        test_book_creation()
        
        print("\n" + "=" * 50)
        print("OK Összes teszt sikeresen lefutott!")
        print("\nAz alkalmazás használatához futtassa:")
        print("python konyvtar_app.py")
        
    except Exception as e:
        print(f"\nHIBA Teszt hiba: {e}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    main()
