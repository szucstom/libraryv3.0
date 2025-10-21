#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Könyvtárkezelő Alkalmazás
=========================

Egy asztali GUI alkalmazás könyvek keresésére és kezelésére a Google Books és OpenLibrary API-k segítségével.

Használat:
    python konyvtar_app.py

Telepítés:
    pip install requests pandas openpyxl rapidfuzz ttkbootstrap

Funkciók:
- Keresés cím, szerző vagy ISBN alapján
- Automatikus keresési típus felismerés
- Duplikációk eltávolítása
- Excel export (könyvtár.xlsx)
- Több téma támogatás
- Részletes könyv nézet

Szerző: AI Assistant
Verzió: 1.0
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import requests
import json
import logging
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from datetime import datetime
import re
import time
import threading
from typing import List, Dict, Optional, Tuple, Any
from dataclasses import dataclass
from urllib.parse import quote
import os
import sys

# Opcionális importok
try:
    from rapidfuzz import fuzz, process
    FUZZY_AVAILABLE = True
except ImportError:
    FUZZY_AVAILABLE = False
    print("Figyelmeztetés: rapidfuzz nincs telepítve. Egyszerű fuzzy matching használata.")

try:
    import ttkbootstrap as ttk_bs
    from ttkbootstrap.constants import *
    TTKBOOTSTRAP_AVAILABLE = True
except ImportError:
    TTKBOOTSTRAP_AVAILABLE = False
    print("Figyelmeztetés: ttkbootstrap nincs telepítve. Alapértelmezett ttk használata.")

# Logging beállítása
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler('konyvtar_app.log', encoding='utf-8'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)

@dataclass
class Book:
    """Könyv adatstruktúra"""
    title: str
    authors: List[str]
    published_year: Optional[int]
    isbn: Optional[str]
    description: str
    cover_url: Optional[str]
    source: str
    page_count: Optional[int]
    language: Optional[str]
    publisher: Optional[str]
    categories: List[str]

class ThemeManager:
    """Téma kezelő osztály"""
    
    def __init__(self):
        self.themes = {
            'dark_green': {
                'bg': '#2b2b2b',
                'fg': '#ffffff',
                'select_bg': '#4a7c59',
                'select_fg': '#ffffff',
                'button_bg': '#4a7c59',
                'button_fg': '#ffffff',
                'entry_bg': '#3c3c3c',
                'entry_fg': '#ffffff',
                'tree_bg': '#3c3c3c',
                'tree_fg': '#ffffff',
                'accent': '#4a7c59'
            },
            'light_green': {
                'bg': '#f5f5f5',
                'fg': '#2b2b2b',
                'select_bg': '#4a7c59',
                'select_fg': '#ffffff',
                'button_bg': '#4a7c59',
                'button_fg': '#ffffff',
                'entry_bg': '#ffffff',
                'entry_fg': '#2b2b2b',
                'tree_bg': '#ffffff',
                'tree_fg': '#2b2b2b',
                'accent': '#4a7c59'
            },
            'classic': {
                'bg': '#f0f0f0',
                'fg': '#000000',
                'select_bg': '#0078d4',
                'select_fg': '#ffffff',
                'button_bg': '#0078d4',
                'button_fg': '#ffffff',
                'entry_bg': '#ffffff',
                'entry_fg': '#000000',
                'tree_bg': '#ffffff',
                'tree_fg': '#000000',
                'accent': '#0078d4'
            }
        }
        self.current_theme = 'dark_green'
    
    def get_theme(self, theme_name: str = None) -> Dict[str, str]:
        """Aktuális téma lekérése"""
        if theme_name:
            return self.themes.get(theme_name, self.themes[self.current_theme])
        return self.themes[self.current_theme]
    
    def set_theme(self, theme_name: str):
        """Téma beállítása"""
        if theme_name in self.themes:
            self.current_theme = theme_name

class BookSearchEngine:
    """Könyv kereső motor"""
    
    def __init__(self):
        self.session = requests.Session()
        self.session.headers.update({
            'User-Agent': 'KonyvtarApp/1.0 (Python Library Manager)'
        })
        self.rate_limit_delay = 1.0  # Másodpercek között API hívások
    
    def normalize_text(self, text: str) -> str:
        """Szöveg normalizálása fuzzy matching-hez"""
        if not text:
            return ""
        # Kisbetűsre, ékezetek eltávolítása, extra szóközök
        text = text.lower().strip()
        text = re.sub(r'[áàäâ]', 'a', text)
        text = re.sub(r'[éèëê]', 'e', text)
        text = re.sub(r'[íìïî]', 'i', text)
        text = re.sub(r'[óòöô]', 'o', text)
        text = re.sub(r'[úùüû]', 'u', text)
        text = re.sub(r'[ýÿ]', 'y', text)
        text = re.sub(r'[ç]', 'c', text)
        text = re.sub(r'[ñ]', 'n', text)
        text = re.sub(r'\s+', ' ', text)
        return text
    
    def fuzzy_match_author(self, query_author: str, book_authors: List[str], threshold: int = 80) -> bool:
        """Szerző fuzzy egyezés ellenőrzése"""
        if not query_author or not book_authors:
            return False
        
        query_norm = self.normalize_text(query_author)
        
        for author in book_authors:
            author_norm = self.normalize_text(author)
            
            if FUZZY_AVAILABLE:
                # RapidFuzz használata
                ratio = fuzz.ratio(query_norm, author_norm)
                if ratio >= threshold:
                    return True
                
                # Részleges egyezés is
                partial_ratio = fuzz.partial_ratio(query_norm, author_norm)
                if partial_ratio >= threshold:
                    return True
            else:
                # Egyszerű fuzzy matching
                if query_norm in author_norm or author_norm in query_norm:
                    return True
                
                # Szavak alapján
                query_words = set(query_norm.split())
                author_words = set(author_norm.split())
                if query_words.intersection(author_words):
                    return True
        
        return False
    
    def parse_query(self, query: str) -> Tuple[str, str]:
        """Keresési lekérdezés elemzése"""
        query = query.strip()
        
        # Explicit típus megadás
        if query.startswith('type:author '):
            return 'author', query[12:].strip()
        elif query.startswith('type:title '):
            return 'title', query[11:].strip()
        elif query.startswith('type:isbn '):
            return 'isbn', query[10:].strip()
        
        # Automatikus típus felismerés
        # ISBN ellenőrzés (csak számok és kötőjelek)
        if re.match(r'^[\d\-]+$', query):
            # ISBN formátum normalizálás
            isbn = re.sub(r'[^\d]', '', query)
            if len(isbn) in [10, 13]:
                return 'isbn', isbn
            elif len(isbn) < 10:
                return 'isbn', isbn  # Részleges ISBN
        
        # Szerző vs cím megkülönböztetés
        # Ha van vessző, valószínűleg szerző, cím formátum
        if ',' in query:
            return 'author', query
        
        # Ha rövid és nincs szóköz, valószínűleg szerző
        if len(query.split()) <= 2 and len(query) < 30:
            return 'author', query
        
        # Alapértelmezés: cím
        return 'title', query
    
    def search_google_books(self, query: str, query_type: str) -> List[Book]:
        """Google Books API keresés"""
        try:
            time.sleep(self.rate_limit_delay)
            
            params = {
                'q': query,
                'maxResults': 40,
                'printType': 'books'
            }
            
            response = self.session.get(
                'https://www.googleapis.com/books/v1/volumes',
                params=params,
                timeout=10
            )
            response.raise_for_status()
            
            data = response.json()
            books = []
            
            for item in data.get('items', []):
                try:
                    volume_info = item.get('volumeInfo', {})
                    
                    # ISBN kinyerése
                    isbn = None
                    for identifier in volume_info.get('industryIdentifiers', []):
                        if identifier.get('type') in ['ISBN_13', 'ISBN_10']:
                            isbn = identifier.get('identifier')
                            break
                    
                    # Borítókép URL
                    cover_url = None
                    image_links = volume_info.get('imageLinks', {})
                    if image_links:
                        cover_url = image_links.get('thumbnail', image_links.get('small'))
                    
                    book = Book(
                        title=volume_info.get('title', 'N/A'),
                        authors=volume_info.get('authors', ['N/A']),
                        published_year=self._extract_year(volume_info.get('publishedDate')),
                        isbn=isbn,
                        description=volume_info.get('description', '')[:500] + '...' if volume_info.get('description') else '',
                        cover_url=cover_url,
                        source='Google Books',
                        page_count=volume_info.get('pageCount'),
                        language=volume_info.get('language'),
                        publisher=volume_info.get('publisher'),
                        categories=volume_info.get('categories', [])
                    )
                    books.append(book)
                    
                except Exception as e:
                    logger.warning(f"Google Books item feldolgozási hiba: {e}")
                    continue
            
            logger.info(f"Google Books: {len(books)} találat")
            return books
            
        except requests.exceptions.RequestException as e:
            logger.error(f"Google Books API hiba: {e}")
            return []
        except Exception as e:
            logger.error(f"Google Books váratlan hiba: {e}")
            return []
    
    def search_openlibrary(self, query: str, query_type: str) -> List[Book]:
        """OpenLibrary API keresés"""
        try:
            time.sleep(self.rate_limit_delay)
            
            # OpenLibrary search API
            search_url = f"https://openlibrary.org/search.json"
            params = {
                'q': query,
                'limit': 40,
                'fields': 'title,author_name,first_publish_year,isbn,cover_i,number_of_pages_median,language,publisher,subject'
            }
            
            response = self.session.get(search_url, params=params, timeout=10)
            response.raise_for_status()
            
            data = response.json()
            books = []
            
            for doc in data.get('docs', []):
                try:
                    # Borítókép URL generálása
                    cover_url = None
                    if doc.get('cover_i'):
                        cover_url = f"https://covers.openlibrary.org/b/id/{doc['cover_i']}-M.jpg"
                    
                    # ISBN kinyerése
                    isbn = None
                    isbns = doc.get('isbn', [])
                    if isbns:
                        # Előnyben részesítjük a 13 jegyű ISBN-t
                        for isbn_candidate in isbns:
                            if len(isbn_candidate) == 13:
                                isbn = isbn_candidate
                                break
                        if not isbn and isbns:
                            isbn = isbns[0]
                    
                    book = Book(
                        title=doc.get('title', 'N/A'),
                        authors=doc.get('author_name', ['N/A']),
                        published_year=doc.get('first_publish_year'),
                        isbn=isbn,
                        description='',  # OpenLibrary search nem ad vissza leírást
                        cover_url=cover_url,
                        source='OpenLibrary',
                        page_count=doc.get('number_of_pages_median'),
                        language=doc.get('language', [''])[0] if doc.get('language') else None,
                        publisher=doc.get('publisher', [''])[0] if doc.get('publisher') else None,
                        categories=doc.get('subject', [])[:5]  # Első 5 kategória
                    )
                    books.append(book)
                    
                except Exception as e:
                    logger.warning(f"OpenLibrary item feldolgozási hiba: {e}")
                    continue
            
            logger.info(f"OpenLibrary: {len(books)} találat")
            return books
            
        except requests.exceptions.RequestException as e:
            logger.error(f"OpenLibrary API hiba: {e}")
            return []
        except Exception as e:
            logger.error(f"OpenLibrary váratlan hiba: {e}")
            return []
    
    def _extract_year(self, date_str: str) -> Optional[int]:
        """Év kinyerése dátum stringből"""
        if not date_str:
            return None
        
        # Év kinyerése regex-szel
        year_match = re.search(r'\b(19|20)\d{2}\b', date_str)
        if year_match:
            return int(year_match.group())
        return None
    
    def merge_results(self, google_books: List[Book], openlibrary_books: List[Book], query_type: str, query: str) -> List[Book]:
        """Eredmények egyesítése és deduplikálása"""
        all_books = google_books + openlibrary_books
        merged_books = []
        seen_isbns = set()
        seen_titles_authors = set()
        
        for book in all_books:
            # ISBN alapú deduplikálás
            if book.isbn and book.isbn in seen_isbns:
                # Duplikátum megtalálva, források egyesítése
                for existing_book in merged_books:
                    if existing_book.isbn == book.isbn:
                        if book.source not in existing_book.source:
                            existing_book.source += f";{book.source}"
                        break
                continue
            
            # Cím + szerző alapú deduplikálás (ISBN nélküli könyveknél)
            title_auth_key = f"{book.title.lower()}|{','.join(book.authors).lower()}"
            if title_auth_key in seen_titles_authors:
                continue
            
            # Szerző szűrés (ha szerzőre keresünk)
            if query_type == 'author' and not self.fuzzy_match_author(query, book.authors):
                continue
            
            # Hozzáadás
            if book.isbn:
                seen_isbns.add(book.isbn)
            seen_titles_authors.add(title_auth_key)
            merged_books.append(book)
        
        # Rendezés relevancia szerint
        merged_books.sort(key=lambda x: (
            -len(x.description),  # Leírás hossza
            -len(x.authors),     # Szerzők száma
            x.title.lower()      # ABC sorrend
        ))
        
        logger.info(f"Egyesített eredmények: {len(merged_books)} könyv")
        return merged_books

class BookDetailDialog:
    """Részletes könyv nézet dialog"""
    
    def __init__(self, parent, book: Book, theme_manager: ThemeManager):
        self.book = book
        self.theme_manager = theme_manager
        
        self.dialog = tk.Toplevel(parent)
        self.dialog.title(f"Részletes nézet - {book.title}")
        self.dialog.geometry("600x500")
        self.dialog.resizable(True, True)
        
        self._setup_ui()
        self._apply_theme()
    
    def _setup_ui(self):
        """UI felépítése"""
        # Főkeret
        main_frame = ttk.Frame(self.dialog, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # Cím
        title_label = ttk.Label(main_frame, text=self.book.title, font=('Arial', 14, 'bold'))
        title_label.pack(anchor=tk.W, pady=(0, 10))
        
        # Szerzők
        authors_text = ", ".join(self.book.authors) if self.book.authors else "N/A"
        authors_label = ttk.Label(main_frame, text=f"Szerző(k): {authors_text}")
        authors_label.pack(anchor=tk.W, pady=(0, 5))
        
        # Kiadás éve
        if self.book.published_year:
            year_label = ttk.Label(main_frame, text=f"Kiadás éve: {self.book.published_year}")
            year_label.pack(anchor=tk.W, pady=(0, 5))
        
        # ISBN
        if self.book.isbn:
            isbn_label = ttk.Label(main_frame, text=f"ISBN: {self.book.isbn}")
            isbn_label.pack(anchor=tk.W, pady=(0, 5))
        
        # Kiadó
        if self.book.publisher:
            publisher_label = ttk.Label(main_frame, text=f"Kiadó: {self.book.publisher}")
            publisher_label.pack(anchor=tk.W, pady=(0, 5))
        
        # Oldalszám
        if self.book.page_count:
            pages_label = ttk.Label(main_frame, text=f"Oldalszám: {self.book.page_count}")
            pages_label.pack(anchor=tk.W, pady=(0, 5))
        
        # Nyelv
        if self.book.language:
            lang_label = ttk.Label(main_frame, text=f"Nyelv: {self.book.language}")
            lang_label.pack(anchor=tk.W, pady=(0, 5))
        
        # Források
        source_label = ttk.Label(main_frame, text=f"Forrás(ok): {self.book.source}")
        source_label.pack(anchor=tk.W, pady=(0, 10))
        
        # Kategóriák
        if self.book.categories:
            categories_text = ", ".join(self.book.categories[:5])
            categories_label = ttk.Label(main_frame, text=f"Kategóriák: {categories_text}")
            categories_label.pack(anchor=tk.W, pady=(0, 10))
        
        # Leírás
        if self.book.description:
            desc_label = ttk.Label(main_frame, text="Leírás:")
            desc_label.pack(anchor=tk.W, pady=(0, 5))
            
            desc_text = tk.Text(main_frame, height=8, wrap=tk.WORD)
            desc_text.pack(fill=tk.BOTH, expand=True, pady=(0, 10))
            desc_text.insert(tk.END, self.book.description)
            desc_text.config(state=tk.DISABLED)
        
        # Gombok
        button_frame = ttk.Frame(main_frame)
        button_frame.pack(fill=tk.X, pady=(10, 0))
        
        if self.book.cover_url:
            cover_btn = ttk.Button(button_frame, text="Borítókép megnyitása", 
                                 command=self._open_cover)
            cover_btn.pack(side=tk.LEFT, padx=(0, 10))
        
        close_btn = ttk.Button(button_frame, text="Bezárás", command=self.dialog.destroy)
        close_btn.pack(side=tk.RIGHT)
    
    def _open_cover(self):
        """Borítókép megnyitása böngészőben"""
        import webbrowser
        webbrowser.open(self.book.cover_url)
    
    def _apply_theme(self):
        """Téma alkalmazása"""
        theme = self.theme_manager.get_theme()
        self.dialog.configure(bg=theme['bg'])

class LibraryApp:
    """Főalkalmazás osztály"""
    
    def __init__(self):
        self.theme_manager = ThemeManager()
        self.search_engine = BookSearchEngine()
        self.books = []
        self.selected_books = set()
        
        self._setup_main_window()
        self._setup_ui()
        self._apply_theme()
    
    def _setup_main_window(self):
        """Főablak beállítása"""
        if TTKBOOTSTRAP_AVAILABLE:
            self.root = ttk_bs.Window(themename="darkly")
        else:
            self.root = tk.Tk()
        
        self.root.title("Könyvtárkezelő Alkalmazás")
        self.root.geometry("1200x800")
        self.root.minsize(800, 600)
        
        # Bezárás esemény
        self.root.protocol("WM_DELETE_WINDOW", self._on_closing)
    
    def _setup_ui(self):
        """UI felépítése"""
        # Főkeret
        main_frame = ttk.Frame(self.root)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        # Keresési panel
        self._setup_search_panel(main_frame)
        
        # Eredmények panel
        self._setup_results_panel(main_frame)
        
        # Állapotsor
        self._setup_status_bar()
    
    def _setup_search_panel(self, parent):
        """Keresési panel felépítése"""
        search_frame = ttk.LabelFrame(parent, text="Keresés", padding="10")
        search_frame.pack(fill=tk.X, pady=(0, 10))
        
        # Keresési mező
        search_input_frame = ttk.Frame(search_frame)
        search_input_frame.pack(fill=tk.X, pady=(0, 10))
        
        ttk.Label(search_input_frame, text="Keresés:").pack(side=tk.LEFT, padx=(0, 10))
        
        self.search_var = tk.StringVar()
        self.search_entry = ttk.Entry(search_input_frame, textvariable=self.search_var, width=50)
        self.search_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))
        self.search_entry.bind('<Return>', lambda e: self._search_books())
        
        # Keresés gomb
        search_btn = ttk.Button(search_input_frame, text="Keresés", command=self._search_books)
        search_btn.pack(side=tk.LEFT, padx=(0, 10))
        
        # Téma választó
        theme_label = ttk.Label(search_input_frame, text="Téma:")
        theme_label.pack(side=tk.LEFT, padx=(20, 5))
        
        self.theme_var = tk.StringVar(value=self.theme_manager.current_theme)
        theme_combo = ttk.Combobox(search_input_frame, textvariable=self.theme_var, 
                                 values=list(self.theme_manager.themes.keys()),
                                 state="readonly", width=15)
        theme_combo.pack(side=tk.LEFT, padx=(0, 10))
        theme_combo.bind('<<ComboboxSelected>>', self._change_theme)
        
        # Export gomb
        export_btn = ttk.Button(search_input_frame, text="Excel export", command=self._export_to_excel)
        export_btn.pack(side=tk.RIGHT)
        
        # Segítség szöveg
        help_text = ("Keresési típusok: 'type:author Jane Austen', 'type:title Pride and Prejudice', 'type:isbn 9780141439518'")
        help_label = ttk.Label(search_frame, text=help_text, font=('Arial', 8), foreground='gray')
        help_label.pack(anchor=tk.W, pady=(5, 0))
    
    def _setup_results_panel(self, parent):
        """Eredmények panel felépítése"""
        results_frame = ttk.LabelFrame(parent, text="Keresési eredmények", padding="10")
        results_frame.pack(fill=tk.BOTH, expand=True)
        
        # Táblázat
        columns = ('Kiválasztás', 'Cím', 'Szerző(k)', 'Kiadás éve', 'ISBN', 'Forrás(ok)', 'Leírás')
        self.tree = ttk.Treeview(results_frame, columns=columns, show='headings', height=15)
        
        # Oszlopok beállítása
        self.tree.heading('Kiválasztás', text='☐')
        self.tree.heading('Cím', text='Cím')
        self.tree.heading('Szerző(k)', text='Szerző(k)')
        self.tree.heading('Kiadás éve', text='Év')
        self.tree.heading('ISBN', text='ISBN')
        self.tree.heading('Forrás(ok)', text='Forrás(ok)')
        self.tree.heading('Leírás', text='Leírás')
        
        # Oszlop szélességek
        self.tree.column('Kiválasztás', width=80, minwidth=80)
        self.tree.column('Cím', width=200, minwidth=150)
        self.tree.column('Szerző(k)', width=150, minwidth=120)
        self.tree.column('Kiadás éve', width=80, minwidth=60)
        self.tree.column('ISBN', width=120, minwidth=100)
        self.tree.column('Forrás(ok)', width=100, minwidth=80)
        self.tree.column('Leírás', width=300, minwidth=200)
        
        # Scrollbar
        scrollbar = ttk.Scrollbar(results_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        
        # Pack
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # Események
        self.tree.bind('<Double-1>', self._on_item_double_click)
        self.tree.bind('<Button-1>', self._on_item_click)
    
    def _setup_status_bar(self):
        """Állapotsor felépítése"""
        self.status_var = tk.StringVar(value="Kész")
        status_bar = ttk.Label(self.root, textvariable=self.status_var, relief=tk.SUNKEN, anchor=tk.W)
        status_bar.pack(side=tk.BOTTOM, fill=tk.X)
    
    def _apply_theme(self):
        """Téma alkalmazása"""
        theme = self.theme_manager.get_theme()
        
        # Főablak háttér
        self.root.configure(bg=theme['bg'])
        
        # Táblázat stílus
        style = ttk.Style()
        style.configure("Treeview", 
                       background=theme['tree_bg'],
                       foreground=theme['tree_fg'],
                       fieldbackground=theme['tree_bg'])
        style.configure("Treeview.Heading",
                       background=theme['button_bg'],
                       foreground=theme['button_fg'])
    
    def _change_theme(self, event=None):
        """Téma váltás"""
        new_theme = self.theme_var.get()
        self.theme_manager.set_theme(new_theme)
        self._apply_theme()
        logger.info(f"Téma váltás: {new_theme}")
    
    def _search_books(self):
        """Könyvek keresése"""
        query = self.search_var.get().strip()
        if not query:
            messagebox.showwarning("Figyelmeztetés", "Kérjük, adjon meg egy keresési kifejezést!")
            return
        
        self.status_var.set("Keresés folyamatban...")
        self.root.update()
        
        # Keresés külön szálon
        thread = threading.Thread(target=self._perform_search, args=(query,))
        thread.daemon = True
        thread.start()
    
    def _perform_search(self, query: str):
        """Keresés végrehajtása háttérszálon"""
        try:
            # Lekérdezés elemzése
            query_type, search_query = self.search_engine.parse_query(query)
            logger.info(f"Keresés: '{search_query}' (típus: {query_type})")
            
            # API hívások
            google_books = self.search_engine.search_google_books(search_query, query_type)
            openlibrary_books = self.search_engine.search_openlibrary(search_query, query_type)
            
            # Eredmények egyesítése
            self.books = self.search_engine.merge_results(google_books, openlibrary_books, query_type, search_query)
            
            # UI frissítése főszálon
            self.root.after(0, self._update_results_display)
            
        except Exception as e:
            logger.error(f"Keresési hiba: {e}")
            self.root.after(0, lambda: messagebox.showerror("Hiba", f"Keresési hiba: {str(e)}"))
            self.root.after(0, lambda: self.status_var.set("Keresés sikertelen"))
    
    def _update_results_display(self):
        """Eredmények megjelenítésének frissítése"""
        # Táblázat törlése
        for item in self.tree.get_children():
            self.tree.delete(item)
        
        # Új elemek hozzáadása
        for i, book in enumerate(self.books):
            # Kiválasztás checkbox szimulálása
            selected = "☑" if i in self.selected_books else "☐"
            
            # Adatok formázása
            authors = ", ".join(book.authors) if book.authors else "N/A"
            year = str(book.published_year) if book.published_year else "N/A"
            isbn = book.isbn if book.isbn else "N/A"
            description = book.description[:100] + "..." if len(book.description) > 100 else book.description
            
            # Sor beszúrása
            item_id = self.tree.insert('', tk.END, values=(
                selected, book.title, authors, year, isbn, book.source, description
            ), tags=(str(i),))
            
            # Sor adatok tárolása (tags használata book_index helyett)
            # self.tree.set(item_id, 'book_index', i)  # Ez okozta a hibát
        
        self.status_var.set(f"Találatok: {len(self.books)} könyv")
        logger.info(f"Eredmények megjelenítve: {len(self.books)} könyv")
    
    def _on_item_click(self, event):
        """Elem kattintás kezelése"""
        item = self.tree.selection()[0] if self.tree.selection() else None
        if not item:
            return
        
        # Kiválasztás váltása
        column = self.tree.identify_column(event.x)
        if column == '#1':  # Kiválasztás oszlop
            # Book index lekérése tags-ből
            tags = self.tree.item(item, 'tags')
            if tags:
                book_index = int(tags[0])
                if book_index in self.selected_books:
                    self.selected_books.remove(book_index)
                    self.tree.set(item, 'Kiválasztás', '☐')
                else:
                    self.selected_books.add(book_index)
                    self.tree.set(item, 'Kiválasztás', '☑')
    
    def _on_item_double_click(self, event):
        """Elem dupla kattintás kezelése"""
        item = self.tree.selection()[0] if self.tree.selection() else None
        if not item:
            return
        
        # Book index lekérése tags-ből
        tags = self.tree.item(item, 'tags')
        if tags:
            book_index = int(tags[0])
            if 0 <= book_index < len(self.books):
                book = self.books[book_index]
                BookDetailDialog(self.root, book, self.theme_manager)
    
    def _export_to_excel(self):
        """Excel export"""
        if not self.selected_books:
            messagebox.showwarning("Figyelmeztetés", "Kérjük, válasszon ki legalább egy könyvet az exportáláshoz!")
            return
        
        try:
            # Kiválasztott könyvek adatainak összegyűjtése
            selected_books_data = []
            for index in self.selected_books:
                if 0 <= index < len(self.books):
                    book = self.books[index]
                    selected_books_data.append({
                        'Cím': book.title,
                        'Szerző(k)': ', '.join(book.authors) if book.authors else 'N/A',
                        'Kiadás éve': book.published_year or 'N/A',
                        'ISBN': book.isbn or 'N/A',
                        'Kiadó': book.publisher or 'N/A',
                        'Oldalszám': book.page_count or 'N/A',
                        'Nyelv': book.language or 'N/A',
                        'Kategóriák': ', '.join(book.categories) if book.categories else 'N/A',
                        'Forrás(ok)': book.source,
                        'Borítókép URL': book.cover_url or 'N/A',
                        'Leírás': book.description,
                        'Export dátuma': datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                    })
            
            # Excel fájl kezelése
            excel_file = 'könyvtár.xlsx'
            
            if os.path.exists(excel_file):
                # Meglévő fájl betöltése
                try:
                    existing_df = pd.read_excel(excel_file)
                    existing_isbns = set(existing_df['ISBN'].astype(str))
                    
                    # Duplikátumok szűrése
                    new_books = []
                    for book_data in selected_books_data:
                        if book_data['ISBN'] not in existing_isbns:
                            new_books.append(book_data)
                    
                    if new_books:
                        new_df = pd.DataFrame(new_books)
                        combined_df = pd.concat([existing_df, new_df], ignore_index=True)
                    else:
                        combined_df = existing_df
                        messagebox.showinfo("Információ", "Minden kiválasztott könyv már szerepel a könyvtárban!")
                        return
                        
                except Exception as e:
                    logger.warning(f"Meglévő Excel fájl olvasási hiba: {e}")
                    combined_df = pd.DataFrame(selected_books_data)
            else:
                # Új fájl létrehozása
                combined_df = pd.DataFrame(selected_books_data)
            
            # Excel fájl mentése
            with pd.ExcelWriter(excel_file, engine='openpyxl') as writer:
                combined_df.to_excel(writer, sheet_name='Könyvtár', index=False)
                
                # Stílus alkalmazása
                workbook = writer.book
                worksheet = writer.sheets['Könyvtár']
                
                # Fejléc stílus
                header_font = Font(bold=True, color='FFFFFF')
                header_fill = PatternFill(start_color='4a7c59', end_color='4a7c59', fill_type='solid')
                
                for cell in worksheet[1]:
                    cell.font = header_font
                    cell.fill = header_fill
                    cell.alignment = Alignment(horizontal='center')
                
                # Oszlop szélességek
                column_widths = {
                    'A': 30,  # Cím
                    'B': 25,  # Szerző(k)
                    'C': 12,  # Kiadás éve
                    'D': 15,  # ISBN
                    'E': 20,  # Kiadó
                    'F': 12,  # Oldalszám
                    'G': 10,  # Nyelv
                    'H': 25,  # Kategóriák
                    'I': 15,  # Forrás(ok)
                    'J': 50,  # Borítókép URL
                    'K': 50,  # Leírás
                    'L': 20   # Export dátuma
                }
                
                for col, width in column_widths.items():
                    worksheet.column_dimensions[col].width = width
            
            messagebox.showinfo("Siker", f"{len(selected_books_data)} könyv sikeresen exportálva a '{excel_file}' fájlba!")
            logger.info(f"Excel export sikeres: {len(selected_books_data)} könyv")
            
        except Exception as e:
            error_msg = f"Excel export hiba: {str(e)}"
            logger.error(error_msg)
            messagebox.showerror("Hiba", error_msg)
    
    def _on_closing(self):
        """Alkalmazás bezárása"""
        logger.info("Alkalmazás bezárása")
        self.root.destroy()
    
    def run(self):
        """Alkalmazás indítása"""
        logger.info("Könyvtárkezelő alkalmazás indítása")
        self.root.mainloop()

def check_dependencies():
    """Függőségek ellenőrzése"""
    required_packages = ['requests', 'pandas', 'openpyxl']
    missing_packages = []
    
    for package in required_packages:
        try:
            __import__(package)
        except ImportError:
            missing_packages.append(package)
    
    if missing_packages:
        print("Hiányzó csomagok:")
        for package in missing_packages:
            print(f"  - {package}")
        print("\nTelepítés:")
        print(f"pip install {' '.join(missing_packages)}")
        return False
    
    return True

def main():
    """Főprogram"""
    print("Könyvtárkezelő Alkalmazás")
    print("=" * 30)
    
    # Függőségek ellenőrzése
    if not check_dependencies():
        input("Nyomjon Enter-t a kilépéshez...")
        return
    
    try:
        app = LibraryApp()
        app.run()
    except Exception as e:
        logger.error(f"Alkalmazás indítási hiba: {e}")
        messagebox.showerror("Kritikus hiba", f"Alkalmazás indítási hiba: {str(e)}")

if __name__ == "__main__":
    main()
