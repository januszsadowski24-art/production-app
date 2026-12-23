from flask import Flask, render_template_string, request, redirect, url_for, send_file, session, jsonify
import openpyxl
from openpyxl.drawing.image import Image
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from datetime import datetime, timedelta
from zoneinfo import ZoneInfo
import os
import re
import json
import math
import csv
import io
from flask_sqlalchemy import SQLAlchemy
from sqlalchemy import text

app = Flask(__name__)
app.secret_key = 'tajny_klucz_sesji_produkcyjnej'

# Bezpieczna konfiguracja bazy danych (Render / Supabase)
SUPABASE_URI = os.getenv(
    "DATABASE_URL",
    "postgresql://postgres.dbgjiavdnlgnvqnrkykx:Prod_Glo_2026@aws-0-eu-west-1.pooler.supabase.com:6543/postgres"
)
app.config['SQLALCHEMY_DATABASE_URI'] = SUPABASE_URI
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False
db = SQLAlchemy(app)
app.jinja_env.globals['getattr'] = getattr

TZ_PL = ZoneInfo("Europe/Warsaw")

def teraz_pl():
    return datetime.now(TZ_PL).replace(tzinfo=None)

# --- MODELE BAZODANOWE (JEDNA WSPÓLNA BAZA POSTGRESQL) ---

class ArtykulModel(db.Model):
    __tablename__ = 'produkty_baza'
    kod = db.Column(db.String(50), primary_key=True)
    nazwa = db.Column(db.String(250), nullable=False)
    odbiorca = db.Column(db.String(120), nullable=False)
    indeks_luzu = db.Column(db.String(80), nullable=True, default="")
    indeks_wg = db.Column(db.String(80), nullable=True, default="")
    nazwa_wg = db.Column(db.String(250), nullable=True, default="")
    oety_1 = db.Column(db.String(80), nullable=True, default="")
    oety_2 = db.Column(db.String(80), nullable=True, default="")
    okub = db.Column(db.String(80), nullable=True, default="")
    oban_okan = db.Column(db.String(80), nullable=True, default="")
    ofol_1 = db.Column(db.String(80), nullable=True, default="")
    ofol_2 = db.Column(db.String(80), nullable=True, default="")
    mhd_max = db.Column(db.Integer, nullable=True, default=0)
    partia_gora_zrodlo = db.Column(db.String(30), nullable=True, default="oety_1")
    partia_dol_zrodlo = db.Column(db.String(30), nullable=True, default="oety_2")

class OpakowaniePartiaModel(db.Model):
    __tablename__ = 'opakowania_partie'
    indeks = db.Column(db.String(120), primary_key=True)
    typ = db.Column(db.String(30), nullable=False, default="INNE")
    numer_partii = db.Column(db.String(100), nullable=False, default="")
    updated_by = db.Column(db.String(80), nullable=True)
    updated_at = db.Column(db.String(50), nullable=True)

class LuzStanModel(db.Model):
    __tablename__ = 'magazyn_luzy_stany'
    id = db.Column(db.Integer, primary_key=True, autoincrement=True)
    indeks_luzu = db.Column(db.String(120), nullable=False)
    nazwa_luzu = db.Column(db.String(250), nullable=False, default="")
    ilosc = db.Column(db.Integer, nullable=False, default=0)
    data_przyjecia = db.Column(db.String(20), nullable=False)
    partia = db.Column(db.String(100), nullable=False, default="")
    uwagi = db.Column(db.String(250), nullable=False, default="")
    updated_by = db.Column(db.String(80), nullable=True)
    updated_at = db.Column(db.String(50), nullable=True)

class UzytkownikModel(db.Model):
    __tablename__ = 'uzytkownicy_baza'
    username = db.Column(db.String(50), primary_key=True)
    haslo = db.Column(db.String(100), nullable=False)
    rola = db.Column(db.String(50), nullable=False)
    pelna_nazwa = db.Column(db.String(100), nullable=False)
    dostep = db.Column(db.Text, nullable=False)

class PlanModel(db.Model):
    __tablename__ = 'plan_produkcyjny'
    id = db.Column(db.Integer, primary_key=True, autoincrement=True)
    data = db.Column(db.String(20), nullable=False)
    kod = db.Column(db.String(50), nullable=False)
    ilosc = db.Column(db.Integer, nullable=False)
    linia = db.Column(db.String(10), nullable=False, default="")
    zmiana = db.Column(db.String(10), nullable=False, default="")
    uwagi = db.Column(db.String(250), nullable=False, default="")
    przyczyna_rozbieznosci = db.Column(db.String(250), nullable=False, default="")

class WpisProdukcyjnyModel(db.Model):
    __tablename__ = 'historia_produkcji'
    id = db.Column(db.Integer, primary_key=True, autoincrement=True)
    data = db.Column(db.String(20), nullable=False)
    linia = db.Column(db.String(10), nullable=False)
    zmiana = db.Column(db.String(10), nullable=False)
    kod = db.Column(db.String(50), nullable=False)
    nazwa = db.Column(db.String(200), nullable=False)
    odbiorca = db.Column(db.String(100), nullable=False)
    ilosc = db.Column(db.Integer, nullable=False)
    data_przyd = db.Column(db.String(20), nullable=False)
    partia_prod = db.Column(db.String(50), nullable=False)
    etykieta_gora = db.Column(db.String(100), nullable=False)
    etykieta_dol = db.Column(db.String(100), nullable=False)
    czas_start = db.Column(db.String(10), nullable=False)
    czas_koniec = db.Column(db.String(10), nullable=False)
    potwierdzenie_kontroli = db.Column(db.String(10), nullable=True)
    potwierdzenie_oczyszczenia = db.Column(db.String(10), nullable=True)
    operator = db.Column(db.String(100), nullable=False)

# --- WSPÓLNA BAZA PRACOWNIKÓW I MODELE MODUŁU PRODUKCYJNEGO ---

class PracownikQrModel(db.Model):
    __tablename__ = 'pracownicy_qr_baza'
    emp_id = db.Column(db.String(50), primary_key=True)
    imie_nazwisko = db.Column(db.String(150), nullable=False)
    stanowisko = db.Column(db.String(120), nullable=False, default="")
    kolejnosc = db.Column(db.Integer, nullable=False, default=0)

class LiniaMonitorStanModel(db.Model):
    __tablename__ = 'linie_monitor_stan'
    linia_id = db.Column(db.Integer, primary_key=True)
    status = db.Column(db.String(20), nullable=False, default='IDLE')
    start_time_iso = db.Column(db.String(50), nullable=True)
    reason = db.Column(db.String(250), nullable=False, default='')
    started_by_login = db.Column(db.String(80), nullable=True)
    zmiana = db.Column(db.String(10), nullable=False, default='1')

class LiniaMonitorZdarzenieModel(db.Model):
    __tablename__ = 'linie_monitor_zdarzenia'
    id = db.Column(db.Integer, primary_key=True, autoincrement=True)
    linia_id = db.Column(db.Integer, nullable=False)
    event_type = db.Column(db.String(20), nullable=False)
    start_iso = db.Column(db.String(50), nullable=False)
    end_iso = db.Column(db.String(50), nullable=False)
    duration_sec = db.Column(db.Integer, nullable=False, default=0)
    reason = db.Column(db.String(250), nullable=False, default='-')
    iso_date = db.Column(db.String(20), nullable=False)
    zmiana = db.Column(db.String(10), nullable=False, default='1')
    started_by_login = db.Column(db.String(80), nullable=True)
    ended_by_login = db.Column(db.String(80), nullable=True)

class PracownikSesjaAktywnaModel(db.Model):
    __tablename__ = 'pracownicy_sesje_aktywne'
    id = db.Column(db.Integer, primary_key=True, autoincrement=True)
    emp_id = db.Column(db.String(50), nullable=False)
    emp_name = db.Column(db.String(150), nullable=False)
    line_id = db.Column(db.Integer, nullable=False)
    zmiana = db.Column(db.String(10), nullable=False, default='1')
    start_time_iso = db.Column(db.String(50), nullable=False)
    iso_date = db.Column(db.String(20), nullable=False)

class PracownikSesjaHistoriaModel(db.Model):
    __tablename__ = 'pracownicy_sesje_historia'
    id = db.Column(db.Integer, primary_key=True, autoincrement=True)
    emp_id = db.Column(db.String(50), nullable=False)
    emp_name = db.Column(db.String(150), nullable=False)
    line_id = db.Column(db.Integer, nullable=False)
    zmiana = db.Column(db.String(10), nullable=False, default='1')
    start_time_iso = db.Column(db.String(50), nullable=False)
    end_time_iso = db.Column(db.String(50), nullable=False)
    duration_sec = db.Column(db.Integer, nullable=False, default=0)
    iso_date = db.Column(db.String(20), nullable=False)

class LiniaPlanStanModel(db.Model):
    __tablename__ = 'linie_plan_stan'
    linia_id = db.Column(db.Integer, primary_key=True)
    data_planu = db.Column(db.String(20), nullable=False, default="")
    aktualny_kod = db.Column(db.String(50), nullable=False, default="")
    nastepny_kod = db.Column(db.String(50), nullable=False, default="")
    opakowania_ok = db.Column(db.Boolean, nullable=False, default=True)
    uwaga_opakowania = db.Column(db.String(250), nullable=False, default="")
    wezwanie_opakowan_aktywne = db.Column(db.Boolean, nullable=False, default=False)
    updated_by = db.Column(db.String(80), nullable=True)
    updated_at = db.Column(db.String(50), nullable=True)

# --- MODELE MODUŁU KOMPLETACJI (KATALOG W + PALETYZACJA + WIELE L + ZAMÓWIENIA + HISTORIA) ---

class KompletacjaKatalogWModel(db.Model):
    __tablename__ = 'kompletacja_katalog_w'
    indeks_w = db.Column(db.String(80), primary_key=True)
    nazwa_w = db.Column(db.String(250), nullable=False, default="")
    jm = db.Column(db.String(20), nullable=False, default="szt.")
    indeks_luzu = db.Column(db.String(80), nullable=True, default="")
    kartony_na_warstwie = db.Column(db.Integer, nullable=False, default=0)
    ilosc_warstw = db.Column(db.Integer, nullable=False, default=0)
    ilosc_luzu_w_kartonie = db.Column(db.Integer, nullable=False, default=1)
    karton_okar = db.Column(db.String(100), nullable=False, default="")
    wieczko_okaw = db.Column(db.String(100), nullable=False, default="")
    typ_palety = db.Column(db.String(30), nullable=False, default="EUR")
    rodzaj_kompletacji = db.Column(db.String(30), nullable=False, default="JEDNORODNE")
    tryb_palety = db.Column(db.String(30), nullable=False, default="TYLKO_JEDNORODNA")
    wysokosc_warstwy_cm = db.Column(db.Float, nullable=False, default=0.0)
    updated_at = db.Column(db.String(50), nullable=True)

class KompletacjaKatalogWLuzyModel(db.Model):
    __tablename__ = 'kompletacja_katalog_w_luzy'
    id = db.Column(db.Integer, primary_key=True, autoincrement=True)
    indeks_w = db.Column(db.String(80), nullable=False)
    indeks_luzu = db.Column(db.String(80), nullable=False)
    nazwa_luzu = db.Column(db.String(250), nullable=False, default="")
    ilosc_na_w = db.Column(db.Integer, nullable=False, default=1)
    jm = db.Column(db.String(20), nullable=False, default="szt.")
    kolejnosc = db.Column(db.Integer, nullable=False, default=0)

class KompletacjaZamowienieModel(db.Model):
    __tablename__ = 'kompletacja_zamowienia'
    id = db.Column(db.Integer, primary_key=True, autoincrement=True)
    data_zlecenia = db.Column(db.String(20), nullable=False)
    nr_zlecenia = db.Column(db.String(80), nullable=False, default="")
    klient = db.Column(db.String(150), nullable=False, default="")
    oddzial_klienta = db.Column(db.String(150), nullable=False, default="")
    firma_transportowa = db.Column(db.String(150), nullable=False, default="")
    indeks_w = db.Column(db.String(80), nullable=False)
    nazwa_w = db.Column(db.String(250), nullable=False, default="")
    ilosc_w = db.Column(db.Integer, nullable=False, default=0)
    jm = db.Column(db.String(20), nullable=False, default="szt.")
    data_minimalna = db.Column(db.String(20), nullable=False, default="")
    stol_nr = db.Column(db.String(10), nullable=False, default="")
    priorytet = db.Column(db.Integer, nullable=False, default=0)
    ilosc_spakowana = db.Column(db.Integer, nullable=False, default=0)
    status = db.Column(db.String(30), nullable=False, default="NOWE")
    created_by = db.Column(db.String(80), nullable=True)
    created_at = db.Column(db.String(50), nullable=True)

class KompletacjaNosnikModel(db.Model):
    __tablename__ = 'kompletacja_nosniki'
    id = db.Column(db.Integer, primary_key=True, autoincrement=True)
    kod_nosnika = db.Column(db.String(80), unique=True, nullable=False)
    indeks_luzu = db.Column(db.String(80), nullable=False, default="")
    nazwa_luzu = db.Column(db.String(250), nullable=False, default="")
    ilosc_poczatkowa = db.Column(db.Integer, nullable=False, default=0)
    ilosc_biezaca = db.Column(db.Integer, nullable=False, default=0)
    data_przydatnosci = db.Column(db.String(20), nullable=False, default="")
    numer_partii = db.Column(db.String(100), nullable=False, default="")
    lokalizacja = db.Column(db.String(40), nullable=False, default="WG-BUFOR")
    status = db.Column(db.String(20), nullable=False, default="AKTYWNY")
    zrodlo_wpis_id = db.Column(db.Integer, nullable=True)
    created_by = db.Column(db.String(80), nullable=True)
    created_at = db.Column(db.String(50), nullable=True)
    updated_at = db.Column(db.String(50), nullable=True)

class KompletacjaRuchMagazynowyModel(db.Model):
    __tablename__ = 'kompletacja_ruchy_magazynowe'
    id = db.Column(db.Integer, primary_key=True, autoincrement=True)
    data_ruchu = db.Column(db.String(20), nullable=False)
    godzina = db.Column(db.String(10), nullable=False, default="")
    typ_ruchu = db.Column(db.String(30), nullable=False, default="ODLOZENIE")
    kod_nosnika = db.Column(db.String(80), nullable=False, default="")
    indeks_luzu = db.Column(db.String(80), nullable=False, default="")
    ilosc = db.Column(db.Integer, nullable=False, default=0)
    data_przydatnosci = db.Column(db.String(20), nullable=False, default="")
    numer_partii = db.Column(db.String(100), nullable=False, default="")
    lokalizacja_z = db.Column(db.String(40), nullable=False, default="")
    lokalizacja_do = db.Column(db.String(40), nullable=False, default="")
    stol_docelowy = db.Column(db.String(10), nullable=False, default="")
    indeks_w_docelowy = db.Column(db.String(80), nullable=False, default="")
    wymuszono_lider = db.Column(db.Boolean, nullable=False, default=False)
    powod_wymuszenia = db.Column(db.String(250), nullable=False, default="")
    uwagi = db.Column(db.String(250), nullable=False, default="")
    operator = db.Column(db.String(100), nullable=False, default="")

class KompletacjaHistoriaModel(db.Model):
    __tablename__ = 'kompletacja_historia'
    id = db.Column(db.Integer, primary_key=True, autoincrement=True)
    zamowienie_id = db.Column(db.Integer, nullable=True)
    grupa_pakowania_id = db.Column(db.String(60), nullable=False, default="")
    data_kompletacji = db.Column(db.String(20), nullable=False)
    godzina = db.Column(db.String(10), nullable=False, default="")
    zmiana = db.Column(db.String(10), nullable=False, default="1")
    stol_nr = db.Column(db.String(10), nullable=False, default="1")
    nr_zlecenia = db.Column(db.String(80), nullable=False, default="")
    klient = db.Column(db.String(150), nullable=False, default="")
    oddzial_klienta = db.Column(db.String(150), nullable=False, default="")
    firma_transportowa = db.Column(db.String(150), nullable=False, default="")
    indeks_w = db.Column(db.String(80), nullable=False)
    nazwa_w = db.Column(db.String(250), nullable=False, default="")
    indeks_luzu = db.Column(db.String(80), nullable=False, default="")
    nazwa_luzu = db.Column(db.String(250), nullable=False, default="")
    ilosc_luzu_spakowana = db.Column(db.Integer, nullable=False, default=0)
    ilosc_zamowiona = db.Column(db.Integer, nullable=False, default=0)
    ilosc_spakowana = db.Column(db.Integer, nullable=False, default=0)
    jm = db.Column(db.String(20), nullable=False, default="szt.")
    data_minimalna = db.Column(db.String(20), nullable=False, default="")
    data_przydatnosci_spakowana = db.Column(db.String(20), nullable=False, default="")
    numer_partii = db.Column(db.String(100), nullable=False, default="")
    paleta_mix = db.Column(db.String(80), nullable=False, default="")
    karton_okar = db.Column(db.String(100), nullable=False, default="")
    wieczko_okaw = db.Column(db.String(100), nullable=False, default="")
    typ_palety = db.Column(db.String(30), nullable=False, default="")
    operator = db.Column(db.String(100), nullable=False, default="")
    uwagi = db.Column(db.String(250), nullable=False, default="")

DEFAULT_EMPLOYEES_LIST = [
    ("EMPO070", "Giraldo Parra Diana Marcela"),
    ("EMPO037", "Logreira Marriaga Emanuel David"),
    ("EMPO022", "Perez Redondo Fredy Rafael"),
    ("EMPO101", "Burgos Cadena Alfredo Roberto"),
    ("EMPO023", "Masłowski Maciej"),
    ("EMPE002", "Kobets Maksym"),
    ("EMPO118", "Fuentes Sosa David Enrique"),
    ("EMPO120", "Tamarska Halyna"),
    ("EMPO029", "Rakitina Tamara"),
    ("EMPO107", "Sanchez Ramirez Cristopher Leandro"),
    ("EMPO062", "Artiaga DeLa Rosa Norana"),
    ("EMPO071", "Kyrychenko Viktoriia"),
    ("EMPO052", "Moreno Malambo Juan David"),
    ("EMPO014", "Hetnarowicz Dorota"),
    ("EMPO011", "Munoz Vera Daniel Mauricio"),
    ("EMPO051", "Espinosa Corrales Jonathan Alexis"),
    ("EMPO004", "Correa Agustin Joel"),
    ("EMPO122", "Siriachenko Olena"),
    ("EMPO038", "Ortiz Montes Andres Felipe"),
    ("EMPO055", "Avendano Ordonez Vanessa"),
    ("EMPO031", "Padilla Fernandez Melarith Paola"),
    ("EMPO024", "Poberezhna Iryna"),
    ("EMPO046", "Sobolevskyi Yevhenii"),
    ("EMPO084", "Nieto Camargo Diana Catalina"),
    ("EMP022", "Marszeniuk Kamil"),
    ("EMPO032", "Pardo Luna Emna Katerine"),
    ("EMPO103", "Potes Riascos Jhonny Alexander"),
    ("EMPO077", "Guerrero Palacios Fenis"),
    ("EMPO044", "Bielinskyi Artem"),
    ("EMP016", "Jaśkiewicz Karolina"),
    ("EMPO039", "Pineda Quintana Yina Valeria"),
    ("EMPO008", "Lashtur Anastasiia"),
    ("EMPO091", "Sobolevskyi Oleksandr"),
    ("EMPO086", "Sanchez Mancera Julian Andres"),
    ("EMPO030", "Sadowski Janusz"),
    ("EMPO108", "Galvis Rojas Jackson Jesus"),
    ("EMPO043", "Chmykhun Hennadii"),
    ("EMP027", "Pieróg Karol"),
    ("EMPO119", "Quinones Ferreira Heidy Maria"),
    ("EMP006", "Bator Urszula"),
    ("EMPO064", "Herrera Martinez Luz Carime"),
    ("EMPO109", "Suaza Quintero Marlon Adrian"),
    ("EMP017", "Kirko Justyna"),
    ("EMPO088", "Tsikhanovich Iryna"),
    ("EMPO040", "Torres Muriel Natalia Carolina"),
    ("EMPO020", "Llanos Jimenez Javier"),
    ("EMPO082", "Sanchez Cortes Devinson Andres"),
    ("EMP011", "Chomontek Mariusz"),
    ("EMPO049", "Zabaleta Sanchez Jhusty Sther"),
    ("EMPO001", "Campo Cueto Ninoska"),
    ("EMPO094", "Rivera Garcia Jose Manuel"),
    ("EMPO116", "Barroso Ferrer Zunilda"),
    ("EMP015", "Janicki Jacek"),
    ("EMPO076", "Rivera Reyes Andres Felipe"),
    ("EMPO018", "Munive Monsalvo Camilo Antonio"),
    ("EMP032", "Sawko Marcin"),
    ("EMPO112", "Moreno Diaz Andres David"),
    ("EMPO021", "Parra Calderon Brayan Fernando"),
    ("EMP003", "Artem (Operator) L1"),
    ("EMPO072", "Morales Barajas Fabian Dayanny"),
    ("EMPO115", "Valencia Ortiz Jakeline"),
    ("EMP018", "Kobus Piotr"),
    ("EMP031", "Sarzhevskyi Yevhen"),
    ("EMP024", "Musiał Damian"),
    ("EMPO012", "Denysova Ruslana"),
    ("EMPO041", "Dubovyk Iryna"),
    ("EMP002", "Mariusz Siwiński"),
    ("EMPO069", "Rojas Avila Jaeth Maryory"),
    ("EMPO067", "Osorio Suaza Angie Lorena"),
    ("EMPT001", "Srokosz Joanna"),
    ("EMPO027", "Carrero Rangel John Jairo"),
    ("EMPO073", "Reyes Castaneda Maikol Alexander"),
    ("EMP008", "Bogdanowicz Monika"),
    ("EMPO100", "Shkolna Anastasiia"),
    ("EMPO092", "Alvarez Begazo Alison Elvira"),
    ("EMPO063", "Avila Pena Omaira Viviana"),
    ("EMP028", "Polut Robert"),
    ("EMP010", "Bola Jeremiasz"),
    ("EMPO117", "Ferreira Jordan Maria Nereida"),
    ("EMPO053", "Patino Plata Yosert Felipe"),
    ("EMP005", "Artem Bielynski (operator)"),
    ("EMPO033", "Pastrana Jimenez Eva Sandrid"),
    ("EMPO080", "Herrera Yesenia Varon"),
    ("EMPO098", "Chmykhun Vira"),
    ("EMPO048", "Valencia Pineros Mery Giseth"),
    ("EMPO003", "Alfonso Avila Brayan Esneider"),
    ("EMPO012", "Tovar Luna Sebastian"),
    ("EMP013", "Dudek Dorota"),
    ("EMPO061", "Angulo Mendivil Jocabell Yolianys"),
    ("EMPO057", "Rodriguez Malvacea Iris Coromoto"),
    ("EMPO096", "Toledo Chaparro Yeferson Alexander"),
    ("EMPO056", "Bacilio Somoza Faustina"),
    ("EMPO110", "Florez Guerrero Idamis"),
    ("EMPO083", "Bacca Cruz Sirley Michell"),
    ("EMPO002", "Podoloschii Victor"),
    ("EMPE001", "Dubovyk Leonid"),
    ("EMPO010", "Sanchez Perez Juan Carlos"),
    ("EMPO045", "Ponomarenko Nazar"),
    ("EMP004", "Maciej Bąk (Operator)"),
    ("EMPO009", "Kryszewska (Haidash) Nataliia"),
    ("EMPO059", "Petryk Olena"),
    ("EMPO050", "Ramirez Jimenez Alex Ivan"),
    ("EMPO054", "Arcon Caceres Dana Marcela"),
    ("EMPO079", "Bustillo Bello Diego Armando"),
    ("EMPO075", "Bielova Olena"),
    ("EMPO078", "Serrano Ariza Diego Alejandro"),
    ("EMPO105", "Sabluk Inna"),
    ("EMPO025", "Nguyen Bao Ngan"),
    ("EMPO047", "Ramos Nieto Eduardo Luis"),
    ("EMP033", "Semmerling Andrzej"),
    ("EMPO066", "Munoz Talero Paula Mayerli"),
    ("EMPO102", "Santos Lora Valentina"),
    ("EMPO058", "Alvarez Calderon Bacilio Kiomi Mayra"),
    ("EMPO015", "Roa Delgado Angie Julieth"),
    ("EMPO036", "Fernandez Aranda Sandra Iris"),
    ("EMPO019", "Quiroga Silva Luis Edgar"),
    ("EMPO042", "Ponomarenko Oksana"),
    ("EMPO106", "Del Rio Lopez Sandra"),
    ("EMPO099", "Lazko Lidiia"),
    ("EMPE003", "Sosna Zinovia"),
    ("EMPO089", "Novikova Mariia"),
    ("EMPO093", "Bautista Quesada Breyder Jesid"),
    ("EMPO123", "Skunts Valerii"),
    ("EMPO090", "Petsko Oleksandr"),
    ("EMPO113", "Lasprilla Molina Victor Manuel"),
    ("EMPO087", "Netylkina Iryna"),
    ("EMPO085", "Ortega Ayala Gerson Andres"),
    ("EMP026", "Pęski Marek"),
    ("EMPO121", "Kantymyr Tetiana"),
    ("EMPO124", "Rodriguez Enciso Luis Eduardo"),
    ("EMP019", "Korzeniewski Piotr"),
    ("EMP007", "Bielańczuk Dawid"),
    ("EMPO095", "Bokova Nadiia"),
    ("EMPKJ001", "Kosicka Krystyna"),
    ("EMPO026", "Ardila Estupinan Catalina Julieth"),
    ("EMPO068", "Retamoza Castillo Francisco Javier"),
    ("EMPO114", "Duarte luna Monica Bibiana"),
    ("EMPO006", "Volodina Anastasiia"),
    ("EMPO016", "Sanguino Aparicio Marlin Danitza"),
    ("EMPO028", "Garcia Suarez Hellen Patricia"),
    ("EMP034", "Szereszewski Andrzej"),
    ("EMPO104", "Abakumau Vadzim"),
    ("EMPO060", "Abella Fernandez Johann Sebastian"),
    ("EMPO035", "Murillo Casas Javier Alejandro"),
    ("EMPO097", "Ibragimov Shukhrat"),
    ("EMPO081", "Hrytsiuk Mariia GW"),
    ("EMPO007", "Zabaleta Fernandez Keiber Luis"),
    ("EMPO111", "Romero Guzman Yarelis"),
    ("EMPO034", "Kaliusenko Artem"),
    ("EMPO065", "Iakuba Vladyslav"),
    ("EMPO074", "Valencia Munoz Wilmar Humberto"),
    ("EMPO005", "Khliebas Nataliia"),
    ("EMP021", "Łużyński Piotr"),
    ("EMPKJ002", "Witaszek Aleksandra"),
    ("EMPO017", "Larios Tuiran Andrea Carolina"),
    ("EMP020", "Kosior Roman"),
    ("EMP009", "Bogucki Robert"),
    ("EMPO013", "Cerquera Rodriguez David Ricardo"),
    ("EMP025", "Niewiadomski Arkadiusz"),
]

# --- FUNKCJE POMOCNICZE I IMPORT Z EXCELA ---

def klucz_sortowania_kodu(kod):
    kod_str = str(kod or "").strip()
    kod_bez_spacji = re.sub(r"\s+", "", kod_str)
    if kod_bez_spacji.isdigit():
        return (0, int(kod_bez_spacji), kod_str)
    cyfry = re.findall(r"\d+", kod_bez_spacji)
    if cyfry:
        return (1, int(cyfry[0]), kod_str)
    return (2, 0, kod_str)

def _czysc_tekst_excel(val):
    if val is None:
        return ""
    s = str(val).replace("\xa0", " ").replace("\n", " ").replace("\r", " ")
    return re.sub(r"\s+", " ", s).strip()

def _czysc_kod_ean(val):
    if val is None:
        return ""
    if isinstance(val, float) and val.is_integer():
        val = int(val)
    s = str(val).replace("\xa0", " ")
    return re.sub(r"\s+", " ", s).strip()

def _zapewnij_luz_w_katalogu_w(indeks_w, indeks_luzu, nazwa_luzu="", jm="szt."):
    idx_w = (indeks_w or "").strip()
    idx_l = (indeks_luzu or "").strip()
    if not idx_w or not idx_l:
        return
    istn = KompletacjaKatalogWLuzyModel.query.filter_by(indeks_w=idx_w, indeks_luzu=idx_l).first()
    if not istn:
        max_k = db.session.query(db.func.max(KompletacjaKatalogWLuzyModel.kolejnosc)).filter_by(indeks_w=idx_w).scalar() or 0
        db.session.add(KompletacjaKatalogWLuzyModel(
            indeks_w=idx_w,
            indeks_luzu=idx_l,
            nazwa_luzu=(nazwa_luzu or "").strip(),
            ilosc_na_w=1,
            jm=jm or "szt.",
            kolejnosc=max_k + 1
        ))
    elif nazwa_luzu and not istn.nazwa_luzu:
        istn.nazwa_luzu = nazwa_luzu.strip()

def importuj_baze_z_excela(sciezka="zestawienie do planu.xlsx"):
    if not os.path.exists(sciezka):
        return 0, f"Nie znaleziono pliku: {sciezka}"

    wb = openpyxl.load_workbook(sciezka, data_only=True)
    ws = wb["Arkusz1"] if "Arkusz1" in wb.sheetnames else wb.active

    zaimportowano = 0
    for r_idx in range(2, ws.max_row + 1):
        kod = _czysc_kod_ean(ws.cell(row=r_idx, column=3).value)
        odbiorca = _czysc_tekst_excel(ws.cell(row=r_idx, column=5).value)
        nazwa = _czysc_tekst_excel(ws.cell(row=r_idx, column=6).value)
        if not kod or not nazwa:
            continue

        indeks_luzu = _czysc_tekst_excel(ws.cell(row=r_idx, column=2).value)
        indeks_wg = _czysc_tekst_excel(ws.cell(row=r_idx, column=7).value)
        nazwa_wg = _czysc_tekst_excel(ws.cell(row=r_idx, column=8).value)
        oety_1 = _czysc_tekst_excel(ws.cell(row=r_idx, column=9).value)
        oety_2 = _czysc_tekst_excel(ws.cell(row=r_idx, column=10).value)
        okub = _czysc_tekst_excel(ws.cell(row=r_idx, column=11).value)
        oban_okan = _czysc_tekst_excel(ws.cell(row=r_idx, column=12).value)
        ofol_1 = _czysc_tekst_excel(ws.cell(row=r_idx, column=13).value)
        ofol_2 = _czysc_tekst_excel(ws.cell(row=r_idx, column=14).value)
        mhd_raw = ws.cell(row=r_idx, column=15).value

        try:
            mhd_val = int(float(str(mhd_raw).replace(",", ".").strip())) if mhd_raw is not None and str(mhd_raw).strip() != "" else 0
        except ValueError:
            mhd_val = 0

        art = ArtykulModel.query.get(kod)
        if art:
            art.nazwa = nazwa
            art.odbiorca = odbiorca
            art.indeks_luzu = indeks_luzu
            art.indeks_wg = indeks_wg
            art.nazwa_wg = nazwa_wg
            art.oety_1 = oety_1
            art.oety_2 = oety_2
            art.okub = okub
            art.oban_okan = oban_okan
            art.ofol_1 = ofol_1
            art.ofol_2 = ofol_2
            art.mhd_max = mhd_val
        else:
            db.session.add(ArtykulModel(
                kod=kod, nazwa=nazwa, odbiorca=odbiorca,
                indeks_luzu=indeks_luzu, indeks_wg=indeks_wg, nazwa_wg=nazwa_wg,
                oety_1=oety_1, oety_2=oety_2, okub=okub, oban_okan=oban_okan,
                ofol_1=ofol_1, ofol_2=ofol_2, mhd_max=mhd_val
            ))
        if indeks_wg:
            kat_w = KompletacjaKatalogWModel.query.get(indeks_wg)
            if not kat_w:
                db.session.add(KompletacjaKatalogWModel(
                    indeks_w=indeks_wg,
                    nazwa_w=nazwa_wg or nazwa,
                    jm="szt.",
                    indeks_luzu=indeks_luzu,
                    karton_okar=oban_okan or "",
                    updated_at=teraz_pl().isoformat()
                ))
            else:
                if nazwa_wg or nazwa:
                    kat_w.nazwa_w = nazwa_wg or nazwa
                if indeks_luzu:
                    kat_w.indeks_luzu = indeks_luzu
                if oban_okan and not kat_w.karton_okar:
                    kat_w.karton_okar = oban_okan
            if indeks_luzu:
                _zapewnij_luz_w_katalogu_w(indeks_wg, indeks_luzu, nazwa, "szt.")
        zaimportowano += 1

    db.session.commit()
    return zaimportowano, f"Zaimportowano/zaktualizowano {zaimportowano} artykułów z pliku {sciezka}."

def synchronizuj_katalog_w_z_produktow():
    now_iso = teraz_pl().isoformat()
    zmiana = False
    for art in ArtykulModel.query.all():
        idx_w = (art.indeks_wg or "").strip()
        if not idx_w:
            continue
        kat = KompletacjaKatalogWModel.query.get(idx_w)
        if not kat:
            db.session.add(KompletacjaKatalogWModel(
                indeks_w=idx_w,
                nazwa_w=(art.nazwa_wg or art.nazwa or "").strip(),
                jm="szt.",
                indeks_luzu=(art.indeks_luzu or "").strip(),
                karton_okar=(art.oban_okan or "").strip(),
                updated_at=now_iso
            ))
            zmiana = True
        else:
            if not kat.nazwa_w and (art.nazwa_wg or art.nazwa):
                kat.nazwa_w = (art.nazwa_wg or art.nazwa).strip()
                zmiana = True
            if not kat.indeks_luzu and art.indeks_luzu:
                kat.indeks_luzu = art.indeks_luzu.strip()
                zmiana = True
        if art.indeks_luzu:
            _zapewnij_luz_w_katalogu_w(idx_w, art.indeks_luzu, art.nazwa, "szt.")
            zmiana = True
    for kw in KompletacjaKatalogWModel.query.all():
        if kw.indeks_luzu:
            _zapewnij_luz_w_katalogu_w(kw.indeks_w, kw.indeks_luzu, "", kw.jm or "szt.")
            zmiana = True
    if zmiana:
        db.session.commit()

with app.app_context():
    db.create_all()

    for col_sql in [
        "ALTER TABLE linie_monitor_stan ADD COLUMN IF NOT EXISTS started_by_login VARCHAR(80)",
        "ALTER TABLE linie_monitor_stan ADD COLUMN IF NOT EXISTS zmiana VARCHAR(10) DEFAULT '1'",
        "ALTER TABLE linie_monitor_zdarzenia ADD COLUMN IF NOT EXISTS started_by_login VARCHAR(80)",
        "ALTER TABLE linie_monitor_zdarzenia ADD COLUMN IF NOT EXISTS ended_by_login VARCHAR(80)",
        "ALTER TABLE linie_monitor_zdarzenia ADD COLUMN IF NOT EXISTS zmiana VARCHAR(10) DEFAULT '1'",
        "ALTER TABLE pracownicy_sesje_aktywne ADD COLUMN IF NOT EXISTS zmiana VARCHAR(10) DEFAULT '1'",
        "ALTER TABLE pracownicy_sesje_historia ADD COLUMN IF NOT EXISTS zmiana VARCHAR(10) DEFAULT '1'",
        "ALTER TABLE linie_plan_stan ADD COLUMN IF NOT EXISTS wezwanie_opakowan_aktywne BOOLEAN DEFAULT FALSE",
        "ALTER TABLE produkty_baza ADD COLUMN IF NOT EXISTS indeks_luzu VARCHAR(80) DEFAULT ''",
        "ALTER TABLE produkty_baza ADD COLUMN IF NOT EXISTS indeks_wg VARCHAR(80) DEFAULT ''",
        "ALTER TABLE produkty_baza ADD COLUMN IF NOT EXISTS nazwa_wg VARCHAR(250) DEFAULT ''",
        "ALTER TABLE produkty_baza ADD COLUMN IF NOT EXISTS oety_1 VARCHAR(80) DEFAULT ''",
        "ALTER TABLE produkty_baza ADD COLUMN IF NOT EXISTS oety_2 VARCHAR(80) DEFAULT ''",
        "ALTER TABLE produkty_baza ADD COLUMN IF NOT EXISTS okub VARCHAR(80) DEFAULT ''",
        "ALTER TABLE produkty_baza ADD COLUMN IF NOT EXISTS oban_okan VARCHAR(80) DEFAULT ''",
        "ALTER TABLE produkty_baza ADD COLUMN IF NOT EXISTS ofol_1 VARCHAR(80) DEFAULT ''",
        "ALTER TABLE produkty_baza ADD COLUMN IF NOT EXISTS ofol_2 VARCHAR(80) DEFAULT ''",
        "ALTER TABLE produkty_baza ADD COLUMN IF NOT EXISTS mhd_max INTEGER DEFAULT 0",
        "ALTER TABLE produkty_baza ADD COLUMN IF NOT EXISTS partia_gora_zrodlo VARCHAR(30) DEFAULT 'oety_1'",
        "ALTER TABLE produkty_baza ADD COLUMN IF NOT EXISTS partia_dol_zrodlo VARCHAR(30) DEFAULT 'oety_2'",
        "ALTER TABLE plan_produkcyjny ADD COLUMN IF NOT EXISTS linia VARCHAR(10) DEFAULT ''",
        "ALTER TABLE plan_produkcyjny ADD COLUMN IF NOT EXISTS zmiana VARCHAR(10) DEFAULT ''",
        "ALTER TABLE plan_produkcyjny ADD COLUMN IF NOT EXISTS uwagi VARCHAR(250) DEFAULT ''",
        "ALTER TABLE plan_produkcyjny ADD COLUMN IF NOT EXISTS przyczyna_rozbieznosci VARCHAR(250) DEFAULT ''",
        "ALTER TABLE kompletacja_katalog_w ADD COLUMN IF NOT EXISTS kartony_na_warstwie INTEGER DEFAULT 0",
        "ALTER TABLE kompletacja_katalog_w ADD COLUMN IF NOT EXISTS ilosc_warstw INTEGER DEFAULT 0",
        "ALTER TABLE kompletacja_katalog_w ADD COLUMN IF NOT EXISTS ilosc_luzu_w_kartonie INTEGER DEFAULT 1",
        "ALTER TABLE kompletacja_katalog_w ADD COLUMN IF NOT EXISTS karton_okar VARCHAR(100) DEFAULT ''",
        "ALTER TABLE kompletacja_katalog_w ADD COLUMN IF NOT EXISTS wieczko_okaw VARCHAR(100) DEFAULT ''",
        "ALTER TABLE kompletacja_katalog_w ADD COLUMN IF NOT EXISTS typ_palety VARCHAR(30) DEFAULT 'EUR'",
        "ALTER TABLE kompletacja_historia ADD COLUMN IF NOT EXISTS grupa_pakowania_id VARCHAR(60) DEFAULT ''",
        "ALTER TABLE kompletacja_historia ADD COLUMN IF NOT EXISTS indeks_luzu VARCHAR(80) DEFAULT ''",
        "ALTER TABLE kompletacja_historia ADD COLUMN IF NOT EXISTS nazwa_luzu VARCHAR(250) DEFAULT ''",
        "ALTER TABLE kompletacja_historia ADD COLUMN IF NOT EXISTS ilosc_luzu_spakowana INTEGER DEFAULT 0",
        "ALTER TABLE kompletacja_historia ADD COLUMN IF NOT EXISTS karton_okar VARCHAR(100) DEFAULT ''",
        "ALTER TABLE kompletacja_historia ADD COLUMN IF NOT EXISTS wieczko_okaw VARCHAR(100) DEFAULT ''",
        "ALTER TABLE kompletacja_historia ADD COLUMN IF NOT EXISTS typ_palety VARCHAR(30) DEFAULT ''",
        "ALTER TABLE kompletacja_zamowienia ADD COLUMN IF NOT EXISTS firma_transportowa VARCHAR(150) DEFAULT ''",
        "ALTER TABLE kompletacja_historia ADD COLUMN IF NOT EXISTS firma_transportowa VARCHAR(150) DEFAULT ''",
        "ALTER TABLE kompletacja_katalog_w ADD COLUMN IF NOT EXISTS rodzaj_kompletacji VARCHAR(30) DEFAULT 'JEDNORODNE'",
        "ALTER TABLE kompletacja_katalog_w ADD COLUMN IF NOT EXISTS tryb_palety VARCHAR(30) DEFAULT 'TYLKO_JEDNORODNA'",
        "ALTER TABLE kompletacja_katalog_w ADD COLUMN IF NOT EXISTS wysokosc_warstwy_cm DOUBLE PRECISION DEFAULT 0",
        "ALTER TABLE kompletacja_zamowienia ADD COLUMN IF NOT EXISTS rodzaj_kompletacji VARCHAR(30) DEFAULT 'JEDNORODNE'",
        "ALTER TABLE kompletacja_zamowienia ADD COLUMN IF NOT EXISTS priorytet INTEGER DEFAULT 0",
        "ALTER TABLE kompletacja_historia ADD COLUMN IF NOT EXISTS rodzaj_kompletacji VARCHAR(30) DEFAULT 'JEDNORODNE'"
    ]:
        try:
            with db.engine.begin() as conn:
                conn.execute(text(col_sql))
        except Exception as mig_err:
            print(f'[MIGRATION WARN] {col_sql}: {mig_err}')


    admin_user = UzytkownikModel.query.filter_by(username="admin").first()
    if admin_user:
        dostepy = json.loads(admin_user.dostep)
        for req_perm in ["raporty", "mod_koncowki", "mod_produkcja", "mod_kompletacja", "magazyn_opak", "magazyn_luz"]:
            if req_perm not in dostepy:
                dostepy.append(req_perm)
        admin_user.dostep = json.dumps(dostepy)
        db.session.commit()

    if UzytkownikModel.query.count() == 0:
        domyslni_uzyt = {
            "admin": {
                "haslo": "admin123",
                "rola": "admin",
                "pelna_nazwa": "Administrator Systemu",
                "dostep": ["mod_koncowki", "mod_produkcja", "mod_kompletacja", "1", "2", "3", "4", "plan", "progress", "wydajnosc", "raporty", "db_art", "magazyn_opak", "magazyn_luz", "admin"]
            },
            "tetiana": {
                "haslo": "operator123",
                "rola": "operator",
                "pelna_nazwa": "Tetiana Kantymyr",
                "dostep": ["mod_koncowki", "mod_kompletacja", "1", "2", "3", "4", "progress", "wydajnosc", "raporty", "magazyn_opak", "magazyn_luz"]
            },
            "iryna": {
                "haslo": "operator123",
                "rola": "operator",
                "pelna_nazwa": "Poberezhna Iryna",
                "dostep": ["mod_koncowki", "mod_kompletacja", "1", "2", "3", "4", "progress", "wydajnosc", "raporty", "magazyn_opak", "magazyn_luz"]
            }
        }
        for usr, info in domyslni_uzyt.items():
            db.session.add(UzytkownikModel(
                username=usr, haslo=info["haslo"], rola=info["rola"],
                pelna_nazwa=info["pelna_nazwa"], dostep=json.dumps(info["dostep"])
            ))
        db.session.commit()

    if PracownikQrModel.query.count() == 0:
        for idx, (eid, ename) in enumerate(DEFAULT_EMPLOYEES_LIST):
            if not PracownikQrModel.query.get(eid):
                db.session.add(PracownikQrModel(emp_id=eid, imie_nazwisko=ename, stanowisko="", kolejnosc=idx))
        db.session.commit()

    for lid in [1, 2, 3, 4, 5, 6]:
        if not LiniaMonitorStanModel.query.get(lid):
            db.session.add(LiniaMonitorStanModel(linia_id=lid, status='IDLE', start_time_iso=None, reason='', started_by_login=None, zmiana='1'))
        if not LiniaPlanStanModel.query.get(lid):
            db.session.add(LiniaPlanStanModel(
                linia_id=lid, data_planu="", aktualny_kod="", nastepny_kod="",
                opakowania_ok=True, uwaga_opakowania="", wezwanie_opakowan_aktywne=False,
                updated_by=None, updated_at=None
            ))
    db.session.commit()
    synchronizuj_katalog_w_z_produktow()

def pobierz_posortowane_produkty():
    posortowane = sorted(ArtykulModel.query.all(), key=lambda p: klucz_sortowania_kodu(p.kod))
    produkty_dict = {
        p.kod: {
            "nazwa": p.nazwa,
            "odbiorca": p.odbiorca,
            "indeks_luzu": p.indeks_luzu or "",
            "indeks_wg": p.indeks_wg or "",
            "nazwa_wg": p.nazwa_wg or "",
            "oety_1": p.oety_1 or "",
            "oety_2": p.oety_2 or "",
            "okub": p.okub or "",
            "oban_okan": p.oban_okan or "",
            "ofol_1": p.ofol_1 or "",
            "ofol_2": p.ofol_2 or "",
            "mhd_max": int(p.mhd_max or 0),
            "partia_gora_zrodlo": p.partia_gora_zrodlo or "oety_1",
            "partia_dol_zrodlo": p.partia_dol_zrodlo or "oety_2"
        }
        for p in posortowane
    }
    return produkty_dict, [p.kod for p in posortowane]

def pobierz_liste_luzow_i_stany(produkty_baza, plan_dla_dnia=None):
    luzy_info = {}
    for kod_art, pi in (produkty_baza or {}).items():
        ind_l = (pi.get("indeks_luzu") or "").strip()
        if not ind_l:
            continue
        if ind_l not in luzy_info:
            luzy_info[ind_l] = {
                "indeks_luzu": ind_l,
                "nazwa_luzu": pi.get("nazwa") or pi.get("nazwa_wg") or "",
                "odbiorca": pi.get("odbiorca") or "",
                "artykuly": set(),
                "plan_szt": 0
            }
        elif not luzy_info[ind_l].get("odbiorca") and pi.get("odbiorca"):
            luzy_info[ind_l]["odbiorca"] = pi.get("odbiorca")
        luzy_info[ind_l]["artykuly"].add(kod_art)
        if plan_dla_dnia and kod_art in plan_dla_dnia:
            luzy_info[ind_l]["plan_szt"] += int(plan_dla_dnia.get(kod_art) or 0)

    wpisy_stany = LuzStanModel.query.order_by(LuzStanModel.data_przyjecia.desc(), LuzStanModel.id.desc()).all()
    suma_po_indeksie = {}
    partie_po_indeksie = {}
    for st in wpisy_stany:
        idx_s = (st.indeks_luzu or "").strip()
        if not idx_s:
            continue
        suma_po_indeksie[idx_s] = suma_po_indeksie.get(idx_s, 0) + int(st.ilosc or 0)
        if st.partia:
            partie_po_indeksie.setdefault(idx_s, [])
            if st.partia not in partie_po_indeksie[idx_s]:
                partie_po_indeksie[idx_s].append(st.partia)
        if idx_s not in luzy_info:
            luzy_info[idx_s] = {
                "indeks_luzu": idx_s,
                "nazwa_luzu": st.nazwa_luzu or "",
                "odbiorca": "",
                "artykuly": set(),
                "plan_szt": 0
            }

    lista_luzow = []
    for idx_l, r in luzy_info.items():
        lista_luzow.append({
            "indeks_luzu": idx_l,
            "nazwa_luzu": r["nazwa_luzu"],
            "odbiorca": r.get("odbiorca") or "-",
            "artykuly": sorted(list(r["artykuly"])),
            "plan_szt": r["plan_szt"],
            "stan_magazyn": suma_po_indeksie.get(idx_l, 0),
            "partie": partie_po_indeksie.get(idx_l, [])
        })
    lista_luzow.sort(key=lambda x: klucz_sortowania_kodu(x["indeks_luzu"]))

    stany_rows = [{
        "id": st.id,
        "indeks_luzu": st.indeks_luzu,
        "nazwa_luzu": st.nazwa_luzu or luzy_info.get(st.indeks_luzu, {}).get("nazwa_luzu", ""),
        "odbiorca": luzy_info.get(st.indeks_luzu, {}).get("odbiorca") or "-",
        "ilosc": int(st.ilosc or 0),
        "data_przyjecia": st.data_przyjecia,
        "partia": st.partia or "",
        "uwagi": st.uwagi or "",
        "updated_by": st.updated_by or "-",
        "updated_at": st.updated_at or ""
    } for st in wpisy_stany]

    return lista_luzow, stany_rows

def oblicz_zapotrzebowanie_opakowan(data_planu, produkty_baza, plan_dla_dnia):
    partie_db = {p.indeks: p.numer_partii for p in OpakowaniePartiaModel.query.all()}
    zapotrzebowanie = {}

    def _dodaj(kod_art, ind_val, typ_op, szt_plan, czy_ofol):
        ind = (ind_val or "").strip()
        if not ind:
            return
        if ind not in zapotrzebowanie:
            zapotrzebowanie[ind] = {
                "indeks": ind, "typ": typ_op, "ilosc_wymagana": 0,
                "wymaga_ofoli": czy_ofol, "aktualna_partia": partie_db.get(ind, ""),
                "artykuly": set()
            }
        zapotrzebowanie[ind]["artykuly"].add(kod_art)
        if czy_ofol:
            zapotrzebowanie[ind]["wymaga_ofoli"] = True
        else:
            zapotrzebowanie[ind]["ilosc_wymagana"] += int(szt_plan or 0)

    for kod_art, szt_plan in (plan_dla_dnia or {}).items():
        pi = produkty_baza.get(kod_art, {})
        _dodaj(kod_art, pi.get("oety_1"), "OETY", szt_plan, False)
        _dodaj(kod_art, pi.get("oety_2"), "OETY", szt_plan, False)
        _dodaj(kod_art, pi.get("okub"), "OKUB", szt_plan, False)
        _dodaj(kod_art, pi.get("oban_okan"), "OBAN/OKAN", szt_plan, False)
        _dodaj(kod_art, pi.get("ofol_1"), "OFOL", szt_plan, True)
        _dodaj(kod_art, pi.get("ofol_2"), "OFOL", szt_plan, True)

    for k_art, pi in produkty_baza.items():
        for fld, tp, is_f in [
            ("oety_1", "OETY", False), ("oety_2", "OETY", False),
            ("okub", "OKUB", False), ("oban_okan", "OBAN/OKAN", False),
            ("ofol_1", "OFOL", True), ("ofol_2", "OFOL", True)
        ]:
            ind = (pi.get(fld) or "").strip()
            if ind and ind not in zapotrzebowanie:
                zapotrzebowanie[ind] = {
                    "indeks": ind, "typ": tp, "ilosc_wymagana": 0,
                    "wymaga_ofoli": False, "aktualna_partia": partie_db.get(ind, ""),
                    "artykuly": set()
                }

    lista = [{
        "indeks": r["indeks"], "typ": r["typ"], "ilosc_wymagana": r["ilosc_wymagana"],
        "wymaga_ofoli": r["wymaga_ofoli"], "aktualna_partia": r["aktualna_partia"],
        "artykuly": sorted(list(r["artykuly"]))
    } for r in zapotrzebowanie.values()]
    lista.sort(key=lambda x: (x["typ"], x["indeks"]))
    return lista, partie_db

def pobierz_linie_plan_info(target_date=None):
    dzis_iso = target_date or teraz_pl().strftime('%Y-%m-%d')
    produkty_baza, _ = pobierz_posortowane_produkty()
    plan_po_kodzie = {p.kod: int(p.ilosc) for p in PlanModel.query.filter_by(data=dzis_iso).all()}
    wykonane_po_kodzie = {}
    for w in WpisProdukcyjnyModel.query.filter_by(data=dzis_iso).all():
        wykonane_po_kodzie[w.kod] = wykonane_po_kodzie.get(w.kod, 0) + int(w.ilosc)

    def _opis(kod):
        if not kod:
            return None
        info = produkty_baza.get(kod, {})
        plan_szt = plan_po_kodzie.get(kod, 0)
        wyk_szt = wykonane_po_kodzie.get(kod, 0)
        mhd_dni = int(info.get("mhd_max") or 0)
        try:
            mhd_data = (datetime.strptime(dzis_iso, '%Y-%m-%d') + timedelta(days=mhd_dni)).strftime('%Y-%m-%d') if mhd_dni > 0 else "-"
        except Exception:
            mhd_data = "-"
        return {
            "kod": kod, "nazwa": info.get("nazwa", "Nieznany"), "odbiorca": info.get("odbiorca", "-"),
            "plan_szt": plan_szt, "wykonane_szt": wyk_szt, "pozostalo_szt": max(plan_szt - wyk_szt, 0),
            "indeks_luzu": info.get("indeks_luzu", ""), "indeks_wg": info.get("indeks_wg", ""),
            "oety": " / ".join([x for x in [info.get("oety_1"), info.get("oety_2")] if x]),
            "okub_oban": " / ".join([x for x in [info.get("okub"), info.get("oban_okan")] if x]),
            "ofol": " / ".join([x for x in [info.get("ofol_1"), info.get("ofol_2")] if x]),
            "mhd_max": mhd_dni, "mhd_data": mhd_data
        }

    wynik = {}
    for lid in [1, 2, 3, 4, 5, 6]:
        st = LiniaPlanStanModel.query.get(lid)
        akt_kod = st.aktualny_kod if st else ""
        nast_kod = st.nastepny_kod if st else ""
        wynik[str(lid)] = {
            "lineId": lid, "dataPlanu": dzis_iso, "aktualnyKod": akt_kod, "nastepnyKod": nast_kod,
            "aktualny": _opis(akt_kod), "nastepny": _opis(nast_kod),
            "opakowaniaOk": bool(st.opakowania_ok) if st else True,
            "uwagaOpakowania": st.uwaga_opakowania if st else "",
            "wezwanieOpakowanAktywne": bool(st.wezwanie_opakowan_aktywne) if st else False,
            "updatedBy": st.updated_by if st else None, "updatedAt": st.updated_at if st else None
        }
    return wynik

def oblicz_czas_bez_nakladania(przedzialy):
    if not przedzialy:
        return 0.0
    posortowane = sorted(przedzialy, key=lambda x: x[0])
    polaczone = [list(posortowane[0])]
    for start, end in posortowane[1:]:
        if start <= polaczone[-1][1]:
            polaczone[-1][1] = max(polaczone[-1][1], end)
        else:
            polaczone.append([start, end])
    return sum(max(0.0, b - a) for a, b in polaczone)

def czy_ma_dostep_do_modulu(dostep_lista, rola, modul):
    if rola == 'admin':
        return True
    if modul == 'koncowki':
        return 'mod_koncowki' in dostep_lista or any(k in dostep_lista for k in ['1', '2', '3', '4'])
    if modul == 'produkcja':
        return 'mod_produkcja' in dostep_lista
    if modul == 'kompletacja':
        return ('mod_kompletacja' in dostep_lista) or ('wozek_only' in dostep_lista) or (rola == 'wozkowy')
    return False

def parse_iso_dt(iso_str):
    if not iso_str:
        return None
    try:
        dt = datetime.fromisoformat(iso_str.replace('Z', '+00:00'))
        if dt.tzinfo is not None:
            dt = dt.astimezone(TZ_PL).replace(tzinfo=None)
        return dt
    except Exception:
        return None

def format_sec_hhmmss(seconds):
    seconds = max(0, int(seconds or 0))
    return f"{seconds // 3600:02d}:{(seconds % 3600) // 60:02d}:{seconds % 60:02d}"

def zakoncz_wszystkie_linie_i_pracownikow(now_dt=None, login_uzytkownika='system'):
    now_dt = now_dt or teraz_pl()
    now_iso = now_dt.isoformat()
    today_iso = now_dt.strftime('%Y-%m-%d')

    for stan in LiniaMonitorStanModel.query.all():
        if stan.status != 'IDLE' and stan.start_time_iso:
            prev_dt = parse_iso_dt(stan.start_time_iso)
            dur = max(0, int((now_dt - prev_dt).total_seconds())) if prev_dt else 0
            ev_date = prev_dt.strftime('%Y-%m-%d') if prev_dt else (str(stan.start_time_iso)[:10] or today_iso)
            db.session.add(LiniaMonitorZdarzenieModel(
                linia_id=stan.linia_id,
                event_type='PRACA' if stan.status == 'RUNNING' else 'POSTÓJ',
                start_iso=str(stan.start_time_iso),
                end_iso=now_iso,
                duration_sec=dur,
                reason=stan.reason or '-',
                iso_date=ev_date,
                zmiana=stan.zmiana or '1',
                started_by_login=stan.started_by_login or login_uzytkownika,
                ended_by_login=login_uzytkownika
            ))
        stan.status = 'IDLE'
        stan.start_time_iso = None
        stan.reason = ''
        stan.started_by_login = None

    for act in PracownikSesjaAktywnaModel.query.all():
        act_dt = parse_iso_dt(act.start_time_iso)
        dur_emp = max(0, int((now_dt - act_dt).total_seconds())) if act_dt else 0
        db.session.add(PracownikSesjaHistoriaModel(
            emp_id=act.emp_id,
            emp_name=act.emp_name,
            line_id=act.line_id,
            zmiana=act.zmiana or '1',
            start_time_iso=str(act.start_time_iso),
            end_time_iso=now_iso,
            duration_sec=dur_emp,
            iso_date=act.iso_date or today_iso
        ))
        db.session.delete(act)

    db.session.commit()

def build_monitor_snapshot(target_date=None, active_shift=None):
    now_dt = teraz_pl()
    today_iso = target_date or now_dt.strftime('%Y-%m-%d')
    stany_db = {s.linia_id: s for s in LiniaMonitorStanModel.query.all()}
    zdarzenia_db = LiniaMonitorZdarzenieModel.query.filter_by(iso_date=today_iso).all()
    aktywne_db = PracownikSesjaAktywnaModel.query.filter_by(iso_date=today_iso).all()
    historia_emp_db = PracownikSesjaHistoriaModel.query.filter_by(iso_date=today_iso).all()
    line_plans = pobierz_linie_plan_info(today_iso)

    lines_payload = {}
    for lid in [1, 2, 3, 4, 5, 6]:
        s = stany_db.get(lid)
        status = s.status if s else 'IDLE'
        start_iso = s.start_time_iso if s else None
        start_dt = parse_iso_dt(start_iso)
        current_elapsed = max(0, int((now_dt - start_dt).total_seconds())) if (status != 'IDLE' and start_dt) else 0
        line_zm = s.zmiana if (s and s.zmiana) else (active_shift or '1')

        daily_work_sec = sum(
            int(h.duration_sec or 0) for h in zdarzenia_db
            if h.linia_id == lid and h.iso_date == today_iso and h.event_type == 'PRACA'
            and (not active_shift or (h.zmiana or '1') == active_shift)
        )
        daily_stop_sec = sum(
            int(h.duration_sec or 0) for h in zdarzenia_db
            if h.linia_id == lid and h.iso_date == today_iso and h.event_type == 'POSTÓJ'
            and (not active_shift or (h.zmiana or '1') == active_shift)
        )
        if not active_shift or line_zm == active_shift:
            if status == 'RUNNING':
                daily_work_sec += current_elapsed
            elif status == 'STOPPED':
                daily_stop_sec += current_elapsed

        total_emp_sec = sum(
            int(eh.duration_sec or 0) for eh in historia_emp_db
            if eh.line_id == lid and eh.iso_date == today_iso
            and (not active_shift or (eh.zmiana or '1') == active_shift)
        )
        line_active_emps = []
        for act in aktywne_db:
            if act.line_id == lid:
                act_zm = act.zmiana or '1'
                act_dt = parse_iso_dt(act.start_time_iso)
                if act_dt and (not active_shift or act_zm == active_shift):
                    total_emp_sec += max(0, int((now_dt - act_dt).total_seconds()))
                line_active_emps.append({
                    "id": act.id, "empId": act.emp_id, "empName": act.emp_name,
                    "zmiana": act_zm, "startTimeIso": act.start_time_iso
                })

        line_events = [{
            "id": h.id, "lineId": h.linia_id, "type": h.event_type, "zmiana": h.zmiana or '1',
            "startIso": h.start_iso, "endIso": h.end_iso, "durationSec": h.duration_sec,
            "reason": h.reason, "isoDate": h.iso_date,
            "startedByLogin": h.started_by_login, "endedByLogin": h.ended_by_login
        } for h in zdarzenia_db if h.linia_id == lid and h.iso_date == today_iso and (not active_shift or (h.zmiana or '1') == active_shift)]
        line_events.sort(key=lambda x: x["startIso"], reverse=True)

        lines_payload[str(lid)] = {
            "lineId": lid, "status": status, "zmiana": line_zm,
            "startTimeIso": start_iso, "reason": s.reason if s else '',
            "startedByLogin": s.started_by_login if s else None,
            "currentElapsedSec": current_elapsed, "dailyWorkSec": daily_work_sec,
            "dailyStopSec": daily_stop_sec, "totalEmpSec": total_emp_sec,
            "activeEmployees": line_active_emps, "recentEvents": line_events[:3],
            "planState": line_plans.get(str(lid), {})
        }
    return {"serverNowIso": now_dt.isoformat(), "todayIso": today_iso, "activeShift": active_shift, "lines": lines_payload}

# --- WIELOJĘZYCZNY SŁOWNIK (PL / EN / UK / ES) ---

T = {
    "pl": {
        "tytul": "Panel Realizacji Produkcji i Raportowania",
        "wybierz_zm": "Wybierz zmianę roboczą:",
        "rozpocznij": "Rozpocznij pracę",
        "zmiana": "Aktualna zmiana",
        "zmien_zm": "Zakończ / zmień zmianę",
        "zalog_op": "Zalogowany operator",
        "linia_1": "Linia 1", "linia_2": "Linia 2", "linia_3": "Linia 3", "linia_4": "Linia 4",
        "plan_tab": "Plan Produkcyjny", "prog_tab": "Postęp / Realizacja", "wydajnosc_tab": "Wydajność (Szt/h)",
        "raporty_tab": "Centrum Raportów", "db_art_tab": "Baza Artykułów", "magazyn_tab": "Magazyn Opakowań",
        "magazyn_luz_tab": "Magazyn Luzów", "admin_tab": "Panel Administratora",
        "zarejestruj": "Zarejestruj wyprodukowaną partię dla",
        "data_prod": "Data produkcji:", "kod_art": "Kod artykułu:", "wybierz_kod": "-- Wybierz kod artykułu --",
        "ilosc_szt": "Ilość sztuk (na koniec palety):", "wpisz_ilosc": "wpisz ilość na koniec...", "nazwa_ind": "Nazwa indeksu:",
        "odbiorca": "Odbiorca:", "data_przyd": "Data przydatności (min. +4 dni):", "nr_partii": "Nr partii produktu:",
        "ety_gora": "Etykieta GÓRNA:", "ety_dol": "Etykieta DOLNA:", "operator": "Operator:",
        "dodaj_btn": "Zarejestruj wyprodukowaną paletę / partię", "realizacja_biez": "Realizacja na bieżąco",
        "brak_wpisow": "Brak wpisów dla tej linii i daty.", "lacznie": "Łącznie wyprodukowano na linii:",
        "wklej_plan": "Zarządzanie Planem Produkcyjnym",
        "instrukcja_plan": "Wybierz datę planu, wklej dane z Excela (Kod [Tab] Ilość):",
        "zapisz_plan_btn": "Zapisz plan dla wybranej daty", "zarzadzanie_art": "Zarządzanie Bazą Artykułów",
        "dodaj_art_btn": "Zapisz artykuł", "istniejace_art": "Istniejące Artykuły", "usun": "[Usuń]", "edytuj": "[Edytuj]",
        "nowa_ilosc_szt": "Nowa ilość (szt.):", "zapisz_zmiane_btn": "Zapisz zmianę", "anuluj_btn": "Anuluj",
        "logowanie_tytul": "Logowanie do Systemu Produkcyjnego", "wybierz_modul_lbl": "Wybierz moduł systemu:",
        "mod_koncowki_nazwa": "📦 Końcówki Linii (Kompletacja / Palety / Raporty)",
        "mod_produkcja_nazwa": "⚙️ Moduł Produkcyjny (Linie 1–6 / Pracownicy / QR)",
        "mod_kompletacja_nazwa": "🛒 Moduł Kompletacji (Stoły 1–3 / Paletyzacja / MIX)",
        "login": "Login:", "haslo": "Hasło:", "zaloguj": "Zaloguj się",
        "brak_dostepu": "Brak uprawnień do tej sekcji lub modułu!", "wyloguj": "Wyloguj",
        "zarzadzanie_uzyt": "Zarządzanie Użytkownikami i Uprawnieniami",
        "bhp_tytul": "Wymagane potwierdzenia BHP i Kontroli:",
        "bhp_1": "Potwierdzam przeprowadzenie kontroli pracowników i czystości urządzeń przed przystąpieniem do pracy.",
        "bhp_2": "Potwierdzam prawidłowe oczyszczenie linii z pozostałych etykiet, banderol i kartonów przed rozpoczęciem produkcji kolejnego produktu.",
        "czas_pracy_tytul": "Czas pracy (WYMAGANE):",
        "czas_opis": "Kliknij Start Palety na początku (nie musisz podawać ilości). Koniec i ilość uzupełnisz na końcu.",
        "start_palety": "Start Palety", "koniec_palety": "Koniec Palety",
        "czas_start_lbl": "Czas Startu (Wymagane):", "czas_koniec_lbl": "Czas Końca (Wymagane):",
        "postep_tytul": "Łączny Postęp Produkcji",
        "podsumowanie_dnia": "Podsumowanie Dnia (Wszystkie Artykuły)",
        "realizacja_podstawowa": "Realizacja planu podstawowego (bez nadwyżek):",
        "realizacja_z_nadwyzka": "Realizacja łącznie z nadwyżkami:",
        "do_zrobienia": "Do zrobienia łącznie:", "wykonano": "Wykonano:", "pozostalo": "Pozostało:",
        "postep_art": "Postęp według poszczególnych artykułów:",
        "brak_planu_dzis": "Brak planu produkcyjnego na ten dzień.",
        "raport_wyd_tytul": "Raport Wydajności (Sztuk na Godzinę)",
        "raport_wyd_opis": "Poniższy raport przedstawia podział na poszczególne linie i zmiany (bez podwójnego liczenia nakładających się palet) oraz średnią produktywność w przeliczeniu na 1 godzinę.",
        "th_linia": "Linia", "th_zmiana": "Zmiana", "th_wyprodukowano": "Wyprodukowano sztuk", "th_czas_pracy": "Czas pracy (godziny)", "th_wydajnosc": "Wydajność (szt/h)",
        "laczna_suma_wypr": "Łączna suma wyprodukowana:", "laczny_czas": "Łączny czas pracy:", "srednia_wyd": "Średnia wydajność:",
        "brak_czasow": "Brak zarejestrowanych czasów pracy i palet dla wybranej daty.",
        "wybierz_dzien_plan": "Wybierz dzień planu:", "podglad_planu": "Podgląd zaplanowanej produkcji:", "brak_planow": "Brak zdefiniowanych planów produkcyjnych.",
        "dodaj_nowego_uzyt": "Dodaj / zaktualizuj użytkownika (wspólna baza loginów i haseł)",
        "imie_nazwisko": "Imię i Nazwisko operatora:", "rola": "Rola:",
        "uprawnienia_lbl": "Uprawnienia (moduły i zakładki):", "zapisz_uzyt_btn": "Zapisz użytkownika", "zarejestrowani_uzyt": "Zarejestrowani użytkownicy",
        "systemowy": "(systemowy)", "kol_kod": "Kod", "kol_nazwa": "Nazwa", "kol_odbiorca": "Odbiorca", "kol_akcja": "Akcja",
        "wybierz_dzien_hist": "Wybierz dzień do podglądu historii i generowania raportu (Admin):",
        "data_raportu_hist": "Data raportu / historii:", "tabela_nr": "#", "tabela_ilosc": "Ilość", "tabela_czas": "Czas pracy",
        "tabela_bhp": "Potwierdzenia BHP", "tabela_szczegoly": "Szczegóły",
        "nadwyzka": "Nadwyżka", "wybierz_dzien_prog": "Wybierz dzień do podglądu postępu:",
        "ph_kod": "np. 9999", "ph_nazwa": "Nazwa produktu", "ph_odbiorca": "Odbiorca", "ph_ilosc": "wpisz ilość na koniec...",
        "ph_etygora": "Wpisz etykietę górną...", "ph_etydol": "Wpisz etykietę dolną...",
        "plan_lbl": "Plan",
        "linia_prefix": "Linia",
        "st_running": "W PRACY", "st_stopped": "POSTÓJ", "st_idle": "ZAKOŃCZONO",
        "t_curr_work": "OBECNA PRACA", "t_curr_stop": "OBECNY POSTÓJ",
        "t_day_work": "ŁĄCZNA PRACA DZISIAJ", "t_day_stop": "ŁĄCZNY POSTÓJ DZISIAJ",
        "t_emp_sum": "👥 Suma Czasu Pracowników:",
        "scan_title": "🔍 Skaner ID Pracownika", "scan_ph": "Zeskanuj lub wpisz ID...",
        "no_emp": "Brak zalogowanych pracowników", "logout_emp": "Wymelduj",
        "btn_start": "▶ Start", "btn_stop": "⏹ Postój", "btn_end": "🏁 Koniec",
        "reason_lbl": "Przyczyna postoju (wymagana przed zatrzymaniem):",
        "reason_select_ph": "-- Wybierz przyczynę --", "reason_custom_ph": "Wpisz własną przyczynę...",
        "recent_events": "Ostatnie zdarzenia:", "no_events": "Brak zdarzeń",
        "ev_work": "PRACA", "ev_stop": "POSTÓJ",
        "r_mech": "Awaria mechaniczna", "r_mat": "Brak materiału", "r_change": "Przezbrojenie",
        "r_break": "Przerwa pracownicza", "r_qual": "Problem z jakością", "r_other": "Inny"
    },
    "en": {
        "tytul": "Production Execution & Reporting Panel",
        "wybierz_zm": "Select work shift:",
        "rozpocznij": "Start shift",
        "zmiana": "Current shift",
        "zmien_zm": "End / change shift",
        "zalog_op": "Logged-in operator",
        "linia_1": "Line 1", "linia_2": "Line 2", "linia_3": "Line 3", "linia_4": "Line 4",
        "plan_tab": "Production Plan", "prog_tab": "Progress / Execution", "wydajnosc_tab": "Efficiency (Pcs/h)",
        "raporty_tab": "Reports Hub", "db_art_tab": "Items Database", "magazyn_tab": "Packaging Warehouse",
        "magazyn_luz_tab": "Bulk Warehouse", "admin_tab": "Admin Panel",
        "zarejestruj": "Register produced batch for",
        "data_prod": "Production date:", "kod_art": "Item code:", "wybierz_kod": "-- Select item code --",
        "ilosc_szt": "Quantity (end of pallet):", "wpisz_ilosc": "enter end quantity...", "nazwa_ind": "Item name:",
        "odbiorca": "Customer:", "data_przyd": "Expiry date (min. +4 days):", "nr_partii": "Batch number:",
        "ety_gora": "TOP label:", "ety_dol": "BOTTOM label:", "operator": "Operator:",
        "dodaj_btn": "Register produced pallet / batch", "realizacja_biez": "Live execution",
        "brak_wpisow": "No entries for this line and date.", "lacznie": "Total produced on line:",
        "wklej_plan": "Production Plan Management",
        "instrukcja_plan": "Select plan date, paste data from Excel (Code [Tab] Qty):",
        "zapisz_plan_btn": "Save plan for selected date", "zarzadzanie_art": "Items Database Management",
        "dodaj_art_btn": "Save item", "istniejace_art": "Existing Items", "usun": "[Delete]", "edytuj": "[Edit]",
        "nowa_ilosc_szt": "New quantity (pcs):", "zapisz_zmiane_btn": "Save change", "anuluj_btn": "Cancel",
        "logowanie_tytul": "Production System Login", "wybierz_modul_lbl": "Select system module:",
        "mod_koncowki_nazwa": "📦 Line Ends (Packing / Pallets / Reports)",
        "mod_produkcja_nazwa": "⚙️ Production Module (Lines 1–6 / Workers / QR)",
        "mod_kompletacja_nazwa": "🛒 Order Picking Module (Tables 1–3 / Palletization / MIX)",
        "login": "Username:", "haslo": "Password:", "zaloguj": "Log in",
        "brak_dostepu": "No permissions for this section or module!", "wyloguj": "Log out",
        "zarzadzanie_uzyt": "Users & Permissions Management",
        "bhp_tytul": "Required HSE & Quality Checks:",
        "bhp_1": "I confirm worker check and equipment cleanliness before starting work.",
        "bhp_2": "I confirm proper line clearance from remaining labels, seals and cartons before starting next product.",
        "czas_pracy_tytul": "Working time (REQUIRED):",
        "czas_opis": "Click Pallet Start at the beginning. Enter end time and quantity at the end.",
        "start_palety": "Pallet Start", "koniec_palety": "Pallet End",
        "czas_start_lbl": "Start Time (Required):", "czas_koniec_lbl": "End Time (Required):",
        "postep_tytul": "Total Production Progress",
        "podsumowanie_dnia": "Daily Summary (All Items)",
        "realizacja_podstawowa": "Base plan completion (without surplus):",
        "realizacja_z_nadwyzka": "Completion including surplus:",
        "do_zrobienia": "Total planned:", "wykonano": "Completed:", "pozostalo": "Remaining:",
        "postep_art": "Progress by item:",
        "brak_planu_dzis": "No production plan for this day.",
        "raport_wyd_tytul": "Efficiency Report (Pieces per Hour)",
        "raport_wyd_opis": "Breakdown by line and shift (without double-counting overlapping pallets) and average hourly output.",
        "th_linia": "Line", "th_zmiana": "Shift", "th_wyprodukowano": "Produced pcs", "th_czas_pracy": "Working time (hours)", "th_wydajnosc": "Efficiency (pcs/h)",
        "laczna_suma_wypr": "Total produced:", "laczny_czas": "Total working time:", "srednia_wyd": "Average efficiency:",
        "brak_czasow": "No recorded times or pallets for selected date.",
        "wybierz_dzien_plan": "Select plan date:", "podglad_planu": "Planned production preview:", "brak_planow": "No production plans defined.",
        "dodaj_nowego_uzyt": "Add / update user (shared credentials database)",
        "imie_nazwisko": "Operator full name:", "rola": "Role:",
        "uprawnienia_lbl": "Permissions (modules and tabs):", "zapisz_uzyt_btn": "Save user", "zarejestrowani_uzyt": "Registered users",
        "systemowy": "(system)", "kol_kod": "Code", "kol_nazwa": "Name", "kol_odbiorca": "Customer", "kol_akcja": "Action",
        "wybierz_dzien_hist": "Select day to view history and generate report (Admin):",
        "data_raportu_hist": "Report / history date:", "tabela_nr": "#", "tabela_ilosc": "Qty", "tabela_czas": "Work time",
        "tabela_bhp": "HSE Checks", "tabela_szczegoly": "Details",
        "nadwyzka": "Surplus", "wybierz_dzien_prog": "Select day to view progress:",
        "ph_kod": "e.g. 9999", "ph_nazwa": "Product name", "ph_odbiorca": "Customer", "ph_ilosc": "enter end quantity...",
        "ph_etygora": "Enter top label...", "ph_etydol": "Enter bottom label...",
        "plan_lbl": "Plan",
        "linia_prefix": "Line",
        "st_running": "RUNNING", "st_stopped": "STOPPED", "st_idle": "IDLE",
        "t_curr_work": "CURRENT WORK", "t_curr_stop": "CURRENT STOP",
        "t_day_work": "TOTAL WORK TODAY", "t_day_stop": "TOTAL STOP TODAY",
        "t_emp_sum": "👥 Workers Total Time:",
        "scan_title": "🔍 Worker ID Scanner", "scan_ph": "Scan or enter ID...",
        "no_emp": "No workers logged in", "logout_emp": "Sign out",
        "btn_start": "▶ Start", "btn_stop": "⏹ Stop", "btn_end": "🏁 End",
        "reason_lbl": "Stop reason (required before stopping):",
        "reason_select_ph": "-- Select reason --", "reason_custom_ph": "Enter custom reason...",
        "recent_events": "Recent events:", "no_events": "No events",
        "ev_work": "WORK", "ev_stop": "STOP",
        "r_mech": "Mechanical failure", "r_mat": "Material shortage", "r_change": "Changeover",
        "r_break": "Worker break", "r_qual": "Quality issue", "r_other": "Other"
    },
    "uk": {
        "tytul": "Панель Виконання Виробництва та Звітів",
        "wybierz_zm": "Оберіть робочу зміну:",
        "rozpocznij": "Розпочати зміну",
        "zmiana": "Поточна зміна",
        "zmien_zm": "Завершити / змінити зміну",
        "zalog_op": "Авторизований оператор",
        "linia_1": "Лінія 1", "linia_2": "Лінія 2", "linia_3": "Лінія 3", "linia_4": "Лінія 4",
        "plan_tab": "План Виробництва", "prog_tab": "Прогрес / Виконання", "wydajnosc_tab": "Продуктивність (Шт/год)",
        "raporty_tab": "Центр Звітів", "db_art_tab": "База Артикулів", "magazyn_tab": "Склад Упаковки",
        "magazyn_luz_tab": "Склад Сировини (Лузи)", "admin_tab": "Панель Адміністратора",
        "zarejestruj": "Зареєструвати партію для",
        "data_prod": "Дата виробництва:", "kod_art": "Код артикулу:", "wybierz_kod": "-- Оберіть код артикулу --",
        "ilosc_szt": "Кількість штук (на кінець палети):", "wpisz_ilosc": "введіть кількість...", "nazwa_ind": "Назва артикулу:",
        "odbiorca": "Клієнт:", "data_przyd": "Термін придатності (мін. +4 дні):", "nr_partii": "Номер партії:",
        "ety_gora": "Етикетка ВЕРХНЯ:", "ety_dol": "Етикетка НИЖНЯ:", "operator": "Оператор:",
        "dodaj_btn": "Зареєструвати палету / партію", "realizacja_biez": "Поточне виконання",
        "brak_wpisow": "Немає записів для цієї лінії та дати.", "lacznie": "Всього вироблено на лінії:",
        "wklej_plan": "Керування Планом Виробництва",
        "instrukcja_plan": "Оберіть дату плану, вставте дані з Excel (Код [Tab] Кількість):",
        "zapisz_plan_btn": "Зберегти план на обрану дату", "zarzadzanie_art": "Керування Базою Артикулів",
        "dodaj_art_btn": "Зберегти артикул", "istniejace_art": "Наявні Артикули", "usun": "[Видалити]", "edytuj": "[Редагувати]",
        "nowa_ilosc_szt": "Нова кількість (шт.):", "zapisz_zmiane_btn": "Зберегти зміну", "anuluj_btn": "Скасувати",
        "logowanie_tytul": "Вхід до Виробничої Системи", "wybierz_modul_lbl": "Оберіть модуль системи:",
        "mod_koncowki_nazwa": "📦 Кінці Ліній (Пакування / Палети / Звіти)",
        "mod_produkcja_nazwa": "⚙️ Виробничий Модуль (Лінії 1–6 / Працівники / QR)",
        "mod_kompletacja_nazwa": "🛒 Модуль Комплектації (Столи 1–3 / Палетизація / MIX)",
        "login": "Логін:", "haslo": "Пароль:", "zaloguj": "Увійти",
        "brak_dostepu": "Немає прав доступу до цього розділу або модуля!", "wyloguj": "Вийти",
        "zarzadzanie_uzyt": "Керування Користувачами та Правами",
        "bhp_tytul": "Обов'язкові перевірки ОП та Контролю:",
        "bhp_1": "Підтверджую перевірку працівників та чистоти обладнання перед початком роботи.",
        "bhp_2": "Підтверджую очищення лінії від залишків етикеток, стрічок та коробок перед наступним продуктом.",
        "czas_pracy_tytul": "Час роботи (ОБОВ'ЯЗКОВО):",
        "czas_opis": "Натисніть Старт Палети на початку. Кінець і кількість введіть наприкінці.",
        "start_palety": "Старт Палети", "koniec_palety": "Кінець Палети",
        "czas_start_lbl": "Час Старту (Обов'язково):", "czas_koniec_lbl": "Час Кінця (Обов'язково):",
        "postep_tytul": "Загальний Прогрес Виробництва",
        "podsumowanie_dnia": "Підсумок Дня (Усі Артикули)",
        "realizacja_podstawowa": "Виконання базового плану (без надлишків):",
        "realizacja_z_nadwyzka": "Виконання разом з надлишками:",
        "do_zrobienia": "Заплановано всього:", "wykonano": "Виконано:", "pozostalo": "Залишилось:",
        "postep_art": "Прогрес за артикулами:",
        "brak_planu_dzis": "Немає плану виробництва на цей день.",
        "raport_wyd_tytul": "Звіт Продуктивності (Штук за Годину)",
        "raport_wyd_opis": "Розподіл за лініями та змінами (без подвійного підрахунку палет) та середня продуктивність за годину.",
        "th_linia": "Лінія", "th_zmiana": "Зміна", "th_wyprodukowano": "Вироблено шт", "th_czas_pracy": "Час роботи (год)", "th_wydajnosc": "Продуктивність (шт/год)",
        "laczna_suma_wypr": "Загальна сума виробленого:", "laczny_czas": "Загальний час роботи:", "srednia_wyd": "Середня продуктивність:",
        "brak_czasow": "Немає зафіксованих часів або палет за обрану дату.",
        "wybierz_dzien_plan": "Оберіть дату плану:", "podglad_planu": "Перегляд запланованого виробництва:", "brak_planow": "Планів виробництва не визначено.",
        "dodaj_nowego_uzyt": "Додати / оновити користувача (спільна база логінів та паролів)",
        "imie_nazwisko": "Ім'я та Прізвище оператора:", "rola": "Роль:",
        "uprawnienia_lbl": "Права доступу (модулі та вкладки):", "zapisz_uzyt_btn": "Зберегти користувача", "zarejestrowani_uzyt": "Зареєстровані користувачі",
        "systemowy": "(системний)", "kol_kod": "Код", "kol_nazwa": "Назва", "kol_odbiorca": "Клієнт", "kol_akcja": "Дія",
        "wybierz_dzien_hist": "Оберіть день для перегляду історії та звіту (Адмін):",
        "data_raportu_hist": "Дата звіту / історії:", "tabela_nr": "#", "tabela_ilosc": "Кількість", "tabela_czas": "Час роботи",
        "tabela_bhp": "Перевірки ОП", "tabela_szczegoly": "Деталі",
        "nadwyzka": "Надлишок", "wybierz_dzien_prog": "Оберіть день для перегляду прогресу:",
        "ph_kod": "напр. 9999", "ph_nazwa": "Назва продукту", "ph_odbiorca": "Клієнт", "ph_ilosc": "введіть кількість...",
        "ph_etygora": "Введіть верхню етикетку...", "ph_etydol": "Введіть нижню етикетку...",
        "plan_lbl": "План",
        "linia_prefix": "Лінія",
        "st_running": "В РОБОТІ", "st_stopped": "ПРОСТОЙ", "st_idle": "ЗАВЕРШЕНО",
        "t_curr_work": "ПОТОЧНА РОБОТА", "t_curr_stop": "ПОТОЧНИЙ ПРОСТОЙ",
        "t_day_work": "ВСЬОГО РОБОТИ СЬОГОДНІ", "t_day_stop": "ВСЬОГО ПРОСТОЮ СЬОГОДНІ",
        "t_emp_sum": "👥 Сума Часу Працівників:",
        "scan_title": "🔍 Сканер ID Працівника", "scan_ph": "Скануйте або введіть ID...",
        "no_emp": "Немає авторизованих працівників", "logout_emp": "Виписати",
        "btn_start": "▶ Старт", "btn_stop": "⏹ Простой", "btn_end": "🏁 Кінець",
        "reason_lbl": "Причина простою (обов'язково перед зупинкою):",
        "reason_select_ph": "-- Оберіть причину --", "reason_custom_ph": "Введіть власну причину...",
        "recent_events": "Останні події:", "no_events": "Немає подій",
        "ev_work": "РОБОТА", "ev_stop": "ПРОСТОЙ",
        "r_mech": "Механічна несправність", "r_mat": "Брак матеріалу", "r_change": "Переналагодження",
        "r_break": "Перерва працівника", "r_qual": "Проблема з якістю", "r_other": "Інше"
    },
    "es": {
        "tytul": "Panel de Ejecución de Producción e Informes",
        "wybierz_zm": "Selecciona el turno de trabajo:",
        "rozpocznij": "Iniciar turno",
        "zmiana": "Turno actual",
        "zmien_zm": "Finalizar / cambiar turno",
        "zalog_op": "Operador conectado",
        "linia_1": "Línea 1", "linia_2": "Línea 2", "linia_3": "Línea 3", "linia_4": "Línea 4",
        "plan_tab": "Plan de Producción", "prog_tab": "Progreso / Ejecución", "wydajnosc_tab": "Rendimiento (Uds/h)",
        "raporty_tab": "Centro de Informes", "db_art_tab": "Base de Artículos", "magazyn_tab": "Almacén de Envases",
        "magazyn_luz_tab": "Almacén de Granel", "admin_tab": "Panel de Administrador",
        "zarejestruj": "Registrar lote producido para",
        "data_prod": "Fecha de producción:", "kod_art": "Código de artículo:", "wybierz_kod": "-- Selecciona código de artículo --",
        "ilosc_szt": "Cantidad (fin de palé):", "wpisz_ilosc": "escribe cantidad final...", "nazwa_ind": "Nombre del artículo:",
        "odbiorca": "Cliente:", "data_przyd": "Fecha de caducidad (mín. +4 días):", "nr_partii": "Nº de lote:",
        "ety_gora": "Etiqueta SUPERIOR:", "ety_dol": "Etiqueta INFERIOR:", "operator": "Operador:",
        "dodaj_btn": "Registrar palé / lote producido", "realizacja_biez": "Ejecución en tiempo real",
        "brak_wpisow": "No hay registros para esta línea y fecha.", "lacznie": "Total producido en la línea:",
        "wklej_plan": "Gestión del Plan de Producción",
        "instrukcja_plan": "Selecciona la fecha del plan y pega datos de Excel (Código [Tab] Cantidad):",
        "zapisz_plan_btn": "Guardar plan para la fecha seleccionada", "zarzadzanie_art": "Gestión de Base de Artículos",
        "dodaj_art_btn": "Guardar artículo", "istniejace_art": "Artículos Existentes", "usun": "[Eliminar]", "edytuj": "[Editar]",
        "nowa_ilosc_szt": "Nueva cantidad (uds.):", "zapisz_zmiane_btn": "Guardar cambio", "anuluj_btn": "Cancelar",
        "logowanie_tytul": "Inicio de Sesión del Sistema de Producción", "wybierz_modul_lbl": "Selecciona el módulo del sistema:",
        "mod_koncowki_nazwa": "📦 Finales de Línea (Empaque / Palés / Informes)",
        "mod_produkcja_nazwa": "⚙️ Módulo de Producción (Líneas 1–6 / Operarios / QR)",
        "mod_kompletacja_nazwa": "🛒 Módulo de Preparación (Mesas 1–3 / Paletización / MIX)",
        "login": "Usuario:", "haslo": "Contraseña:", "zaloguj": "Iniciar sesión",
        "brak_dostepu": "¡Sin permisos para esta sección o módulo!", "wyloguj": "Cerrar sesión",
        "zarzadzanie_uzyt": "Gestión de Usuarios y Permisos",
        "bhp_tytul": "Controles Obligatorios de PRL y Calidad:",
        "bhp_1": "Confirmo el control del personal y la limpieza de los equipos antes de iniciar el trabajo.",
        "bhp_2": "Confirmo la correcta limpieza de la línea de etiquetas, precintos y cajas restantes antes del siguiente producto.",
        "czas_pracy_tytul": "Tiempo de trabajo (OBLIGATORIO):",
        "czas_opis": "Pulsa Inicio de Palé al empezar. Introduce la hora final y cantidad al terminar.",
        "start_palety": "Inicio de Palé", "koniec_palety": "Fin de Palé",
        "czas_start_lbl": "Hora de Inicio (Obligatorio):", "czas_koniec_lbl": "Hora de Fin (Obligatorio):",
        "postep_tytul": "Progreso Total de Producción",
        "podsumowanie_dnia": "Resumen del Día (Todos los Artículos)",
        "realizacja_podstawowa": "Cumplimiento del plan base (sin excedentes):",
        "realizacja_z_nadwyzka": "Cumplimiento incluyendo excedentes:",
        "do_zrobienia": "Planificado total:", "wykonano": "Realizado:", "pozostalo": "Restante:",
        "postep_art": "Progreso por artículo:",
        "brak_planu_dzis": "No hay plan de producción para este día.",
        "raport_wyd_tytul": "Informe de Rendimiento (Unidades por Hora)",
        "raport_wyd_opis": "Desglose por línea y turno (sin duplicar palés superpuestos) y productividad media por hora.",
        "th_linia": "Línea", "th_zmiana": "Turno", "th_wyprodukowano": "Uds. producidas", "th_czas_pracy": "Tiempo de trabajo (horas)", "th_wydajnosc": "Rendimiento (uds/h)",
        "laczna_suma_wypr": "Total producido:", "laczny_czas": "Tiempo total de trabajo:", "srednia_wyd": "Rendimiento medio:",
        "brak_czasow": "No hay tiempos ni palés registrados para la fecha seleccionada.",
        "wybierz_dzien_plan": "Selecciona fecha del plan:", "podglad_planu": "Vista previa de producción planificada:", "brak_planow": "No hay planes de producción definidos.",
        "dodaj_nowego_uzyt": "Añadir / actualizar usuario (base compartida de usuarios y contraseñas)",
        "imie_nazwisko": "Nombre y apellidos del operador:", "rola": "Rol:",
        "uprawnienia_lbl": "Permisos (módulos y pestañas):", "zapisz_uzyt_btn": "Guardar usuario", "zarejestrowani_uzyt": "Usuarios registrados",
        "systemowy": "(sistema)", "kol_kod": "Código", "kol_nazwa": "Nombre", "kol_odbiorca": "Cliente", "kol_akcja": "Acción",
        "wybierz_dzien_hist": "Selecciona día para ver historial y generar informe (Admin):",
        "data_raportu_hist": "Fecha de informe / historial:", "tabela_nr": "#", "tabela_ilosc": "Cant.", "tabela_czas": "Tiempo",
        "tabela_bhp": "Controles PRL", "tabela_szczegoly": "Detalles",
        "nadwyzka": "Excedente", "wybierz_dzien_prog": "Selecciona día para ver progreso:",
        "ph_kod": "ej. 9999", "ph_nazwa": "Nombre del producto", "ph_odbiorca": "Cliente", "ph_ilosc": "escribe cantidad final...",
        "ph_etygora": "Escribe etiqueta superior...", "ph_etydol": "Escribe etiqueta inferior...",
        "plan_lbl": "Plan",
        "linia_prefix": "Línea",
        "st_running": "EN MARCHA", "st_stopped": "PARADA", "st_idle": "FINALIZADO",
        "t_curr_work": "TRABAJO ACTUAL", "t_curr_stop": "PARADA ACTUAL",
        "t_day_work": "TRABAJO TOTAL HOY", "t_day_stop": "PARADA TOTAL HOY",
        "t_emp_sum": "👥 Tiempo Total Operarios:",
        "scan_title": "🔍 Escáner ID Operario", "scan_ph": "Escanea o escribe ID...",
        "no_emp": "No hay operarios conectados", "logout_emp": "Desconectar",
        "btn_start": "▶ Inicio", "btn_stop": "⏹ Parada", "btn_end": "🏁 Fin",
        "reason_lbl": "Motivo de parada (obligatorio antes de detener):",
        "reason_select_ph": "-- Selecciona motivo --", "reason_custom_ph": "Escribe un motivo propio...",
        "recent_events": "Últimos eventos:", "no_events": "Sin eventos",
        "ev_work": "TRABAJO", "ev_stop": "PARADA",
        "r_mech": "Fallo mecánico", "r_mat": "Falta de material", "r_change": "Cambio de formato",
        "r_break": "Pausa de operario", "r_qual": "Problema de calidad", "r_other": "Otro"
    }
}

def get_lang_dict():
    lang = session.get('lang', 'pl')
    if lang not in T:
        lang = 'pl'
    return T[lang], lang

LOGIN_TEMPLATE = """
<!DOCTYPE html>
<html lang="{{ lang }}">
<head>
    <meta charset="UTF-8">
    <title>{{ t.logowanie_tytul }}</title>
    <style>
        body { font-family: Arial, sans-serif; background: #0f172a; display: flex; justify-content: center; align-items: center; min-height: 100vh; margin: 0; padding: 15px; box-sizing: border-box; }
        .login-box { background: white; padding: 30px 34px; border-radius: 12px; box-shadow: 0 12px 28px rgba(0,0,0,0.35); width: 460px; max-width: 100%; }
        .top-lang { display: flex; justify-content: flex-end; gap: 6px; margin-bottom: 10px; flex-wrap: wrap; }
        .lang-pill { padding: 4px 10px; border-radius: 6px; font-size: 12px; font-weight: bold; text-decoration: none; border: 1px solid #cbd5e1; color: #334155; background: #f8fafc; }
        .lang-pill.active { background: #0284c7; color: white; border-color: #0284c7; }
        h3 { text-align: center; color: #0f172a; margin-top: 0; margin-bottom: 18px; font-size: 1.35rem; }
        label { font-weight: bold; display: block; margin-top: 14px; color: #334155; font-size: 13px; }
        input[type="text"], input[type="password"] { width: 100%; padding: 10px 12px; margin-top: 5px; border: 1px solid #cbd5e1; border-radius: 7px; box-sizing: border-box; font-size: 14px; }
        input:focus { outline: none; border-color: #0284c7; box-shadow: 0 0 0 3px rgba(2,132,199,0.18); }
        .module-grid { display: flex; flex-direction: column; gap: 10px; margin-top: 8px; }
        .module-card { border: 2px solid #e2e8f0; border-radius: 9px; padding: 12px 14px; cursor: pointer; display: flex; align-items: center; gap: 12px; transition: all 0.15s ease; background: #f8fafc; margin-top: 0; font-weight: normal; }
        .module-card:hover { border-color: #0284c7; background: #f0f9ff; }
        .module-card input[type="radio"] { width: 18px; height: 18px; margin: 0; cursor: pointer; }
        .module-title { font-weight: bold; font-size: 14px; color: #0f172a; }
        .module-desc { font-size: 12px; color: #64748b; margin-top: 2px; }
        button { background: #0284c7; color: white; border: none; padding: 12px; margin-top: 20px; cursor: pointer; width: 100%; font-size: 15px; border-radius: 7px; font-weight: bold; }
        button:hover { background: #0369a1; }
        .error { background: #fef2f2; color: #b91c1c; border: 1px solid #fecaca; padding: 10px; border-radius: 7px; font-size: 13px; text-align: center; margin-bottom: 12px; font-weight: bold; }
    </style>
</head>
<body>
<div class="login-box">
    <div class="top-lang">
        <a href="/set-lang/pl" class="lang-pill {{ 'active' if lang == 'pl' else '' }}">🇵🇱 PL</a>
        <a href="/set-lang/en" class="lang-pill {{ 'active' if lang == 'en' else '' }}">🇬🇧 EN</a>
        <a href="/set-lang/uk" class="lang-pill {{ 'active' if lang == 'uk' else '' }}">🇺🇦 UK</a>
        <a href="/set-lang/es" class="lang-pill {{ 'active' if lang == 'es' else '' }}">🇪🇸 ES</a>
    </div>
    <h3>🔐 {{ t.logowanie_tytul }}</h3>
    {% if error %}
        <div class="error">{{ error }}</div>
    {% endif %}
    <form method="POST" action="/login">
        <label>{{ t.wybierz_modul_lbl }}</label>
        <div class="module-grid">
            <label class="module-card">
                <input type="radio" name="modul" value="koncowki" {{ 'checked' if wybrany_modul not in ['produkcja', 'kompletacja'] else '' }}>
                <div>
                    <div class="module-title">{{ t.mod_koncowki_nazwa }}</div>
                    <div class="module-desc">{{ t.prog_tab }} • {{ t.plan_tab }} • {{ t.raporty_tab }}</div>
                </div>
            </label>
            <label class="module-card">
                <input type="radio" name="modul" value="produkcja" {{ 'checked' if wybrany_modul == 'produkcja' else '' }}>
                <div>
                    <div class="module-title">{{ t.mod_produkcja_nazwa }}</div>
                    <div class="module-desc">{{ t.t_curr_work }} • {{ t.t_curr_stop }} • {{ t.scan_title }}</div>
                </div>
            </label>
            <label class="module-card">
                <input type="radio" name="modul" value="kompletacja" {{ 'checked' if wybrany_modul == 'kompletacja' else '' }}>
                <div>
                    <div class="module-title">{{ t.mod_kompletacja_nazwa }}</div>
                    <div class="module-desc">Stoły 1–3 • Paletyzacja • Katalog W • MIX</div>
                </div>
            </label>
        </div>

        <label>{{ t.login }}</label>
        <input type="text" name="username" required autocomplete="off">
        <label>{{ t.haslo }}</label>
        <input type="password" name="password" required>
        <button type="submit">{{ t.zaloguj }}</button>
    </form>
</div>
</body>
</html>
"""

PRODUKCJA_MODULE_TEMPLATE = """
<!DOCTYPE html>
<html lang="{{ lang }}">
<head>
  <meta charset="UTF-8">
  <title>{{ t.mod_produkcja_nazwa }}</title>
  <script src="https://cdnjs.cloudflare.com/ajax/libs/qrcodejs/1.0.0/qrcode.min.js"></script>
  <style>
    * { box-sizing: border-box; font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; }
    body { background-color: #f1f5f9; margin: 0; padding: 20px; color: #1e293b; }
    .container { max-width: 1320px; margin: auto; }

    .shift-gate-box { background: white; padding: 36px 28px; border-radius: 14px; box-shadow: 0 8px 24px rgba(15,23,42,0.08); max-width: 520px; margin: 40px auto; text-align: center; border: 1px solid #cbd5e1; }
    .shift-gate-box h2 { margin-top: 0; color: #0f172a; }
    .shift-gate-box select { margin: 14px 0 18px 0; padding: 11px 12px; font-size: 0.95rem; }
    .btn-shift-start { background: #0284c7; color: white; border: none; padding: 12px 18px; border-radius: 8px; font-weight: bold; font-size: 0.95rem; cursor: pointer; width: 100%; }
    .btn-shift-start:hover { background: #0369a1; }

    .header-bar { display: flex; justify-content: space-between; align-items: center; margin-bottom: 16px; background: white; padding: 14px 22px; border-radius: 12px; box-shadow: 0 4px 12px rgba(0,0,0,0.05); flex-wrap: wrap; gap: 10px; }
    .header-meta { font-size: 0.9rem; color: #334155; display: flex; align-items: center; gap: 8px; flex-wrap: wrap; }
    .mod-badge { background: #0284c7; color: white; padding: 3px 9px; border-radius: 6px; font-size: 0.78rem; font-weight: bold; }
    .shift-badge { background: #0f172a; color: #f8fafc; padding: 3px 10px; border-radius: 6px; font-size: 0.8rem; font-weight: bold; }
    .header-buttons { display: flex; gap: 8px; flex-wrap: wrap; align-items: center; }

    .lang-box { display: inline-flex; gap: 4px; background: #f1f5f9; padding: 4px; border-radius: 8px; border: 1px solid #cbd5e1; }
    .lang-btn { padding: 5px 8px; border-radius: 6px; font-size: 0.78rem; font-weight: bold; text-decoration: none; color: #334155; }
    .lang-btn.active { background: #0f172a; color: white; }

    .btn-end-shift { background-color: #7c3aed; color: white; padding: 9px 14px; border: none; border-radius: 8px; font-weight: bold; cursor: pointer; font-size: 0.88rem; text-decoration: none; display: inline-block; }
    .btn-end-shift:hover { background-color: #6d28d9; }
    .btn-switch { background-color: #16a34a; color: white; padding: 9px 14px; border: none; border-radius: 8px; font-weight: bold; cursor: pointer; font-size: 0.88rem; text-decoration: none; display: inline-block; }
    .btn-switch:hover { background-color: #15803d; }
    .btn-komp { background-color: #6d28d9; color: white; padding: 9px 14px; border: none; border-radius: 8px; font-weight: bold; cursor: pointer; font-size: 0.88rem; text-decoration: none; display: inline-block; }
    .btn-komp:hover { background-color: #5b21b6; }
    .btn-report { background-color: #ea580c; color: white; padding: 9px 14px; border: none; border-radius: 8px; font-weight: bold; cursor: pointer; font-size: 0.88rem; text-decoration: none; display: inline-block; }
    .btn-report:hover { background-color: #c2410c; }
    .btn-logout { background-color: #dc2626; color: white; padding: 9px 14px; border: none; border-radius: 8px; font-weight: bold; cursor: pointer; font-size: 0.88rem; text-decoration: none; display: inline-block; }
    .btn-logout:hover { background-color: #b91c1c; }

    .subtabs { display: flex; gap: 8px; margin-bottom: 18px; flex-wrap: wrap; }
    .subtab-btn { padding: 10px 16px; border-radius: 8px; border: 1px solid #cbd5e1; background: white; color: #334155; font-weight: bold; cursor: pointer; font-size: 0.9rem; }
    .subtab-btn.active { background: #0f172a; color: white; border-color: #0f172a; }
    .subtab-btn.admin-sub { background: #fee2e2; color: #991b1b; border-color: #fca5a5; }
    .subtab-btn.admin-sub.active { background: #dc2626; color: white; border-color: #dc2626; }

    .grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(360px, 1fr)); gap: 20px; margin-bottom: 25px; }

    .card { background: white; border-radius: 12px; padding: 20px; box-shadow: 0 4px 12px rgba(0,0,0,0.06); transition: background-color 0.25s, border-color 0.25s; border: 2px solid transparent; }
    .card.running { background-color: #f0fdf4; border-color: #10b981; }
    .card.stopped { background-color: #fef2f2; border-color: #ef4444; }
    .card.idle { background-color: #f8fafc; border-color: #cbd5e1; }

    .card-header { display: flex; justify-content: space-between; align-items: center; margin-bottom: 12px; }
    .card-title { font-size: 1.25rem; font-weight: bold; margin: 0; }
    .status-badge { padding: 4px 10px; border-radius: 20px; font-weight: bold; font-size: 0.8rem; }
    .status-running { background-color: #d1fae5; color: #047857; }
    .status-stopped { background-color: #fee2e2; color: #b91c1c; }
    .status-idle { background-color: #e2e8f0; color: #475569; }

    .timers-container { display: flex; justify-content: space-around; margin: 10px 0 8px 0; background: rgba(255,255,255,0.8); padding: 10px; border-radius: 8px; border: 1px solid rgba(0,0,0,0.08); }
    .timer-box { text-align: center; }
    .timer-label { font-size: 0.7rem; text-transform: uppercase; font-weight: 700; color: #64748b; margin-bottom: 2px; }
    .timer-val { font-size: 1.2rem; font-family: monospace; font-weight: bold; color: #0f172a; }
    .timer-val.active-work { color: #059669; }
    .timer-val.active-stop { color: #dc2626; }

    .daily-timers-container { display: flex; justify-content: space-around; margin-bottom: 8px; background: rgba(255,255,255,0.8); padding: 8px; border-radius: 8px; border: 1px solid rgba(0,0,0,0.08); }
    .daily-timer-box { text-align: center; }
    .daily-timer-label { font-size: 0.68rem; text-transform: uppercase; font-weight: bold; color: #475569; margin-bottom: 2px; }
    .daily-timer-val { font-size: 1.05rem; font-family: monospace; font-weight: bold; }
    .daily-work-val { color: #047857; }
    .daily-stop-val { color: #b91c1c; }

    .total-emp-time-box { background: #eff6ff; border: 1px solid #bfdbfe; border-radius: 8px; padding: 10px 14px; margin-bottom: 12px; display: flex; justify-content: space-between; align-items: center; }
    .total-emp-time-label { font-size: 0.85rem; font-weight: bold; color: #1e40af; }
    .total-emp-time-val { font-size: 1.15rem; font-family: monospace; font-weight: bold; color: #1d4ed8; }

    .plan-line-box { background: rgba(255,255,255,0.92); border: 1px solid #cbd5e1; border-radius: 8px; padding: 10px; margin-bottom: 12px; }
    .plan-line-title { font-size: 0.8rem; font-weight: bold; color: #0f172a; margin-bottom: 6px; display: flex; justify-content: space-between; align-items: center; }
    .plan-line-field { margin-bottom: 6px; }
    .plan-line-field label { font-size: 0.72rem; font-weight: bold; color: #475569; display: block; margin-bottom: 2px; }
    .pack-status-row { display: flex; align-items: center; justify-content: space-between; gap: 8px; margin-top: 6px; padding: 6px 8px; border-radius: 6px; background: #f8fafc; border: 1px solid #e2e8f0; }
    .pack-check-label { display: flex; align-items: center; gap: 6px; font-size: 0.78rem; font-weight: bold; cursor: pointer; margin: 0; }
    .btn-save-plan { background: #0284c7; color: white; border: none; border-radius: 5px; padding: 6px 10px; font-size: 0.76rem; font-weight: bold; cursor: pointer; width: 100%; margin-top: 6px; }
    .btn-save-plan:hover { background: #0369a1; }
    .mat-preview { font-size: 0.72rem; color: #334155; background: #f1f5f9; padding: 5px 7px; border-radius: 5px; margin-top: 4px; }

    .emp-section { background: rgba(255,255,255,0.88); border: 1px solid rgba(0,0,0,0.08); border-radius: 8px; padding: 10px; margin-bottom: 12px; }
    .emp-section-title { font-size: 0.8rem; font-weight: bold; color: #0369a1; margin-bottom: 6px; display: flex; justify-content: space-between; align-items: center; }
    .emp-list { max-height: 95px; overflow-y: auto; font-size: 0.8rem; }
    .emp-item { display: flex; justify-content: space-between; align-items: center; background: white; padding: 4px 8px; border-radius: 4px; margin-bottom: 4px; border: 1px solid #e0f2fe; }
    .btn-remove-emp { background: #ef4444; color: white; border: none; border-radius: 4px; padding: 2px 7px; font-size: 0.72rem; cursor: pointer; }

    .scan-box { display: flex; gap: 5px; margin-bottom: 10px; }
    select, input { padding: 8px; border: 1px solid #cbd5e1; border-radius: 6px; font-size: 0.85rem; width: 100%; }

    .controls { display: flex; flex-direction: column; gap: 8px; }
    .btn-group { display: flex; flex-wrap: wrap; gap: 6px; }
    button.action-btn { flex: 1 1 auto; padding: 8px 6px; border: none; border-radius: 6px; font-weight: bold; cursor: pointer; font-size: 0.8rem; white-space: nowrap; }
    .btn-start { background-color: #10b981; color: white; }
    .btn-stop { background-color: #ef4444; color: white; }
    .btn-end { background-color: #475569; color: white; }
    .btn-disabled { opacity: 0.4; cursor: not-allowed !important; }

    .reason-box { background: #fff5f5; border: 1px solid #fecaca; border-radius: 8px; padding: 10px; margin-top: 5px; }
    .reason-box label { font-size: 0.75rem; font-weight: bold; color: #991b1b; display: block; margin-bottom: 4px; }

    .history { margin-top: 10px; border-top: 1px solid rgba(0,0,0,0.1); padding-top: 8px; max-height: 100px; overflow-y: auto; font-size: 0.78rem; }
    .history-item { margin-bottom: 4px; padding-bottom: 4px; border-bottom: 1px dashed rgba(0,0,0,0.1); }

    .panel-card { background: white; padding: 22px; border-radius: 12px; box-shadow: 0 4px 12px rgba(0,0,0,0.05); margin-bottom: 25px; }
    .qr-result { display: flex; align-items: center; gap: 20px; margin-top: 15px; background: #f8fafc; padding: 15px; border-radius: 8px; flex-wrap: wrap; border: 1px solid #e2e8f0; }

    .badge-54x85 {
      width: 54mm; height: 85mm; background: #ffffff; border: 1px dashed #94a3b8;
      border-radius: 3mm; padding: 4mm 3mm; display: flex; flex-direction: column;
      align-items: center; justify-content: space-between; text-align: center;
      page-break-inside: avoid; break-inside: avoid;
    }
    .badge-header { font-size: 7.5pt; font-weight: 700; letter-spacing: 0.5px; text-transform: uppercase; color: #475569; border-bottom: 1px solid #e2e8f0; width: 100%; padding-bottom: 1.5mm; }
    .badge-qr-box { display: flex; align-items: center; justify-content: center; margin: 1mm 0; }
    .badge-qr-box img, .badge-qr-box canvas { width: 34mm !important; height: 34mm !important; }
    .badge-id { font-size: 10.5pt; font-weight: 800; color: #0f172a; font-family: monospace; margin-top: 1mm; }
    .badge-name { font-size: 9pt; font-weight: 700; color: #1e293b; line-height: 1.25; max-height: 12mm; overflow: hidden; word-break: break-word; }

    .all-badges-container { margin-top: 20px; background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 10px; padding: 16px; }
    .all-badges-toolbar { display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 10px; margin-bottom: 14px; }
    .badges-grid { display: flex; flex-wrap: wrap; gap: 4mm; justify-content: flex-start; }

    .sortable-th { cursor: pointer; user-select: none; }
    .sortable-th:hover { background-color: #e2e8f0; }

    table { width: 100%; border-collapse: collapse; margin-top: 10px; }
    th, td { text-align: left; padding: 8px 10px; border-bottom: 1px solid #e2e8f0; font-size: 0.85rem; }
    th { background-color: #f1f5f9; color: #475569; }

    .row-flex { display: flex; gap: 12px; flex-wrap: wrap; align-items: flex-end; }
    .row-flex > div { flex: 1; min-width: 170px; }

    @media print {
      @page { margin: 6mm; }
      body * { visibility: hidden; }
      body.print-single #printableSingleBadge, body.print-single #printableSingleBadge * { visibility: visible; }
      body.print-single #printableSingleBadge { position: fixed; left: 0; top: 0; }
      body.print-all #printableAllBadges, body.print-all #printableAllBadges * { visibility: visible; }
      body.print-all #printableAllBadges { position: absolute; left: 0; top: 0; width: 100%; background: white !important; border: none !important; padding: 0 !important; margin: 0 !important; }
      body.print-all .all-badges-toolbar { display: none !important; }
      body.print-all .badges-grid { display: flex; flex-wrap: wrap; gap: 3mm; }
      .badge-54x85 { border: 0.25mm solid #cbd5e1; }
    }
  </style>
</head>
<body>
<div class="container">
  {% if not wypr_zmiana_prod %}
    <div class="header-bar">
      <div class="header-meta">
        <span class="mod-badge">{{ t.mod_produkcja_nazwa }}</span>
        <span><b>{{ t.zalog_op }}:</b> {{ pelna_nazwa }} ({{ role }})</span>
      </div>
      <div class="header-buttons">
        <div class="lang-box">
          <a href="/set-lang/pl" class="lang-btn {{ 'active' if lang == 'pl' else '' }}">PL</a>
          <a href="/set-lang/en" class="lang-btn {{ 'active' if lang == 'en' else '' }}">EN</a>
          <a href="/set-lang/uk" class="lang-btn {{ 'active' if lang == 'uk' else '' }}">UK</a>
          <a href="/set-lang/es" class="lang-btn {{ 'active' if lang == 'es' else '' }}">ES</a>
        </div>
        {% if role == 'admin' or can_access_koncowki %}
          <a href="/przelacz-modul/koncowki" class="btn-switch">🔀 {{ t.mod_koncowki_nazwa.split('(')[0] }}</a>
        {% endif %}
        {% if role == 'admin' or can_access_kompletacja %}
          <a href="/przelacz-modul/kompletacja" class="btn-komp">🛒 {{ t.mod_kompletacja_nazwa.split('(')[0] }}</a>
        {% endif %}
        <a href="/logout" class="btn-logout">🔒 {{ t.wyloguj }}</a>
      </div>
    </div>

    <div class="shift-gate-box">
      <h2>⚙️ {{ t.mod_produkcja_nazwa.split('(')[0] }}</h2>
      <p style="font-size:0.9rem; color:#475569; margin-top:4px;">{{ t.wybierz_zm }} Po zakończeniu zmiany wszystkie zdarzenia linii zostaną zamknięte, a pracownicy wymeldowani.</p>
      <form method="POST" action="/wybierz-zmiane">
        <select name="zmiana" required>
          <option value="1">Zmiana 1</option>
          <option value="2">Zmiana 2</option>
        </select>
        <button type="submit" class="btn-shift-start">▶ {{ t.rozpocznij }}</button>
      </form>
    </div>
  {% else %}
    <div class="header-bar">
      <div class="header-meta">
        <span class="mod-badge">{{ t.mod_produkcja_nazwa }}</span>
        <span class="shift-badge">{{ t.zmiana }}: Zmiana {{ wypr_zmiana_prod }}</span>
        <span><b>{{ t.zalog_op }}:</b> {{ pelna_nazwa }} ({{ role }})</span>
        <span>| <b>Plan ({{ plan_data_dzis }}):</b> <b>{{ plan_dzis_lista|length }}</b> poz.</span>
        <span>| <b>Auto-refresh:</b> <span style="color:#059669; font-weight:bold;">4s</span></span>
      </div>
      <div class="header-buttons">
        <div class="lang-box">
          <a href="/set-lang/pl" class="lang-btn {{ 'active' if lang == 'pl' else '' }}">PL</a>
          <a href="/set-lang/en" class="lang-btn {{ 'active' if lang == 'en' else '' }}">EN</a>
          <a href="/set-lang/uk" class="lang-btn {{ 'active' if lang == 'uk' else '' }}">UK</a>
          <a href="/set-lang/es" class="lang-btn {{ 'active' if lang == 'es' else '' }}">ES</a>
        </div>
        <a href="/reset-zmiana" class="btn-end-shift">⏹ {{ t.zmien_zm }}</a>
        {% if role == 'admin' or can_access_koncowki %}
          <a href="/przelacz-modul/koncowki" class="btn-switch">🔀 {{ t.mod_koncowki_nazwa.split('(')[0] }}</a>
        {% endif %}
        {% if role == 'admin' or can_access_kompletacja %}
          <a href="/przelacz-modul/kompletacja" class="btn-komp">🛒 {{ t.mod_kompletacja_nazwa.split('(')[0] }}</a>
        {% endif %}
        {% if role == 'admin' or 'raporty' in dostep %}
          <a href="/przelacz-modul/koncowki?linia=raporty" class="btn-report">📈 {{ t.raporty_tab }}</a>
        {% endif %}
        <a href="/logout" class="btn-logout">🔒 {{ t.wyloguj }}</a>
      </div>
    </div>

    <div class="subtabs">
      <button type="button" class="subtab-btn active" id="tabBtnLines" onclick="switchSubtab('lines')">🏭 {{ t.mod_produkcja_nazwa.split('(')[0] }}</button>
      <button type="button" class="subtab-btn" id="tabBtnEmployees" onclick="switchSubtab('employees')">👤 {{ t.zarejestrowani_uzyt.split()[0] }} & QR</button>
      {% if role == 'admin' %}
        <button type="button" class="subtab-btn admin-sub" id="tabBtnAdmin" onclick="switchSubtab('admin')">🔐 {{ t.admin_tab }}</button>
      {% endif %}
    </div>

    <div id="subtabLines">
      <div class="grid" id="linesContainer"></div>
    </div>

    <div id="subtabEmployees" style="display:none;">
      <div class="panel-card">
        <h3 style="margin-top:0;">👤 Baza Pracowników & Generator Kodów QR (54 mm × 85 mm)</h3>
        <p style="font-size:0.85rem; color:#475569; margin-top:0;">Kody QR są generowane z ID pracownika — istniejące wydrukowane plakietki pozostają w pełni kompatybilne. Stanowisko możesz dodać lub zmienić przez przycisk <b>Edytuj</b>.</p>

        <div class="row-flex" style="margin-bottom: 18px;">
          <div>
            <label style="font-size:0.78rem; font-weight:bold; color:#334155;">ID Pracownika</label>
            <input type="text" id="newEmpId" placeholder="np. EMPO070">
          </div>
          <div>
            <label style="font-size:0.78rem; font-weight:bold; color:#334155;">{{ t.imie_nazwisko }}</label>
            <input type="text" id="newEmpName" placeholder="{{ t.imie_nazwisko }}">
          </div>
          <div>
            <label style="font-size:0.78rem; font-weight:bold; color:#334155;">Stanowisko</label>
            <input type="text" id="newEmpRole" placeholder="np. Operator linii, Pakowacz...">
          </div>
          <div style="flex: 0 0 auto; display: flex; gap: 8px;">
            <button type="button" id="btnSaveEmp" onclick="registerEmployee()" style="background: #0284c7; color: white; border: none; padding: 9px 15px; border-radius: 6px; font-weight: bold; cursor: pointer;">Zapisz i QR</button>
            <button type="button" id="btnCancelEdit" onclick="cancelEdit()" style="background: #64748b; color: white; border: none; padding: 9px 12px; border-radius: 6px; font-weight: bold; cursor: pointer; display: none;">Anuluj</button>
            <button type="button" onclick="generateAllQRs()" style="background: #0f766e; color: white; border: none; padding: 9px 15px; border-radius: 6px; font-weight: bold; cursor: pointer;">🏷️ Wszystkie QR</button>
          </div>
        </div>

        <div id="qrResultContainer" class="qr-result" style="display: none;">
          <div id="printableSingleBadge">
            <div class="badge-54x85" id="singleBadgeCard">
              <div class="badge-header">Identyfikator</div>
              <div class="badge-qr-box" id="qrcode"></div>
              <div>
                <div class="badge-id" id="qrEmpId"></div>
                <div class="badge-name" id="qrEmpName"></div>
              </div>
            </div>
          </div>
          <div style="display: flex; flex-direction: column; gap: 8px;">
            <button type="button" onclick="printSingleBadge()" style="background: #475569; color: white; border: none; padding: 10px 16px; border-radius: 6px; cursor: pointer; font-weight: bold;">🖨️ Drukuj Plakietkę (54×85 mm)</button>
            <button type="button" onclick="document.getElementById('qrResultContainer').style.display='none'" style="background: #e2e8f0; color: #334155; border: none; padding: 8px 14px; border-radius: 6px; cursor: pointer; font-size: 0.85rem;">Ukryj podgląd</button>
          </div>
        </div>

        <div id="printableAllBadges" class="all-badges-container" style="display: none;">
          <div class="all-badges-toolbar">
            <div>
              <strong>🏷️ Wszystkie Plakietki QR (54 mm × 85 mm)</strong>
              <span id="allBadgesCount" style="margin-left: 8px; color: #475569; font-size: 0.85rem;"></span>
            </div>
            <div style="display: flex; gap: 8px;">
              <button type="button" onclick="printAllBadges()" style="background: #0284c7; color: white; border: none; padding: 8px 14px; border-radius: 6px; cursor: pointer; font-weight: bold;">🖨️ Drukuj Wszystkie Plakietki</button>
              <button type="button" onclick="closeAllQRs()" style="background: #64748b; color: white; border: none; padding: 8px 12px; border-radius: 6px; cursor: pointer; font-size: 0.85rem;">Zamknij</button>
            </div>
          </div>
          <div id="allBadgesGrid" class="badges-grid"></div>
        </div>

        <div style="margin-top: 20px; border-top: 2px solid #f1f5f9; padding-top: 15px;">
          <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 12px; flex-wrap: wrap; gap: 10px;">
            <h4 style="margin: 0; color: #334155;">📋 Lista Pracowników (<span id="empCountLabel">0</span>)</h4>

            <div style="display: flex; gap: 10px; align-items: center; flex-wrap: wrap;">
              <input type="text" id="filterPositionInput" placeholder="Filtruj po stanowisku..." oninput="renderRegisteredEmployeesTable()" style="padding: 6px 10px; border-radius: 6px; border: 1px solid #cbd5e1; font-size: 0.85rem; width: 190px;">

              <select id="filterSessionSelect" onchange="renderRegisteredEmployeesTable()" style="padding: 6px 10px; border-radius: 6px; border: 1px solid #cbd5e1; font-size: 0.85rem; width: auto;">
                <option value="all">Wszyscy pracownicy</option>
                <option value="active">Obecnie na linii</option>
                <option value="inactive">Poza linią</option>
              </select>

              <select id="sortSelect" onchange="changeSortMode(this.value)" style="padding: 6px 10px; border-radius: 6px; border: 1px solid #cbd5e1; font-size: 0.85rem; width: auto;">
                <option value="name-asc">Imię i Nazwisko (A-Z)</option>
                <option value="name-desc">Imię i Nazwisko (Z-A)</option>
                <option value="id-asc">ID Pracownika (Rosnąco)</option>
                <option value="id-desc">ID Pracownika (Malejąco)</option>
                <option value="pos-asc">Stanowisko (A-Z)</option>
                <option value="default">Kolejność domyślna</option>
              </select>

              <input type="text" id="searchEmpInput" placeholder="Szukaj ID lub nazwiska..." oninput="renderRegisteredEmployeesTable()" style="padding: 6px 10px; border-radius: 6px; border: 1px solid #cbd5e1; font-size: 0.85rem; width: 210px;">
            </div>
          </div>

          <table>
            <thead>
              <tr>
                <th class="sortable-th" onclick="toggleSort('id')">ID Pracownika <span id="sort-icon-id">↕️</span></th>
                <th class="sortable-th" onclick="toggleSort('name')">{{ t.imie_nazwisko }} <span id="sort-icon-name">↕</span></th>
                <th class="sortable-th" onclick="toggleSort('pos')">Stanowisko <span id="sort-icon-pos">↕</span></th>
                <th>Status na linii</th>
                <th style="text-align: right; padding-right: 15px;">{{ t.kol_akcja }}</th>
              </tr>
            </thead>
            <tbody id="registeredEmpTableBody"></tbody>
          </table>
        </div>
      </div>
    </div>

    {% if role == 'admin' %}
    <div id="subtabAdmin" style="display:none;">
      <div class="panel-card" style="background: #fef2f2; border: 1px solid #fecaca;">
        <h3 style="margin-top:0; color: #991b1b;">🔐 {{ t.zarzadzanie_uzyt }}</h3>
        <form id="prodUsrForm" method="POST" action="/admin/dodaj-uzytkownika" style="background: white; padding: 16px; border-radius: 8px; margin-bottom: 20px;">
          <input type="hidden" name="powrot_modul" value="produkcja">
          <div class="row-flex">
            <div>
              <label style="font-size:0.8rem; font-weight:bold;">{{ t.login }}</label>
              <input type="text" name="username" placeholder="np. jan_kowalski" required>
            </div>
            <div>
              <label style="font-size:0.8rem; font-weight:bold;">{{ t.haslo }}</label>
              <input type="password" name="password" placeholder="Nowe hasło (zostaw puste przy edycji)" required>
            </div>
            <div>
              <label style="font-size:0.8rem; font-weight:bold;">{{ t.imie_nazwisko }}</label>
              <input type="text" name="pelna_nazwa" placeholder="np. Jan Kowalski" required>
            </div>
            <div>
              <label style="font-size:0.8rem; font-weight:bold;">{{ t.rola }}</label>
              <select name="rola">
                <option value="operator">operator</option>
                <option value="wozkowy">wozkowy</option>
                <option value="admin">admin</option>
              </select>
            </div>
          </div>

          <div style="margin-top: 12px; display: flex; gap: 14px; flex-wrap: wrap; font-size: 0.85rem;">
            <label style="display:flex; align-items:center; gap:5px; font-weight:bold;"><input type="checkbox" name="dostep" value="mod_produkcja" checked style="width:auto;"> Moduł Produkcyjny</label>
            <label style="display:flex; align-items:center; gap:5px; font-weight:bold;"><input type="checkbox" name="dostep" value="mod_koncowki" checked style="width:auto;"> Moduł Końcówki Linii</label>
            <label style="display:flex; align-items:center; gap:5px; font-weight:bold;"><input type="checkbox" name="dostep" value="mod_kompletacja" checked style="width:auto;"> Moduł Kompletacji</label>
            <label style="display:flex; align-items:center; gap:5px; font-weight:bold;"><input type="checkbox" name="dostep" value="wozek_only" style="width:auto;"> Tylko Wózek (kiosk WG)</label>
            <label style="display:flex; align-items:center; gap:5px;"><input type="checkbox" name="dostep" value="1" checked style="width:auto;"> {{ t.linia_1 }}</label>
            <label style="display:flex; align-items:center; gap:5px;"><input type="checkbox" name="dostep" value="2" checked style="width:auto;"> {{ t.linia_2 }}</label>
            <label style="display:flex; align-items:center; gap:5px;"><input type="checkbox" name="dostep" value="3" checked style="width:auto;"> {{ t.linia_3 }}</label>
            <label style="display:flex; align-items:center; gap:5px;"><input type="checkbox" name="dostep" value="4" checked style="width:auto;"> {{ t.linia_4 }}</label>
            <label style="display:flex; align-items:center; gap:5px;"><input type="checkbox" name="dostep" value="plan" style="width:auto;"> {{ t.plan_tab }}</label>
            <label style="display:flex; align-items:center; gap:5px;"><input type="checkbox" name="dostep" value="progress" checked style="width:auto;"> {{ t.prog_tab }}</label>
            <label style="display:flex; align-items:center; gap:5px;"><input type="checkbox" name="dostep" value="wydajnosc" checked style="width:auto;"> {{ t.wydajnosc_tab }}</label>
            <label style="display:flex; align-items:center; gap:5px;"><input type="checkbox" name="dostep" value="raporty" checked style="width:auto;"> {{ t.raporty_tab }}</label>
            <label style="display:flex; align-items:center; gap:5px;"><input type="checkbox" name="dostep" value="db_art" style="width:auto;"> {{ t.db_art_tab }}</label>
            <label style="display:flex; align-items:center; gap:5px;"><input type="checkbox" name="dostep" value="magazyn_opak" checked style="width:auto;"> {{ t.magazyn_tab }}</label>
            <label style="display:flex; align-items:center; gap:5px;"><input type="checkbox" name="dostep" value="magazyn_luz" checked style="width:auto;"> {{ t.magazyn_luz_tab }}</label>
            <label style="display:flex; align-items:center; gap:5px;"><input type="checkbox" name="dostep" value="admin" style="width:auto;"> {{ t.admin_tab }}</label>
          </div>

          <button type="submit" style="background: #dc2626; color: white; border: none; padding: 10px 18px; border-radius: 6px; font-weight: bold; cursor: pointer; margin-top: 14px;">💾 {{ t.zapisz_uzyt_btn }}</button>
        </form>

        <div style="background: white; padding: 14px; border-radius: 8px;">
          <h4 style="margin-top:0;">{{ t.zarejestrowani_uzyt }}:</h4>
          <table>
            <thead>
              <tr><th>{{ t.login }}</th><th>{{ t.imie_nazwisko }}</th><th>{{ t.rola }}</th><th>{{ t.uprawnienia_lbl.split()[0] }}</th><th>{{ t.kol_akcja }}</th></tr>
            </thead>
            <tbody>
              {% for usr, info in uzytkownicy_baza.items() %}
              <tr>
                <td><b>{{ usr }}</b></td>
                <td>{{ info.pelna_nazwa }}</td>
                <td>{{ info.rola }}</td>
                <td>{{ info.dostep | join(', ') }}</td>
                <td>
                  <a href="javascript:void(0)" onclick='wypelnijProdUzytkownika({{ usr|tojson }}, {{ info.pelna_nazwa|tojson }}, {{ info.rola|tojson }}, {{ info.dostep|tojson }})' style="color:#0284c7;font-weight:bold;margin-right:8px;">{{ t.edytuj }}</a>
                  {% if usr != 'admin' %}
                    <a href="/admin/usun-uzytkownika/{{ usr }}?powrot_modul=produkcja" style="color: #dc2626; text-decoration: none; font-weight: bold;">{{ t.usun }}</a>
                  {% else %}
                    <i>{{ t.systemowy }}</i>
                  {% endif %}
                </td>
              </tr>
              {% endfor %}
            </tbody>
          </table>
        </div>
      </div>
    </div>
    {% endif %}
  {% endif %}
</div>

<script>
  const lines = [1, 2, 3, 4, 5, 6];
  const UI_T = {{ t | tojson }};
  const planDzisLista = {{ plan_dzis_lista_json | safe }};
  const planDataDzis = {{ plan_data_dzis | tojson }};
  const defaultReasons = [
    UI_T.r_mech,
    UI_T.r_mat,
    UI_T.r_change,
    UI_T.r_break,
    UI_T.r_qual,
    UI_T.r_other
  ];

  let employees = {{ employees_json | safe }};
  let snapshotData = {{ initial_snapshot_json | safe }};

  let editingEmpId = null;
  let currentSortMode = 'name-asc';
  let serverOffsetMs = 0;

  if (snapshotData && snapshotData.serverNowIso) {
    serverOffsetMs = new Date(snapshotData.serverNowIso).getTime() - Date.now();
  }

  function getSyncedNow() {
    return new Date(Date.now() + serverOffsetMs);
  }

  function formatTime(seconds) {
    seconds = Math.max(0, Math.floor(seconds || 0));
    const h = Math.floor(seconds / 3600);
    const m = Math.floor((seconds % 3600) / 60);
    const s = seconds % 60;
    return (h < 10 ? '0' + h : h) + ':' + (m < 10 ? '0' + m : m) + ':' + (s < 10 ? '0' + s : s);
  }

  function escapeHtml(text) {
    const div = document.createElement('div');
    div.textContent = text == null ? '' : String(text);
    return div.innerHTML;
  }

  function getStatusBadgeClass(status) {
    if (status === 'RUNNING') return 'status-running';
    if (status === 'STOPPED') return 'status-stopped';
    return 'status-idle';
  }

  function getStatusText(status) {
    if (status === 'RUNNING') return UI_T.st_running;
    if (status === 'STOPPED') return UI_T.st_stopped;
    return UI_T.st_idle;
  }

  function translateEventType(evType) {
    if (evType === 'PRACA') return UI_T.ev_work;
    if (evType === 'POSTÓJ') return UI_T.ev_stop;
    return evType;
  }

  async function safeParseJsonResponse(resp) {
    const rawText = await resp.text();
    try {
      return JSON.parse(rawText);
    } catch (e) {
      return { error: 'HTTP ' + resp.status + ': ' + rawText.slice(0, 200) };
    }
  }

  function switchSubtab(tab) {
    document.getElementById('subtabLines').style.display = tab === 'lines' ? 'block' : 'none';
    document.getElementById('subtabEmployees').style.display = tab === 'employees' ? 'block' : 'none';
    const adminEl = document.getElementById('subtabAdmin');
    if (adminEl) adminEl.style.display = tab === 'admin' ? 'block' : 'none';

    document.getElementById('tabBtnLines').classList.toggle('active', tab === 'lines');
    document.getElementById('tabBtnEmployees').classList.toggle('active', tab === 'employees');
    const adminBtn = document.getElementById('tabBtnAdmin');
    if (adminBtn) adminBtn.classList.toggle('active', tab === 'admin');
  }

  function wypelnijProdUzytkownika(username, pelnaNazwa, rola, dostepList) {
    const form = document.getElementById('prodUsrForm');
    if (!form) return;
    form.querySelector('input[name="username"]').value = username || '';
    const pw = form.querySelector('input[name="password"]');
    pw.value = '';
    pw.required = false;
    form.querySelector('input[name="pelna_nazwa"]').value = pelnaNazwa || '';
    form.querySelector('select[name="rola"]').value = rola || 'operator';
    form.querySelectorAll('input[type="checkbox"][name="dostep"]').forEach(function(cb) {
      cb.checked = Array.isArray(dostepList) && dostepList.includes(cb.value);
    });
    form.scrollIntoView({ behavior: 'smooth' });
  }

  function buildPlanOptionsHtml(selectedKod) {
    let html = '<option value="">-- Brak / nie wybrano --</option>';
    planDzisLista.forEach(function(item) {
      const sel = item.kod === selectedKod ? ' selected' : '';
      const label = item.kod + ' - ' + item.nazwa + ' (' + item.plan_szt + ' szt.)';
      html += '<option value="' + escapeHtml(item.kod) + '"' + sel + '>' + escapeHtml(label) + '</option>';
    });
    return html;
  }

  function updateLineMatPreview(lineId) {
    const aktSel = document.getElementById('plan-akt-' + lineId);
    const nastSel = document.getElementById('plan-nast-' + lineId);
    const prevEl = document.getElementById('plan-mat-preview-' + lineId);
    if (!prevEl) return;

    const aktKod = aktSel ? aktSel.value : '';
    const nastKod = nastSel ? nastSel.value : '';
    const aktItem = planDzisLista.find(function(x) { return x.kod === aktKod; });
    const nastItem = planDzisLista.find(function(x) { return x.kod === nastKod; });

    const parts = [];
    if (aktItem) {
      const mats = [aktItem.okub_oban, aktItem.ofol, aktItem.oety].filter(Boolean).join(' | ');
      parts.push('<b>Teraz:</b> ' + escapeHtml(aktItem.kod) + (mats ? ' [' + escapeHtml(mats) + ']' : '') + (aktItem.mhd_max ? ' • MHD ' + aktItem.mhd_max + 'd' : ''));
    }
    if (nastItem) {
      const matsN = [nastItem.okub_oban, nastItem.ofol, nastItem.oety].filter(Boolean).join(' | ');
      parts.push('<b>Następne:</b> ' + escapeHtml(nastItem.kod) + (matsN ? ' [' + escapeHtml(matsN) + ']' : ''));
    }
    prevEl.innerHTML = parts.length ? parts.join('<br>') : 'Wybierz pozycję z planu (' + escapeHtml(planDataDzis) + '), aby zobaczyć materiały.';
  }

  async function saveLinePlanState(lineId) {
    const aktKod = document.getElementById('plan-akt-' + lineId)?.value || '';
    const nastKod = document.getElementById('plan-nast-' + lineId)?.value || '';
    const packOk = Boolean(document.getElementById('plan-pack-ok-' + lineId)?.checked);
    const packNote = document.getElementById('plan-pack-note-' + lineId)?.value || '';

    const resp = await fetch('/api/produkcja/linia-plan', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        lineId: lineId,
        dataPlanu: planDataDzis,
        aktualnyKod: aktKod,
        nastepnyKod: nastKod,
        opakowaniaOk: packOk,
        uwagaOpakowania: packNote
      })
    });
    const data = await safeParseJsonResponse(resp);
    if (!resp.ok) {
      alert(data.error || 'Error');
      return;
    }
    if (snapshotData && snapshotData.lines && snapshotData.lines[String(lineId)] && data.linePlan && data.linePlan[String(lineId)]) {
      snapshotData.lines[String(lineId)].planState = data.linePlan[String(lineId)];
      applySnapshotToUI(snapshotData);
    }
  }

  function renderLinesSkeleton() {
    const container = document.getElementById('linesContainer');
    if (!container) return;
    container.innerHTML = '';
    lines.forEach(function(id) {
      const card = document.createElement('div');
      card.className = 'card idle';
      card.id = 'card-' + id;
      card.innerHTML =
        '<div class="card-header"><h2 class="card-title">' + escapeHtml(UI_T.linia_prefix) + ' ' + id + '</h2><span class="status-badge status-idle" id="badge-' + id + '">' + escapeHtml(UI_T.st_idle) + '</span></div>' +
        '<div class="timers-container">' +
          '<div class="timer-box"><div class="timer-label">' + escapeHtml(UI_T.t_curr_work) + '</div><div class="timer-val" id="work-timer-' + id + '">00:00:00</div></div>' +
          '<div class="timer-box"><div class="timer-label">' + escapeHtml(UI_T.t_curr_stop) + '</div><div class="timer-val" id="stop-timer-' + id + '">00:00:00</div></div>' +
        '</div>' +
        '<div class="daily-timers-container">' +
          '<div class="daily-timer-box"><div class="daily-timer-label">' + escapeHtml(UI_T.t_day_work) + '</div><div class="daily-timer-val daily-work-val" id="daily-work-timer-' + id + '">00:00:00</div></div>' +
          '<div class="daily-timer-box"><div class="daily-timer-label">' + escapeHtml(UI_T.t_day_stop) + '</div><div class="daily-timer-val daily-stop-val" id="daily-stop-timer-' + id + '">00:00:00</div></div>' +
        '</div>' +
        '<div class="total-emp-time-box">' +
          '<span class="total-emp-time-label">' + escapeHtml(UI_T.t_emp_sum) + ' <span id="emp-count-badge-' + id + '" style="background:#1d4ed8;color:white;padding:2px 7px;border-radius:10px;font-size:0.78rem;margin-left:4px;">0 os.</span></span>' +
          '<span class="total-emp-time-val" id="total-emp-timer-' + id + '">00:00:00</span>' +
        '</div>' +
        '<div class="plan-line-box">' +
          '<div class="plan-line-title"><span>📋 Plan na linii (' + escapeHtml(planDataDzis) + ')</span><span id="plan-pack-badge-' + id + '"></span></div>' +
          '<div class="plan-line-field">' +
            '<label>Produkujemy teraz:</label>' +
            '<select id="plan-akt-' + id + '" onchange="updateLineMatPreview(' + id + ')">' + buildPlanOptionsHtml('') + '</select>' +
          '</div>' +
          '<div class="plan-line-field">' +
            '<label>Następne w kolejce:</label>' +
            '<select id="plan-nast-' + id + '" onchange="updateLineMatPreview(' + id + ')">' + buildPlanOptionsHtml('') + '</select>' +
          '</div>' +
          '<div class="mat-preview" id="plan-mat-preview-' + id + '"></div>' +
          '<div class="pack-status-row">' +
            '<label class="pack-check-label"><input type="checkbox" id="plan-pack-ok-' + id + '" checked style="width:auto;"> Zapas opakowań (OKUB/OBAN/OFOL) na produkcji OK</label>' +
          '</div>' +
          '<input type="text" id="plan-pack-note-' + id + '" placeholder="Uwaga / notatka zapotrzebowania..." style="margin-top:6px; font-size:0.78rem;">' +
          '<button type="button" class="btn-save-plan" id="btn-save-plan-' + id + '">💾 Zapisz plan i zapas opakowań</button>' +
        '</div>' +
        '<div class="emp-section">' +
          '<div class="emp-section-title"><span>' + escapeHtml(UI_T.scan_title) + '</span><span id="emp-scan-count-' + id + '" style="background:#e0f2fe;color:#0369a1;padding:2px 8px;border-radius:10px;font-size:0.75rem;">0 zalogowanych</span></div>' +
          '<div class="scan-box">' +
            '<input type="text" id="manual-emp-' + id + '" placeholder="' + escapeHtml(UI_T.scan_ph) + '" onkeypress="handleScanKeyPress(event, ' + id + ')">' +
            '<button type="button" id="btn-scan-ok-' + id + '" style="background:#0284c7; color:white; border:none; border-radius:6px; cursor:pointer; padding:0 12px; font-weight:bold;">OK</button>' +
          '</div>' +
          '<div class="emp-list" id="emp-list-' + id + '"></div>' +
        '</div>' +
        '<div class="controls">' +
          '<div class="btn-group">' +
            '<button type="button" class="action-btn btn-start" id="btn-start-' + id + '">' + escapeHtml(UI_T.btn_start) + '</button>' +
            '<button type="button" class="action-btn btn-stop" id="btn-stop-' + id + '">' + escapeHtml(UI_T.btn_stop) + '</button>' +
            '<button type="button" class="action-btn btn-end" id="btn-end-' + id + '">' + escapeHtml(UI_T.btn_end) + '</button>' +
          '</div>' +
          '<div class="reason-box" id="reason-box-' + id + '">' +
            '<label>' + escapeHtml(UI_T.reason_lbl) + '</label>' +
            '<select id="reason-select-' + id + '" style="margin-bottom: 4px;">' +
              '<option value="">' + escapeHtml(UI_T.reason_select_ph) + '</option>' +
              defaultReasons.map(function(r) { return '<option value="' + escapeHtml(r) + '">' + escapeHtml(r) + '</option>'; }).join('') +
            '</select>' +
            '<input type="text" id="custom-reason-' + id + '" placeholder="' + escapeHtml(UI_T.reason_custom_ph) + '">' +
          '</div>' +
        '</div>' +
        '<div class="history"><strong>' + escapeHtml(UI_T.recent_events) + '</strong><div id="history-list-' + id + '"></div></div>';
      container.appendChild(card);

      const savePlanBtn = document.getElementById('btn-save-plan-' + id);
      if (savePlanBtn) savePlanBtn.onclick = function() { saveLinePlanState(id); };
      const scanOkBtn = document.getElementById('btn-scan-ok-' + id);
      if (scanOkBtn) scanOkBtn.onclick = function() { assignEmpManual(id); };
      const startBtn = document.getElementById('btn-start-' + id);
      if (startBtn) startBtn.onclick = function() { lineAction(id, 'start'); };
      const stopBtn = document.getElementById('btn-stop-' + id);
      if (stopBtn) stopBtn.onclick = function() { handleStopClick(id); };
      const endBtn = document.getElementById('btn-end-' + id);
      if (endBtn) endBtn.onclick = function() { lineAction(id, 'end'); };
    });
  }

  function applySnapshotToUI(snap) {
    if (!snap || !snap.lines) return;
    snapshotData = snap;
    if (snap.serverNowIso) {
      serverOffsetMs = new Date(snap.serverNowIso).getTime() - Date.now();
    }

    lines.forEach(function(id) {
      const lData = snap.lines[String(id)];
      if (!lData) return;

      const card = document.getElementById('card-' + id);
      if (card) card.className = 'card ' + String(lData.status || 'IDLE').toLowerCase();

      const badge = document.getElementById('badge-' + id);
      if (badge) {
        badge.className = 'status-badge ' + getStatusBadgeClass(lData.status);
        badge.innerText = getStatusText(lData.status);
      }

      const pState = lData.planState || {};
      const aktSel = document.getElementById('plan-akt-' + id);
      const nastSel = document.getElementById('plan-nast-' + id);
      const packOkChk = document.getElementById('plan-pack-ok-' + id);
      const packNoteInp = document.getElementById('plan-pack-note-' + id);
      const packBadge = document.getElementById('plan-pack-badge-' + id);

      if (aktSel && document.activeElement !== aktSel && (!card || !card.contains(document.activeElement))) {
        aktSel.value = pState.aktualnyKod || '';
      }
      if (nastSel && document.activeElement !== nastSel && (!card || !card.contains(document.activeElement))) {
        nastSel.value = pState.nastepnyKod || '';
      }
      if (packOkChk && document.activeElement !== packOkChk && (!card || !card.contains(document.activeElement))) {
        packOkChk.checked = pState.opakowaniaOk !== false;
      }
      if (packNoteInp && document.activeElement !== packNoteInp && (!card || !card.contains(document.activeElement))) {
        packNoteInp.value = pState.uwagaOpakowania || '';
      }
      if (packBadge) {
        if (pState.opakowaniaOk === false) {
          packBadge.innerHTML = '<span style="background:#fee2e2; color:#b91c1c; padding:2px 6px; border-radius:5px; font-size:0.7rem;">🚚 DOSTARCZYĆ</span>';
        } else {
          packBadge.innerHTML = '<span style="background:#dcfce7; color:#15803d; padding:2px 6px; border-radius:5px; font-size:0.7rem;">✅ ZAPAS OK</span>';
        }
      }
      updateLineMatPreview(id);

      const btnStart = document.getElementById('btn-start-' + id);
      const btnEnd = document.getElementById('btn-end-' + id);
      if (btnStart) btnStart.className = 'action-btn btn-start ' + (lData.status === 'RUNNING' ? 'btn-disabled' : '');
      if (btnEnd) btnEnd.className = 'action-btn btn-end ' + (lData.status === 'IDLE' ? 'btn-disabled' : '');

      const selectEl = document.getElementById('reason-select-' + id);
      const customEl = document.getElementById('custom-reason-' + id);
      if (selectEl && document.activeElement !== selectEl && lData.reason && defaultReasons.includes(lData.reason)) {
        selectEl.value = lData.reason;
      }
      if (customEl && document.activeElement !== customEl && lData.reason && !defaultReasons.includes(lData.reason)) {
        customEl.value = lData.reason;
      }

      const activeEmps = lData.activeEmployees || [];
      const empCount = activeEmps.length;
      const badgeEl = document.getElementById('emp-count-badge-' + id);
      if (badgeEl) badgeEl.innerText = empCount + ' os.';
      const scanBadgeEl = document.getElementById('emp-scan-count-' + id);
      if (scanBadgeEl) scanBadgeEl.innerText = empCount + ' zalogowanych';

      const empListEl = document.getElementById('emp-list-' + id);
      if (empListEl) {
        empListEl.innerHTML = '';
        if (activeEmps.length === 0) {
          empListEl.innerHTML = '<div style="color:#94a3b8; text-align:center; padding:4px;">' + escapeHtml(UI_T.no_emp) + '</div>';
        } else {
          activeEmps.forEach(function(s) {
            const row = document.createElement('div');
            row.className = 'emp-item';
            const labelSpan = document.createElement('span');
            labelSpan.innerHTML = '<strong>' + escapeHtml(s.empId) + '</strong>: ' + escapeHtml(s.empName) + ' <span style="color:#64748b;font-size:0.72rem;">(Z' + escapeHtml(s.zmiana || '1') + ')</span>';
            const delBtn = document.createElement('button');
            delBtn.type = 'button';
            delBtn.className = 'btn-remove-emp';
            delBtn.textContent = UI_T.logout_emp;
            delBtn.onclick = function() { removeEmpSession(s.empId, id); };
            row.appendChild(labelSpan);
            row.appendChild(delBtn);
            empListEl.appendChild(row);
          });
        }
      }

      const histEl = document.getElementById('history-list-' + id);
      if (histEl) {
        const events = lData.recentEvents || [];
        if (events.length === 0) {
          histEl.innerHTML = '<div style="color:#94a3b8;">' + escapeHtml(UI_T.no_events) + '</div>';
        } else {
          histEl.innerHTML = events.map(function(h) {
            const tStr = new Date(h.startIso).toLocaleTimeString();
            const who = (h.startedByLogin || h.endedByLogin) ? ' [' + escapeHtml(h.startedByLogin || '-') + ' → ' + escapeHtml(h.endedByLogin || '-') + ']' : '';
            return '<div class="history-item">[' + tStr + '] <strong>' + escapeHtml(translateEventType(h.type)) + '</strong> (Z' + escapeHtml(h.zmiana || '1') + ', ' + formatTime(h.durationSec) + ')' + who + (h.reason && h.reason !== '-' ? ' - ' + escapeHtml(h.reason) : '') + '</div>';
          }).join('');
        }
      }
    });

    tickLiveTimers();
    renderRegisteredEmployeesTable();
  }

  function tickLiveTimers() {
    if (!snapshotData || !snapshotData.lines) return;
    const nowMs = getSyncedNow().getTime();
    const snapAgeSec = snapshotData.serverNowIso
      ? Math.max(0, Math.floor((nowMs - new Date(snapshotData.serverNowIso).getTime()) / 1000))
      : 0;

    lines.forEach(function(id) {
      const lData = snapshotData.lines[String(id)];
      if (!lData) return;

      let liveElapsed = 0;
      if (lData.status !== 'IDLE' && lData.startTimeIso) {
        liveElapsed = Math.max(0, Math.floor((nowMs - new Date(lData.startTimeIso).getTime()) / 1000));
      }

      const workEl = document.getElementById('work-timer-' + id);
      const stopEl = document.getElementById('stop-timer-' + id);
      if (workEl && stopEl) {
        if (lData.status === 'RUNNING') {
          workEl.innerText = formatTime(liveElapsed);
          workEl.className = 'timer-val active-work';
          stopEl.innerText = '00:00:00';
          stopEl.className = 'timer-val';
        } else if (lData.status === 'STOPPED') {
          stopEl.innerText = formatTime(liveElapsed);
          stopEl.className = 'timer-val active-stop';
          workEl.innerText = '00:00:00';
          workEl.className = 'timer-val';
        } else {
          workEl.innerText = '00:00:00';
          workEl.className = 'timer-val';
          stopEl.innerText = '00:00:00';
          stopEl.className = 'timer-val';
        }
      }

      const liveDailyWork = (lData.dailyWorkSec || 0) + (lData.status === 'RUNNING' ? Math.max(0, liveElapsed - (lData.currentElapsedSec || 0)) : 0);
      const liveDailyStop = (lData.dailyStopSec || 0) + (lData.status === 'STOPPED' ? Math.max(0, liveElapsed - (lData.currentElapsedSec || 0)) : 0);

      const dwEl = document.getElementById('daily-work-timer-' + id);
      const dsEl = document.getElementById('daily-stop-timer-' + id);
      if (dwEl) dwEl.innerText = formatTime(liveDailyWork);
      if (dsEl) dsEl.innerText = formatTime(liveDailyStop);

      const teEl = document.getElementById('total-emp-timer-' + id);
      if (teEl) {
        const activeCount = (lData.activeEmployees || []).length;
        teEl.innerText = formatTime((lData.totalEmpSec || 0) + (activeCount * snapAgeSec));
      }
    });
  }

  async function refreshFromServer() {
    try {
      const resp = await fetch('/api/produkcja/snapshot?_=' + Date.now(), { cache: 'no-store' });
      if (resp.ok) {
        const data = await safeParseJsonResponse(resp);
        if (data && data.lines) {
          applySnapshotToUI(data);
        }
      }
    } catch (e) {}
  }

  async function lineAction(lineId, action, reason) {
    const resp = await fetch('/api/produkcja/linia-akcja', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ lineId: lineId, action: action, reason: reason || '' })
    });
    const data = await safeParseJsonResponse(resp);
    if (!resp.ok) {
      alert(data.error || 'Error');
      return;
    }
    if (action === 'start') {
      const sEl = document.getElementById('reason-select-' + lineId);
      const cEl = document.getElementById('custom-reason-' + lineId);
      if (sEl) sEl.value = '';
      if (cEl) cEl.value = '';
    }
    applySnapshotToUI(data.snapshot);
  }

  function handleStopClick(lineId) {
    const selectEl = document.getElementById('reason-select-' + lineId);
    const customEl = document.getElementById('custom-reason-' + lineId);
    const reason = (customEl && customEl.value.trim()) || (selectEl ? selectEl.value : '');
    if (!reason) {
      alert(UI_T.reason_lbl);
      if (selectEl) selectEl.focus();
      return;
    }
    lineAction(lineId, 'stop', reason);
  }

  function handleScanKeyPress(e, lineId) {
    if (e.key === 'Enter') assignEmpManual(lineId);
  }

  async function assignEmpManual(lineId) {
    const inputEl = document.getElementById('manual-emp-' + lineId);
    const empId = (inputEl && inputEl.value ? inputEl.value : '').trim();
    if (!empId) return;

    let customName = '';
    if (!employees[empId]) {
      if (confirm(empId + ' - ' + UI_T.imie_nazwisko)) {
        const name = prompt(UI_T.imie_nazwisko);
        if (!name || !name.trim()) return;
        customName = name.trim();
      } else {
        return;
      }
    }

    const resp = await fetch('/api/produkcja/skan-pracownika', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ lineId: lineId, empId: empId, newName: customName })
    });
    const data = await safeParseJsonResponse(resp);
    if (!resp.ok) {
      alert(data.error || 'Error');
      return;
    }
    if (data.employees) employees = data.employees;
    if (inputEl) inputEl.value = '';
    applySnapshotToUI(data.snapshot);
  }

  async function removeEmpSession(empId, lineId) {
    const resp = await fetch('/api/produkcja/wymelduj-pracownika', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ lineId: lineId, empId: empId })
    });
    const data = await safeParseJsonResponse(resp);
    if (!resp.ok) {
      alert(data.error || 'Error');
      return;
    }
    if (data.snapshot) {
      applySnapshotToUI(data.snapshot);
    }
  }

  async function registerEmployee() {
    const idInput = document.getElementById('newEmpId');
    const nameInput = document.getElementById('newEmpName');
    const roleInput = document.getElementById('newEmpRole');

    const empId = idInput.value.trim();
    const imieNazwisko = nameInput.value.trim();
    const stanowisko = roleInput.value.trim();

    if (!empId || !imieNazwisko) {
      alert("ID & " + UI_T.imie_nazwisko);
      return;
    }

    const resp = await fetch('/api/pracownicy/zapisz', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        empId: empId,
        imieNazwisko: imieNazwisko,
        stanowisko: stanowisko,
        isEdit: Boolean(editingEmpId)
      })
    });
    const data = await safeParseJsonResponse(resp);
    if (!resp.ok) {
      alert(data.error || 'Error');
      return;
    }
    employees = data.employees;
    renderRegisteredEmployeesTable();
    generateQR(empId, imieNazwisko);

    if (!editingEmpId) {
      idInput.value = '';
      nameInput.value = '';
      roleInput.value = '';
    } else {
      cancelEdit();
    }
  }

  function generateQR(id, name) {
    const rec = employees[id];
    const empName = name !== undefined ? name : (rec ? rec.imie_nazwisko : '');
    const container = document.getElementById('qrcode');
    container.innerHTML = '';
    new QRCode(container, { text: id, width: 160, height: 160, correctLevel: QRCode.CorrectLevel.M });
    document.getElementById('qrEmpId').textContent = id;
    document.getElementById('qrEmpName').textContent = empName;
    document.getElementById('qrResultContainer').style.display = 'flex';
  }

  function generateAllQRs() {
    const keys = getSortedFilteredEmployeeKeys();
    const grid = document.getElementById('allBadgesGrid');
    const container = document.getElementById('printableAllBadges');
    const countEl = document.getElementById('allBadgesCount');

    if (keys.length === 0) {
      alert(UI_T.no_emp);
      return;
    }

    grid.innerHTML = '';
    countEl.textContent = '(' + keys.length + ')';
    container.style.display = 'block';

    keys.forEach(function(id) {
      const badge = document.createElement('div');
      badge.className = 'badge-54x85';

      const header = document.createElement('div');
      header.className = 'badge-header';
      header.textContent = 'Identyfikator';

      const qrBox = document.createElement('div');
      qrBox.className = 'badge-qr-box';

      const infoBox = document.createElement('div');
      const idEl = document.createElement('div');
      idEl.className = 'badge-id';
      idEl.textContent = id;

      const nameEl = document.createElement('div');
      nameEl.className = 'badge-name';
      nameEl.textContent = employees[id].imie_nazwisko;

      infoBox.appendChild(idEl);
      infoBox.appendChild(nameEl);
      badge.appendChild(header);
      badge.appendChild(qrBox);
      badge.appendChild(infoBox);
      grid.appendChild(badge);

      new QRCode(qrBox, { text: id, width: 160, height: 160, correctLevel: QRCode.CorrectLevel.M });
    });

    container.scrollIntoView({ behavior: 'smooth', block: 'start' });
  }

  function closeAllQRs() {
    document.getElementById('printableAllBadges').style.display = 'none';
    document.getElementById('allBadgesGrid').innerHTML = '';
  }

  function printSingleBadge() {
    document.body.classList.remove('print-all');
    document.body.classList.add('print-single');
    window.print();
    setTimeout(function() { document.body.classList.remove('print-single'); }, 300);
  }

  function printAllBadges() {
    document.body.classList.remove('print-single');
    document.body.classList.add('print-all');
    window.print();
    setTimeout(function() { document.body.classList.remove('print-all'); }, 300);
  }

  function editEmployee(id) {
    const rec = employees[id];
    if (!rec) return;
    editingEmpId = id;
    document.getElementById('newEmpId').value = id;
    document.getElementById('newEmpId').disabled = true;
    document.getElementById('newEmpName').value = rec.imie_nazwisko || '';
    document.getElementById('newEmpRole').value = rec.stanowisko || '';
    document.getElementById('btnSaveEmp').innerText = '💾';
    document.getElementById('btnCancelEdit').style.display = 'inline-block';
    document.getElementById('newEmpRole').focus();
  }

  function cancelEdit() {
    editingEmpId = null;
    const idInput = document.getElementById('newEmpId');
    idInput.value = '';
    idInput.disabled = false;
    document.getElementById('newEmpName').value = '';
    document.getElementById('newEmpRole').value = '';
    document.getElementById('btnSaveEmp').innerText = 'Zapisz i QR';
    document.getElementById('btnCancelEdit').style.display = 'none';
  }

  async function deleteEmployee(id) {
    const rec = employees[id];
    if (!rec) return;
    if (confirm(id + " - " + rec.imie_nazwisko + "?")) {
      const resp = await fetch('/api/pracownicy/usun', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ empId: id })
      });
      const data = await safeParseJsonResponse(resp);
      if (resp.ok && data.employees) {
        employees = data.employees;
        renderRegisteredEmployeesTable();
      }
    }
  }

  function getActiveEmpMap() {
    const map = {};
    if (!snapshotData || !snapshotData.lines) return map;
    lines.forEach(function(lid) {
      const lData = snapshotData.lines[String(lid)];
      if (lData && lData.activeEmployees) {
        lData.activeEmployees.forEach(function(act) { map[act.empId] = lid; });
      }
    });
    return map;
  }

  function changeSortMode(mode) {
    currentSortMode = mode;
    renderRegisteredEmployeesTable();
  }

  function toggleSort(field) {
    if (field === 'id') currentSortMode = currentSortMode === 'id-asc' ? 'id-desc' : 'id-asc';
    else if (field === 'name') currentSortMode = currentSortMode === 'name-asc' ? 'name-desc' : 'name-asc';
    else if (field === 'pos') currentSortMode = currentSortMode === 'pos-asc' ? 'default' : 'pos-asc';
    document.getElementById('sortSelect').value = currentSortMode;
    renderRegisteredEmployeesTable();
  }

  function getSortedFilteredEmployeeKeys() {
    const searchVal = (document.getElementById('searchEmpInput')?.value || '').toLowerCase().trim();
    const posFilterVal = (document.getElementById('filterPositionInput')?.value || '').toLowerCase().trim();
    const sessionFilter = document.getElementById('filterSessionSelect')?.value || 'all';
    const activeMap = getActiveEmpMap();

    let keys = Object.keys(employees);

    if (searchVal) {
      keys = keys.filter(function(k) {
        const rec = employees[k];
        return k.toLowerCase().includes(searchVal) || String(rec.imie_nazwisko || '').toLowerCase().includes(searchVal);
      });
    }
    if (posFilterVal) {
      keys = keys.filter(function(k) {
        return String(employees[k].stanowisko || '').toLowerCase().includes(posFilterVal);
      });
    }
    if (sessionFilter === 'active') keys = keys.filter(function(k) { return Boolean(activeMap[k]); });
    else if (sessionFilter === 'inactive') keys = keys.filter(function(k) { return !activeMap[k]; });

    keys.sort(function(a, b) {
      const recA = employees[a];
      const recB = employees[b];
      if (currentSortMode === 'name-asc') return String(recA.imie_nazwisko || '').localeCompare(String(recB.imie_nazwisko || ''));
      if (currentSortMode === 'name-desc') return String(recB.imie_nazwisko || '').localeCompare(String(recA.imie_nazwisko || ''));
      if (currentSortMode === 'id-asc') return a.localeCompare(b);
      if (currentSortMode === 'id-desc') return b.localeCompare(a);
      if (currentSortMode === 'pos-asc') return String(recA.stanowisko || '').localeCompare(String(recB.stanowisko || ''));
      return (recA.kolejnosc || 0) - (recB.kolejnosc || 0);
    });

    return keys;
  }

  function renderRegisteredEmployeesTable() {
    const tbody = document.getElementById('registeredEmpTableBody');
    if (!tbody) return;
    const keys = getSortedFilteredEmployeeKeys();
    const activeMap = getActiveEmpMap();
    const countLabel = document.getElementById('empCountLabel');
    if (countLabel) countLabel.textContent = keys.length;

    tbody.innerHTML = '';
    if (keys.length === 0) {
      tbody.innerHTML = '<tr><td colspan="5" style="text-align:center; color:#94a3b8; padding:15px;">' + escapeHtml(UI_T.no_emp) + '</td></tr>';
      return;
    }

    keys.forEach(function(id) {
      const rec = employees[id];
      const tr = document.createElement('tr');

      const tdId = document.createElement('td');
      tdId.innerHTML = '<strong>' + escapeHtml(id) + '</strong>';

      const tdName = document.createElement('td');
      tdName.textContent = rec.imie_nazwisko || '';

      const tdPos = document.createElement('td');
      tdPos.innerHTML = rec.stanowisko ? escapeHtml(rec.stanowisko) : '<span style="color:#94a3b8; font-style:italic;">-</span>';

      const tdStatus = document.createElement('td');
      if (activeMap[id]) {
        tdStatus.innerHTML = '<span style="background:#d1fae5; color:#047857; padding:2px 8px; border-radius:12px; font-size:0.75rem; font-weight:bold;">' + escapeHtml(UI_T.linia_prefix) + ' ' + activeMap[id] + '</span>';
      } else {
        tdStatus.innerHTML = '<span style="color:#64748b; font-size:0.78rem;">' + escapeHtml(UI_T.st_idle) + '</span>';
      }

      const tdActions = document.createElement('td');
      tdActions.style.textAlign = 'right';

      const btnQr = document.createElement('button');
      btnQr.type = 'button';
      btnQr.textContent = 'QR';
      btnQr.style.cssText = 'background:#0284c7; color:white; border:none; padding:4px 8px; border-radius:4px; cursor:pointer; margin-right:4px; font-size:0.75rem;';
      btnQr.onclick = function() { generateQR(id, rec.imie_nazwisko); };

      const btnEdit = document.createElement('button');
      btnEdit.type = 'button';
      btnEdit.textContent = '✏️';
      btnEdit.style.cssText = 'background:#d97706; color:white; border:none; padding:4px 8px; border-radius:4px; cursor:pointer; margin-right:4px; font-size:0.75rem;';
      btnEdit.onclick = function() { editEmployee(id); };

      const btnDel = document.createElement('button');
      btnDel.type = 'button';
      btnDel.textContent = '🗑️';
      btnDel.style.cssText = 'background:#ef4444; color:white; border:none; padding:4px 8px; border-radius:4px; cursor:pointer; font-size:0.75rem;';
      btnDel.onclick = function() { deleteEmployee(id); };

      tdActions.appendChild(btnQr);
      tdActions.appendChild(btnEdit);
      tdActions.appendChild(btnDel);

      tr.appendChild(tdId);
      tr.appendChild(tdName);
      tr.appendChild(tdPos);
      tr.appendChild(tdStatus);
      tr.appendChild(tdActions);
      tbody.appendChild(tr);
    });
  }

  window.addEventListener('DOMContentLoaded', function() {
    if (document.getElementById('linesContainer')) {
      renderLinesSkeleton();
      applySnapshotToUI(snapshotData);
      setInterval(tickLiveTimers, 1000);
      setInterval(refreshFromServer, 4000);
    }
  });
</script>
</body>
</html>
"""

KONCOWKI_TEMPLATE = """
<!DOCTYPE html>
<html lang="{{ lang }}">
<head>
    <meta charset="UTF-8">
    <title>{{ t.tytul }}</title>
    <style>
        body { font-family: Arial, sans-serif; background: #f0f2f5; margin: 0; padding: 20px; }
        .container { max-width: 1280px; background: white; padding: 25px; border-radius: 10px; box-shadow: 0 4px 10px rgba(0,0,0,0.1); margin: auto; }
        h2, h3 { color: #333; text-align: center; }
        .header-bar { display: flex; justify-content: space-between; align-items: center; background: #e9ecef; padding: 10px 15px; border-radius: 6px; margin-bottom: 20px; flex-wrap: wrap; gap: 10px; }
        .lang-box { display: inline-flex; gap: 4px; background: white; padding: 3px 6px; border-radius: 6px; border: 1px solid #ccc; }
        .lang-btn { padding: 4px 8px; border-radius: 4px; font-size: 12px; font-weight: bold; text-decoration: none; color: #333; }
        .lang-btn.active { background: #007bff; color: white; }
        .tabs { display: flex; gap: 5px; margin-bottom: 20px; border-bottom: 2px solid #ddd; padding-bottom: 10px; flex-wrap: wrap; }
        .tabs a { padding: 10px 18px; background: #e2e6ea; color: #333; text-decoration: none; border-radius: 5px; font-weight: bold; font-size: 14px; }
        .tabs a.active { background: #007bff; color: white; }
        .tabs a.plan-tab { background: #17a2b8; color: white; }
        .tabs a.plan-tab.active { background: #117a8b; color: white; }
        .tabs a.progress-tab { background: #28a745; color: white; }
        .tabs a.progress-tab.active { background: #1e7e34; color: white; }
        .tabs a.wydajnosc-tab { background: #6f42c1; color: white; }
        .tabs a.wydajnosc-tab.active { background: #5a32a3; color: white; }
        .tabs a.raporty-tab { background: #fd7e14; color: white; }
        .tabs a.raporty-tab.active { background: #e8590c; color: white; }
        .tabs a.db-tab { background: #ffc107; color: #333; }
        .tabs a.db-tab.active { background: #d39e00; color: white; }
        .tabs a.mag-tab { background: #0d9488; color: white; }
        .tabs a.mag-tab.active { background: #0f766e; color: white; }
        .tabs a.luz-tab { background: #2563eb; color: white; }
        .tabs a.luz-tab.active { background: #1d4ed8; color: white; }
        .tabs a.admin-tab { background: #dc3545; color: white; }
        .tabs a.admin-tab.active { background: #bd2130; color: white; }
        label { font-weight: bold; display: block; margin-top: 10px; color: #444; font-size: 13px; }
        input, select, textarea { width: 100%; padding: 8px; margin-top: 4px; border: 1px solid #ccc; border-radius: 5px; box-sizing: border-box; font-size: 14px; }
        .row { display: flex; gap: 15px; flex-wrap: wrap; }
        .row > div { flex: 1; min-width: 180px; }
        button { background: #28a745; color: white; border: none; padding: 12px; margin-top: 15px; cursor: pointer; width: 100%; font-size: 15px; border-radius: 5px; font-weight: bold; }
        button:hover { background: #218838; }
        table { width: 100%; border-collapse: collapse; margin-top: 15px; font-size: 13px; }
        th, td { border: 1px solid #ddd; padding: 8px; text-align: left; }
        th { background-color: #f8f9fa; }
        .summary-box { background: #e9ecef; padding: 12px; border-radius: 5px; margin-top: 20px; font-weight: bold; text-align: center; font-size: 16px; }
        .plan-info-box { background: #e8f4fd; border: 1px solid #b8daff; padding: 10px 15px; border-radius: 6px; margin-top: 8px; font-size: 13px; color: #004085; display: none; }
        .line-plan-banner { background: #f0f9ff; border: 2px solid #0284c7; border-radius: 8px; padding: 12px 15px; margin-bottom: 15px; font-size: 13px; color: #0f172a; }
        .pack-ok-pill { background: #dcfce7; color: #15803d; padding: 2px 8px; border-radius: 5px; font-weight: bold; font-size: 12px; }
        .pack-need-pill { background: #fee2e2; color: #b91c1c; padding: 2px 8px; border-radius: 5px; font-weight: bold; font-size: 12px; }
        .plan-section { background: #e2f0d9; padding: 20px; border-radius: 8px; border: 1px solid #c8e1b9; }
        .progress-section { background: #f8f9fa; padding: 20px; border-radius: 8px; border: 1px solid #ddd; }
        .wydajnosc-section { background: #f3eef8; padding: 20px; border-radius: 8px; border: 1px solid #dcd0e8; }
        .raporty-section { background: #fff4e6; padding: 20px; border-radius: 8px; border: 1px solid #ffd8a8; }
        .db-section { background: #fff3cd; padding: 20px; border-radius: 8px; border: 1px solid #ffeeba; }
        .mag-section { background: #ccfbf1; padding: 20px; border-radius: 8px; border: 1px solid #99f6e4; }
        .luz-section { background: #dbeafe; padding: 20px; border-radius: 8px; border: 1px solid #93c5fd; }
        .admin-section { background: #f8d7da; padding: 20px; border-radius: 8px; border: 1px solid #f5c6cb; }
        .error-banner { background: #f8d7da; color: #721c24; padding: 12px; border-radius: 6px; margin-bottom: 15px; border: 1px solid #f5c6cb; font-weight: bold; text-align: center; }
        .progress-table { width: 100%; border-collapse: collapse; margin-top: 15px; background: white; font-size: 13px; }
        .progress-table th, .progress-table td { border: 1px solid #cbd5e1; padding: 8px 10px; text-align: left; }
        .progress-table th { background-color: #f1f5f9; cursor: pointer; user-select: none; }
        .progress-table th:hover { background-color: #e2e8f0; }
        .filter-input { width: 100%; padding: 5px 6px; margin-top: 5px; font-size: 12px; border: 1px solid #94a3b8; border-radius: 4px; box-sizing: border-box; font-weight: normal; cursor: text; }
        .wyd-layout { display: flex; gap: 20px; align-items: flex-start; flex-wrap: wrap; }
        .wyd-table-col { flex: 3; min-width: 550px; }
        .wyd-side-summary { flex: 1; min-width: 240px; background: white; border: 2px solid #6f42c1; border-radius: 8px; padding: 16px; box-shadow: 0 2px 6px rgba(0,0,0,0.05); }
        .wyd-stat-row { margin-bottom: 12px; padding-bottom: 10px; border-bottom: 1px solid #eee; }
        .wyd-stat-row:last-child { border-bottom: none; margin-bottom: 0; padding-bottom: 0; }
        .plan-subdetails { font-size: 11.5px; color: #475569; margin-top: 2px; }
        tr.plan-row-done td { background-color: #dcfce7 !important; color: #15803d !important; }
        tr.plan-row-done .plan-subdetails { color: #166534 !important; }
        @media print {
            .header-bar, .tabs, form, button, .filter-input { display: none !important; }
            body { background: white; padding: 0; }
            .container { box-shadow: none; max-width: 100%; padding: 0; }
        }
    </style>
    <script>
        const UI_KT = {{ t | tojson }};
        const baza = {{ produkty_json | safe }};
        const calyPlan = {{ plan_json | safe }};
        const zrealizowanoDzien = {{ zrealizowane_json | safe }};
        const partieOpakowan = {{ partie_opakowan_json | safe }};
        const aktualnaLinia = "{{ linia }}";
        const draftKey = "paleta_draft_linia_" + aktualnaLinia;

        let audioCtx = null;
        let bellInterval = null;
        let soundEnabled = false;

        function wlaczDzwiek() {
            if (!audioCtx) {
                const Ctx = window.AudioContext || window.webkitAudioContext;
                if (Ctx) audioCtx = new Ctx();
            }
            if (audioCtx && audioCtx.state === 'suspended') {
                audioCtx.resume();
            }
            soundEnabled = true;
            const stBtn = document.getElementById('soundStatusBtn');
            if (stBtn) stBtn.innerText = '🔔 Dźwięk aktywny';
            sprawdzDzwonekWezwan();
        }

        function zagrajPojedynczyDzwonek() {
            if (!soundEnabled || !audioCtx || audioCtx.state !== 'running') return;
            const osc = audioCtx.createOscillator();
            const gain = audioCtx.createGain();
            osc.type = 'sine';
            osc.frequency.setValueAtTime(880, audioCtx.currentTime);
            gain.gain.setValueAtTime(0.15, audioCtx.currentTime);
            gain.gain.exponentialRampToValueAtTime(0.001, audioCtx.currentTime + 0.35);
            osc.connect(gain);
            gain.connect(audioCtx.destination);
            osc.start();
            osc.stop(audioCtx.currentTime + 0.36);
        }

        function sprawdzDzwonekWezwan() {
            const hasUnacked = Boolean(document.getElementById('unackedCallsContainer')?.dataset.hasUnacked === '1');
            if (hasUnacked && !bellInterval) {
                zagrajPojedynczyDzwonek();
                bellInterval = setInterval(zagrajPojedynczyDzwonek, 2500);
            } else if (!hasUnacked && bellInterval) {
                clearInterval(bellInterval);
                bellInterval = null;
            }
        }

        function wypelnijFormularzUzytkownika(username, pelnaNazwa, rola, dostepList) {
            const form = document.getElementById('koncUsrForm');
            if (!form) return;
            form.querySelector('input[name="username"]').value = username || '';
            const pw = form.querySelector('input[name="password"]');
            pw.value = '';
            pw.required = false;
            form.querySelector('input[name="pelna_nazwa"]').value = pelnaNazwa || '';
            form.querySelector('select[name="rola"]').value = rola || 'operator';
            form.querySelectorAll('input[type="checkbox"][name="dostep"]').forEach(function(cb) {
                cb.checked = Array.isArray(dostepList) && dostepList.includes(cb.value);
            });
            form.scrollIntoView({ behavior: 'smooth' });
        }

        function filtrMagKolumny() {
            const fTyp = (document.getElementById('fMagTyp')?.value || '').toLowerCase();
            const fInd = (document.getElementById('fMagInd')?.value || '').toLowerCase();
            const fZap = (document.getElementById('fMagZap')?.value || '').toLowerCase();
            const fArt = (document.getElementById('fMagArt')?.value || '').toLowerCase();
            const fPar = (document.getElementById('fMagPar')?.value || '').toLowerCase();
            const fSt  = (document.getElementById('fMagSt')?.value  || '').toLowerCase();
            const rows = document.getElementById('magTableBody')?.getElementsByTagName('tr') || [];
            for (let i = 0; i < rows.length; i++) {
                const r = rows[i];
                const ok =
                    (r.getAttribute('data-typ') || '').toLowerCase().includes(fTyp) &&
                    (r.getAttribute('data-ind') || '').toLowerCase().includes(fInd) &&
                    (r.getAttribute('data-zap') || '').toLowerCase().includes(fZap) &&
                    (r.getAttribute('data-art') || '').toLowerCase().includes(fArt) &&
                    (r.getAttribute('data-par') || '').toLowerCase().includes(fPar) &&
                    (r.getAttribute('data-st')  || '').toLowerCase().includes(fSt);
                r.style.display = ok ? '' : 'none';
            }
        }

        function filtrLuzKolumny() {
            const fInd = (document.getElementById('fLuzInd')?.value || '').toLowerCase();
            const fNaz = (document.getElementById('fLuzNaz')?.value || '').toLowerCase();
            const fReg = (document.getElementById('fLuzReg')?.value || '').toLowerCase();
            const fArt = (document.getElementById('fLuzArt')?.value || '').toLowerCase();
            const fPln = (document.getElementById('fLuzPln')?.value || '').toLowerCase();
            const fStn = (document.getElementById('fLuzStn')?.value || '').toLowerCase();
            const fPar = (document.getElementById('fLuzPar')?.value || '').toLowerCase();
            const rows = document.getElementById('luzTableBody')?.getElementsByTagName('tr') || [];
            for (let i = 0; i < rows.length; i++) {
                const r = rows[i];
                const ok =
                    (r.getAttribute('data-ind') || '').toLowerCase().includes(fInd) &&
                    (r.getAttribute('data-naz') || '').toLowerCase().includes(fNaz) &&
                    (r.getAttribute('data-reg') || '').toLowerCase().includes(fReg) &&
                    (r.getAttribute('data-art') || '').toLowerCase().includes(fArt) &&
                    (r.getAttribute('data-pln') || '').toLowerCase().includes(fPln) &&
                    (r.getAttribute('data-stn') || '').toLowerCase().includes(fStn) &&
                    (r.getAttribute('data-par') || '').toLowerCase().includes(fPar);
                r.style.display = ok ? '' : 'none';
            }
        }

        function pokazInfoWybranegoLuzu() {
            const sel = document.getElementById('luzIndeksSelect');
            const box = document.getElementById('luzWybranyInfo');
            if (!sel || !box) return;
            const opt = sel.options[sel.selectedIndex];
            if (!sel.value || !opt) {
                box.style.display = 'none';
                box.innerHTML = '';
                return;
            }
            const klient = opt.getAttribute('data-klient') || '-';
            const stan = opt.getAttribute('data-stan') || '0';
            box.style.display = 'block';
            box.innerHTML = '<b>Wybrany luz:</b> ' + sel.value + ' | <b>Klient:</b> ' + klient + ' | <b>Stan na magazynie:</b> ' + stan + ' szt.';
        }

        function wybierzLuzDoDodania(indeks, nazwa) {
            const sel = document.getElementById('luzIndeksSelect');
            if (sel) {
                sel.value = indeks;
                pokazInfoWybranegoLuzu();
            }
            const ilInp = document.getElementById('luzIloscInput');
            if (ilInp) ilInp.focus();
        }

        function zapiszSzkic() {
            if (!['1', '2', '3', '4'].includes(aktualnaLinia)) return;
            const draft = {
                kod: document.getElementById('kodSelect')?.value || "",
                ilosc: document.querySelector('input[name="ilosc"]')?.value || "",
                data_przyd: document.querySelector('input[name="data_przyd"]')?.value || "",
                etykieta_gora: document.querySelector('input[name="etykieta_gora"]')?.value || "",
                etykieta_dol: document.querySelector('input[name="etykieta_dol"]')?.value || "",
                czas_start: document.getElementById('czasStart')?.value || "",
                czas_koniec: document.getElementById('czasKoniec')?.value || ""
            };
            localStorage.setItem(draftKey, JSON.stringify(draft));
        }

        function wczytajSzkic() {
            if (!['1', '2', '3', '4'].includes(aktualnaLinia)) return;
            const raw = localStorage.getItem(draftKey);
            if (!raw) return;
            try {
                const draft = JSON.parse(raw);
                if (draft.kod && document.getElementById('kodSelect')) document.getElementById('kodSelect').value = draft.kod;
                if (draft.ilosc && document.querySelector('input[name="ilosc"]')) document.querySelector('input[name="ilosc"]').value = draft.ilosc;
                if (draft.data_przyd && document.querySelector('input[name="data_przyd"]')) document.querySelector('input[name="data_przyd"]').value = draft.data_przyd;
                if (draft.etykieta_gora && document.querySelector('input[name="etykieta_gora"]')) document.querySelector('input[name="etykieta_gora"]').value = draft.etykieta_gora;
                if (draft.etykieta_dol && document.querySelector('input[name="etykieta_dol"]')) document.querySelector('input[name="etykieta_dol"]').value = draft.etykieta_dol;
                if (draft.czas_start && document.getElementById('czasStart')) document.getElementById('czasStart').value = draft.czas_start;
                if (draft.czas_koniec && document.getElementById('czasKoniec')) document.getElementById('czasKoniec').value = draft.czas_koniec;
                aktualizujDane(false);
            } catch (e) {}
        }

        function wyczyscSzkicPoDodaniu() {
            localStorage.removeItem(draftKey);
        }

        function _pobierzPartieDlaArtykulu(prod) {
            const zG = prod.partia_gora_zrodlo || 'oety_1';
            const zD = prod.partia_dol_zrodlo || 'oety_2';
            const idxG = (prod[zG] || '').trim();
            const idxD = (prod[zD] || '').trim();
            const rawG = idxG ? (partieOpakowan[idxG] || '').trim() : '';
            const rawD = idxD ? (partieOpakowan[idxD] || '').trim() : '';
            return {
                idxG: idxG,
                idxD: idxD,
                partiaG: idxG ? (rawG || '-') : '',
                partiaD: idxD ? (rawD || '-') : '',
                uzupelnioneG: Boolean(idxG && rawG),
                uzupelnioneD: Boolean(idxD && rawD)
            };
        }

        function aktualizujDane(overwriteLabels = true) {
            const kod = document.getElementById('kodSelect')?.value;
            const nazwaInput = document.getElementById('nazwaInput');
            const odbiorcaInput = document.getElementById('odbiorcaInput');
            const infoBox = document.getElementById('planInfoBox');
            if (!nazwaInput || !odbiorcaInput || !infoBox) return;

            const dataProd = document.getElementById('dataProdInput')?.value || "{{ dzis }}";
            if (kod && baza[kod]) {
                const prod = baza[kod];
                nazwaInput.value = prod.nazwa;
                odbiorcaInput.value = prod.odbiorca;

                const par = _pobierzPartieDlaArtykulu(prod);
                const eg = document.querySelector('input[name="etykieta_gora"]');
                const ed = document.querySelector('input[name="etykieta_dol"]');
                if (eg && (overwriteLabels || !eg.value)) {
                    eg.value = par.partiaG || '';
                }
                if (ed && (overwriteLabels || !ed.value)) {
                    ed.value = par.partiaD || '';
                }

                let planHtml = '';
                const planNaDzien = calyPlan[dataProd] || {};
                if (planNaDzien[kod] !== undefined) {
                    const planKwota = planNaDzien[kod];
                    const wykonaneKwota = (zrealizowanoDzien[dataProd] && zrealizowanoDzien[dataProd][kod]) ? zrealizowanoDzien[dataProd][kod] : 0;
                    const pozostalo = Math.max(planKwota - wykonaneKwota, 0);
                    planHtml = '📋 <b>' + UI_KT.plan_lbl + ' (' + dataProd + '):</b> ' + planKwota + ' | ✅ <b>' + UI_KT.wykonano + '</b> ' + wykonaneKwota + ' | ⚠️ <b>' + UI_KT.pozostalo + '</b> <b>' + pozostalo + '</b>';
                } else {
                    planHtml = 'ℹ️ ' + UI_KT.brak_planu_dzis + ' (<b>' + dataProd + '</b>)';
                }

                const extraParts = [];
                if (prod.indeks_luzu) extraParts.push('<b>Luz:</b> ' + prod.indeks_luzu);
                if (prod.indeks_wg) extraParts.push('<b>WG:</b> ' + prod.indeks_wg + (prod.nazwa_wg ? ' (' + prod.nazwa_wg + ')' : ''));
                if (prod.mhd_max) extraParts.push('<b>MHD MAX:</b> ' + prod.mhd_max + ' dni');
                if (prod.oety_1 || prod.oety_2) extraParts.push('<b>OETY:</b> ' + [prod.oety_1, prod.oety_2].filter(Boolean).join(' / '));
                if (prod.okub || prod.oban_okan) extraParts.push('<b>OKUB/OBAN:</b> ' + [prod.okub, prod.oban_okan].filter(Boolean).join(' / '));
                if (prod.ofol_1 || prod.ofol_2) extraParts.push('<b>OFOL:</b> ' + [prod.ofol_1, prod.ofol_2].filter(Boolean).join(' / '));
                if (par.idxG || par.idxD) {
                    extraParts.push('<b>Partie z mag.:</b> GÓRA=' + (par.idxG ? (par.partiaG || '-') + ' (' + par.idxG + ')' : '-') + ' | DOLNA=' + (par.idxD ? (par.partiaD || '-') + ' (' + par.idxD + ')' : '-'));
                }

                infoBox.style.display = 'block';
                infoBox.innerHTML = planHtml + (extraParts.length ? '<div style="margin-top:5px; font-size:12px; color:#1e3a8a;">' + extraParts.join(' • ') + '</div>' : '');
            } else {
                nazwaInput.value = "";
                odbiorcaInput.value = "";
                infoBox.style.display = 'none';
            }
            zapiszSzkic();
        }

        function wypelnijFormularzEdycji(kod) {
            const p = baza[kod];
            if (!p) return;
            const form = document.getElementById('artykulForm');
            if (!form) return;
            form.querySelector('input[name="kod"]').value = kod;
            form.querySelector('input[name="nazwa"]').value = p.nazwa || "";
            form.querySelector('input[name="odbiorca"]').value = p.odbiorca || "";
            form.querySelector('input[name="mhd_max"]').value = p.mhd_max || 0;
            form.querySelector('input[name="indeks_luzu"]').value = p.indeks_luzu || "";
            form.querySelector('input[name="indeks_wg"]').value = p.indeks_wg || "";
            form.querySelector('input[name="nazwa_wg"]').value = p.nazwa_wg || "";
            form.querySelector('input[name="oety_1"]').value = p.oety_1 || "";
            form.querySelector('input[name="oety_2"]').value = p.oety_2 || "";
            form.querySelector('input[name="okub"]').value = p.okub || "";
            form.querySelector('input[name="oban_okan"]').value = p.oban_okan || "";
            form.querySelector('input[name="ofol_1"]').value = p.ofol_1 || "";
            form.querySelector('input[name="ofol_2"]').value = p.ofol_2 || "";
            if (form.querySelector('select[name="partia_gora_zrodlo"]')) form.querySelector('select[name="partia_gora_zrodlo"]').value = p.partia_gora_zrodlo || "oety_1";
            if (form.querySelector('select[name="partia_dol_zrodlo"]')) form.querySelector('select[name="partia_dol_zrodlo"]').value = p.partia_dol_zrodlo || "oety_2";
            form.style.border = "2px solid #0284c7";
            form.style.background = "#f0f9ff";
            const badge = document.getElementById('editArtBadge');
            if (badge) { badge.style.display = "inline-block"; badge.innerText = "Edytujesz kod: " + kod; }
            const cancelBtn = document.getElementById('cancelArtEditBtn');
            if (cancelBtn) cancelBtn.style.display = "inline-block";
            form.scrollIntoView({ behavior: "smooth", block: "start" });
        }

        function wyczyscFormularzArtykulu() {
            const form = document.getElementById('artykulForm');
            if (!form) return;
            form.reset();
            form.style.border = "none";
            form.style.background = "white";
            const badge = document.getElementById('editArtBadge');
            if (badge) badge.style.display = "none";
            const cancelBtn = document.getElementById('cancelArtEditBtn');
            if (cancelBtn) cancelBtn.style.display = "none";
        }

        function filtrPlanTabeli() {
            const fKod = (document.getElementById('filterPlanKod')?.value || '').toLowerCase();
            const fNazwa = (document.getElementById('filterPlanNazwa')?.value || '').toLowerCase();
            const fOdbiorca = (document.getElementById('filterPlanOdbiorca')?.value || '').toLowerCase();
            const fLinia = (document.getElementById('filterPlanLinia')?.value || '').toLowerCase();
            const fIlosc = (document.getElementById('filterPlanIlosc')?.value || '').toLowerCase();
            const fWykonano = (document.getElementById('filterPlanWykonano')?.value || '').toLowerCase();
            const fPrzyczyna = (document.getElementById('filterPlanPrzyczyna')?.value || '').toLowerCase();
            const fUwagi = (document.getElementById('filterPlanUwagi')?.value || '').toLowerCase();
            const rows = document.getElementById('planTableBody')?.getElementsByTagName('tr') || [];
            for (let i = 0; i < rows.length; i++) {
                const row = rows[i];
                if (row.classList.contains('plan-edit-row')) continue;
                const match =
                    (row.getAttribute('data-kod') || '').toLowerCase().includes(fKod) &&
                    (row.getAttribute('data-nazwa') || '').toLowerCase().includes(fNazwa) &&
                    (row.getAttribute('data-odbiorca') || '').toLowerCase().includes(fOdbiorca) &&
                    (row.getAttribute('data-lz') || '').toLowerCase().includes(fLinia) &&
                    (row.getAttribute('data-ilosc') || '').toLowerCase().includes(fIlosc) &&
                    (row.getAttribute('data-wykonano') || '').toLowerCase().includes(fWykonano) &&
                    (row.getAttribute('data-przyczyna') || '').toLowerCase().includes(fPrzyczyna) &&
                    (row.getAttribute('data-uwagi') || '').toLowerCase().includes(fUwagi);
                row.style.display = match ? "" : "none";
            }
        }

        let sortPlanDirections = {};
        function sortPlanTable(columnIndex, isNumeric = false) {
            const tbody = document.getElementById("planTableBody");
            if (!tbody) return;
            const rowsArray = Array.from(tbody.querySelectorAll("tr")).filter(r => !r.classList.contains('plan-edit-row') && r.children.length > columnIndex);
            let dir = sortPlanDirections[columnIndex] === 'asc' ? 'desc' : 'asc';
            sortPlanDirections[columnIndex] = dir;
            rowsArray.sort((rowA, rowB) => {
                let cellA = rowA.children[columnIndex].innerText.trim();
                let cellB = rowB.children[columnIndex].innerText.trim();
                if (columnIndex === 0) {
                    const numA = numerKoduDoPorownania(cellA);
                    const numB = numerKoduDoPorownania(cellB);
                    if (numA !== numB) return dir === 'asc' ? numA - numB : numB - numA;
                    return dir === 'asc' ? cellA.localeCompare(cellB) : cellB.localeCompare(cellA);
                }
                if (isNumeric) {
                    cellA = parseFloat(cellA.replace(/[^0-9.-]+/g, "")) || 0;
                    cellB = parseFloat(cellB.replace(/[^0-9.-]+/g, "")) || 0;
                    return dir === 'asc' ? cellA - cellB : cellB - cellA;
                }
                return dir === 'asc' ? cellA.localeCompare(cellB) : cellB.localeCompare(cellA);
            });
            rowsArray.forEach(row => tbody.appendChild(row));
        }

        function filtrKolumnTabeli() {
            const fKod = (document.getElementById('filterKod')?.value || '').toLowerCase();
            const fNazwa = (document.getElementById('filterNazwa')?.value || '').toLowerCase();
            const fOdbiorca = (document.getElementById('filterOdbiorca')?.value || '').toLowerCase();
            const fPlan = (document.getElementById('filterPlan')?.value || '').toLowerCase();
            const fZ1 = (document.getElementById('filterZ1')?.value || '').toLowerCase();
            const fZ2 = (document.getElementById('filterZ2')?.value || '').toLowerCase();
            const fWykonano = (document.getElementById('filterWykonano')?.value || '').toLowerCase();
            const fPozostalo = (document.getElementById('filterPozostalo')?.value || '').toLowerCase();
            const fNadwyzka = (document.getElementById('filterNadwyzka')?.value || '').toLowerCase();
            const fProcent = (document.getElementById('filterProcent')?.value || '').toLowerCase();
            const rows = document.getElementById('progressTableBody')?.getElementsByTagName('tr') || [];
            for (let i = 0; i < rows.length; i++) {
                const match =
                    (rows[i].getAttribute('data-kod') || '').toLowerCase().includes(fKod) &&
                    (rows[i].getAttribute('data-nazwa') || '').toLowerCase().includes(fNazwa) &&
                    (rows[i].getAttribute('data-odbiorca') || '').toLowerCase().includes(fOdbiorca) &&
                    (rows[i].getAttribute('data-plan') || '').toLowerCase().includes(fPlan) &&
                    (rows[i].getAttribute('data-z1') || '').toLowerCase().includes(fZ1) &&
                    (rows[i].getAttribute('data-z2') || '').toLowerCase().includes(fZ2) &&
                    (rows[i].getAttribute('data-wykonano') || '').toLowerCase().includes(fWykonano) &&
                    (rows[i].getAttribute('data-pozostalo') || '').toLowerCase().includes(fPozostalo) &&
                    (rows[i].getAttribute('data-nadwyzka') || '').toLowerCase().includes(fNadwyzka) &&
                    (rows[i].getAttribute('data-procent') || '').toLowerCase().includes(fProcent);
                rows[i].style.display = match ? "" : "none";
            }
        }

        function filtrWydajnosci() {
            const fLinia = (document.getElementById('filterWydLinia')?.value || '').toLowerCase();
            const fZmiana = (document.getElementById('filterWydZmiana')?.value || '').toLowerCase();
            const fSztuki = (document.getElementById('filterWydSztuki')?.value || '').toLowerCase();
            const fCzas = (document.getElementById('filterWydCzas')?.value || '').toLowerCase();
            const fWyd = (document.getElementById('filterWydSztH')?.value || '').toLowerCase();
            const tbody = document.getElementById('wydajnoscTableBody');
            if (!tbody) return;
            const rows = tbody.getElementsByTagName('tr');
            let sumaSztuk = 0, sumaCzas = 0;
            for (let i = 0; i < rows.length; i++) {
                const row = rows[i];
                if (!row.hasAttribute('data-sztuki')) continue;
                const dLinia = (row.getAttribute('data-linia') || '').toLowerCase();
                const dZmiana = (row.getAttribute('data-zmiana') || '').toLowerCase();
                const dSztukiRaw = parseFloat(row.getAttribute('data-sztuki') || '0') || 0;
                const dCzasRaw = parseFloat(row.getAttribute('data-czas') || '0') || 0;
                const dWydRaw = (row.getAttribute('data-wyd') || '').toLowerCase();
                const match = dLinia.includes(fLinia) && dZmiana.includes(fZmiana) && String(dSztukiRaw).includes(fSztuki) && String(dCzasRaw).includes(fCzas) && dWydRaw.includes(fWyd);
                if (match) { row.style.display = ""; sumaSztuk += dSztukiRaw; sumaCzas += dCzasRaw; }
                else { row.style.display = "none"; }
            }
            if (document.getElementById('wydSumaSztuk')) document.getElementById('wydSumaSztuk').innerText = sumaSztuk + " szt.";
            if (document.getElementById('wydSumaCzas')) document.getElementById('wydSumaCzas').innerText = sumaCzas.toFixed(2) + " h";
            if (document.getElementById('wydSrednia')) {
                const avg = sumaCzas > 0 ? (sumaSztuk / sumaCzas).toFixed(1) : "0.0";
                document.getElementById('wydSrednia').innerText = avg + " szt/h";
            }
        }

        function numerKoduDoPorownania(val) {
            const cleaned = String(val || "").replace(/\s+/g, "").trim();
            if (/^\d+$/.test(cleaned)) return parseInt(cleaned, 10);
            const match = cleaned.match(/\d+/);
            return match ? parseInt(match[0], 10) : Number.MAX_SAFE_INTEGER;
        }

        let sortDirections = {};
        function sortTable(columnIndex, isNumeric = false) {
            const tbody = document.getElementById("progressTableBody");
            if (!tbody) return;
            const rowsArray = Array.from(tbody.querySelectorAll("tr")).filter(r => r.children.length > columnIndex);
            let dir = sortDirections[columnIndex] === 'asc' ? 'desc' : 'asc';
            sortDirections[columnIndex] = dir;
            rowsArray.sort((rowA, rowB) => {
                let cellA = rowA.children[columnIndex].innerText.trim();
                let cellB = rowB.children[columnIndex].innerText.trim();
                if (columnIndex === 0) {
                    const numA = numerKoduDoPorownania(cellA);
                    const numB = numerKoduDoPorownania(cellB);
                    if (numA !== numB) return dir === 'asc' ? numA - numB : numB - numA;
                    return dir === 'asc' ? cellA.localeCompare(cellB) : cellB.localeCompare(cellA);
                }
                if (isNumeric) {
                    cellA = parseFloat(cellA.replace(/[^0-9.-]+/g,"")) || 0;
                    cellB = parseFloat(cellB.replace(/[^0-9.-]+/g,"")) || 0;
                    return dir === 'asc' ? cellA - cellB : cellB - cellA;
                }
                return dir === 'asc' ? cellA.localeCompare(cellB) : cellB.localeCompare(cellA);
            });
            rowsArray.forEach(row => tbody.appendChild(row));
        }

        let sortWydDirections = {};
        function sortWydTable(columnIndex, isNumeric = false) {
            const tbody = document.getElementById("wydajnoscTableBody");
            if (!tbody) return;
            const rowsArray = Array.from(tbody.querySelectorAll("tr")).filter(r => r.hasAttribute('data-sztuki'));
            let dir = sortWydDirections[columnIndex] === 'asc' ? 'desc' : 'asc';
            sortWydDirections[columnIndex] = dir;
            rowsArray.sort((rowA, rowB) => {
                let cellA = rowA.children[columnIndex].innerText.trim();
                let cellB = rowB.children[columnIndex].innerText.trim();
                if (isNumeric) {
                    cellA = parseFloat(cellA.replace(/[^0-9.-]+/g,"")) || 0;
                    cellB = parseFloat(cellB.replace(/[^0-9.-]+/g,"")) || 0;
                    return dir === 'asc' ? cellA - cellB : cellB - cellA;
                }
                return dir === 'asc' ? cellA.localeCompare(cellB) : cellB.localeCompare(cellA);
            });
            rowsArray.forEach(row => tbody.appendChild(row));
        }

        window.onload = function() {
            wczytajSzkic();
            filtrWydajnosci();
            sprawdzDzwonekWezwan();
            pokazInfoWybranegoLuzu();
            const dataInput = document.getElementById('dataProdInput');
            if (dataInput) dataInput.addEventListener('change', function() { aktualizujDane(true); });
            ['ilosc', 'data_przyd', 'etykieta_gora', 'etykieta_dol'].forEach(name => {
                const el = document.querySelector('input[name="' + name + '"]');
                if (el) { el.addEventListener('input', zapiszSzkic); el.addEventListener('change', zapiszSzkic); }
            });
        };

        function walidujFormularz(event) {
            const iloscVal = parseInt(document.querySelector('input[name="ilosc"]')?.value || "0", 10);
            if (!iloscVal || iloscVal < 1) { alert(UI_KT.ilosc_szt); event.preventDefault(); return false; }
            const start = document.getElementById('czasStart').value;
            const koniec = document.getElementById('czasKoniec').value;
            if (start && koniec && koniec <= start) { alert(UI_KT.czas_start_lbl + " / " + UI_KT.czas_koniec_lbl); event.preventDefault(); return false; }
            wyczyscSzkicPoDodaniu();
            return true;
        }
    </script>
</head>
<body>
<div class="container">
    <div class="header-bar">
        <div>
            <b>{{ t.mod_koncowki_nazwa.split('(')[0] }}</b> |
            <b>{{ t.zalog_op }}:</b> {{ pelna_nazwa }} ({{ role }}) |
            {% if wypr_zmiana %}
                <b>{{ t.zmiana }}:</b> {{ wypr_zmiana }} |
                <a href="/reset-zmiana" style="color: #dc3545; font-weight: bold; text-decoration: none;">🔄 {{ t.zmien_zm }}</a>
            {% endif %}
        </div>
        <div style="display: flex; gap: 8px; align-items: center; flex-wrap: wrap;">
            <div class="lang-box">
                <a href="/set-lang/pl" class="lang-btn {{ 'active' if lang == 'pl' else '' }}">PL</a>
                <a href="/set-lang/en" class="lang-btn {{ 'active' if lang == 'en' else '' }}">EN</a>
                <a href="/set-lang/uk" class="lang-btn {{ 'active' if lang == 'uk' else '' }}">UK</a>
                <a href="/set-lang/es" class="lang-btn {{ 'active' if lang == 'es' else '' }}">ES</a>
            </div>
            {% if role == 'admin' or can_access_produkcja %}
                <a href="/przelacz-modul/produkcja" style="background: #0284c7; color: white; padding: 6px 12px; border-radius: 4px; text-decoration: none; font-size: 13px; font-weight: bold;">🔀 {{ t.mod_produkcja_nazwa.split('(')[0] }}</a>
            {% endif %}
            {% if role == 'admin' or can_access_kompletacja %}
                <a href="/przelacz-modul/kompletacja" style="background: #6d28d9; color: white; padding: 6px 12px; border-radius: 4px; text-decoration: none; font-size: 13px; font-weight: bold;">🛒 {{ t.mod_kompletacja_nazwa.split('(')[0] }}</a>
            {% endif %}
            <a href="/logout" style="background: #dc3545; color: white; padding: 6px 12px; border-radius: 4px; text-decoration: none; font-size: 13px; font-weight: bold;">{{ t.wyloguj }}</a>
        </div>
    </div>

    {% if not wypr_zmiana %}
        <div style="text-align: center; padding: 40px;">
            <h2>{{ t.wybierz_zm }}</h2>
            <form method="POST" action="/wybierz-zmiane">
                <select name="zmiana" style="max-width: 300px; margin: 0 auto 15px auto;">
                    <option value="1">Zmiana 1 (04:00 / 06:00 – 14:00)</option>
                    <option value="2">Zmiana 2 (14:00 – 22:00 / max 02:00)</option>
                </select>
                <button type="submit" style="max-width: 300px; margin: 0 auto;">{{ t.rozpocznij }}</button>
            </form>
        </div>
    {% else %}
        <h2>🏭 {{ t.tytul }}</h2>

        <div class="tabs">
            {% if '1' in dostep %}<a href="/?linia=1" class="{{ 'active' if linia == '1' else '' }}">{{ t.linia_1 }}</a>{% endif %}
            {% if '2' in dostep %}<a href="/?linia=2" class="{{ 'active' if linia == '2' else '' }}">{{ t.linia_2 }}</a>{% endif %}
            {% if '3' in dostep %}<a href="/?linia=3" class="{{ 'active' if linia == '3' else '' }}">{{ t.linia_3 }}</a>{% endif %}
            {% if '4' in dostep %}<a href="/?linia=4" class="{{ 'active' if linia == '4' else '' }}">{{ t.linia_4 }}</a>{% endif %}
            {% if 'plan' in dostep %}<a href="/?linia=plan" class="plan-tab {{ 'active' if linia == 'plan' else '' }}">{{ t.plan_tab }}</a>{% endif %}
            {% if 'progress' in dostep %}<a href="/?linia=progress" class="progress-tab {{ 'active' if linia == 'progress' else '' }}">{{ t.prog_tab }}</a>{% endif %}
            {% if 'wydajnosc' in dostep %}<a href="/?linia=wydajnosc" class="wydajnosc-tab {{ 'active' if linia == 'wydajnosc' else '' }}">{{ t.wydajnosc_tab }}</a>{% endif %}
            {% if 'raporty' in dostep %}<a href="/?linia=raporty" class="raporty-tab {{ 'active' if linia == 'raporty' else '' }}">📈 {{ t.raporty_tab }}</a>{% endif %}
            {% if 'db_art' in dostep %}<a href="/?linia=db_art" class="db-tab {{ 'active' if linia == 'db_art' else '' }}">{{ t.db_art_tab }}</a>{% endif %}
            {% if 'magazyn_opak' in dostep %}<a href="/?linia=magazyn_opak" class="mag-tab {{ 'active' if linia == 'magazyn_opak' else '' }}">📦 {{ t.magazyn_tab }}</a>{% endif %}
            {% if 'magazyn_luz' in dostep %}<a href="/?linia=magazyn_luz" class="luz-tab {{ 'active' if linia == 'magazyn_luz' else '' }}">🥗 {{ t.magazyn_luz_tab }}</a>{% endif %}
            {% if 'admin' in dostep %}<a href="/?linia=admin" class="admin-tab {{ 'active' if linia == 'admin' else '' }}">{{ t.admin_tab }}</a>{% endif %}
        </div>

        {% if error_msg %}<div class="error-banner">⚠️ {{ error_msg }}</div>{% endif %}

        {% if linia == 'plan' and 'plan' in dostep %}
            <div class="plan-section">
                <h3 style="margin-top: 0; color: #385723;">📋 {{ t.wklej_plan }}</h3>
                <form action="/zapisz-plan" method="POST" style="margin-bottom: 20px;">
                    <div class="row">
                        <div><label><b>{{ t.wybierz_dzien_plan }}</b></label><input type="date" name="data_planu" value="{{ wybrana_data_planu or dzis }}" required></div>
                        <div><label><b>{{ t.th_linia }} (opcjonalnie):</b></label><select name="linia_planu"><option value="">-- Wszystkie / nieokreślona --</option><option value="1">{{ t.linia_1 }}</option><option value="2">{{ t.linia_2 }}</option><option value="3">{{ t.linia_3 }}</option><option value="4">{{ t.linia_4 }}</option></select></div>
                        <div><label><b>{{ t.th_zmiana }} (opcjonalnie):</b></label><select name="zmiana_planu"><option value="">-- Dowolna --</option><option value="1">{{ t.th_zmiana }} 1</option><option value="2">{{ t.th_zmiana }} 2</option></select></div>
                        <div><label><b>Uwagi (opcjonalnie):</b></label><input type="text" name="uwagi_planu" placeholder="np. priorytet / partia..."></div>
                    </div>
                    <p style="font-size: 13px; color: #444; margin-top: 12px;">{{ t.instrukcja_plan }}</p>
                    <textarea name="surowy_plan" rows="8" placeholder="Wklej skopiowane kolumny z Excela (Kod [Tab] Ilość)..." style="font-family: monospace; font-size: 13px;"></textarea>
                    <button type="submit" style="background: #385723;">{{ t.zapisz_plan_btn }}</button>
                </form>

                <h4 style="border-top: 1px solid #c8e1b9; padding-top: 15px;">{{ t.podglad_planu }}</h4>
                <form method="GET" action="/" style="margin-bottom: 15px; display: flex; gap: 10px; align-items: flex-end; flex-wrap: wrap;">
                    <input type="hidden" name="linia" value="plan">
                    <div style="flex: 1; min-width: 200px; max-width: 260px;">
                        <label><b>{{ t.wybierz_dzien_plan }}</b></label>
                        <select name="wybrana_data_planu" onchange="this.form.submit()">
                            {% for data_p in dostepne_daty_planu %}<option value="{{ data_p }}" {{ 'selected' if data_p == wybrana_data_planu else '' }}>📅 {{ data_p }}</option>{% endfor %}
                        </select>
                    </div>
                    <div style="flex: 1; min-width: 170px; max-width: 220px;">
                        <label><b>Filtruj linię:</b></label>
                        <select name="filtr_linia_plan" onchange="this.form.submit()">
                            <option value="" {{ 'selected' if not filtr_linia_plan else '' }}>Wszystkie</option>
                            <option value="1" {{ 'selected' if filtr_linia_plan == '1' else '' }}>{{ t.linia_1 }}</option>
                            <option value="2" {{ 'selected' if filtr_linia_plan == '2' else '' }}>{{ t.linia_2 }}</option>
                            <option value="3" {{ 'selected' if filtr_linia_plan == '3' else '' }}>{{ t.linia_3 }}</option>
                            <option value="4" {{ 'selected' if filtr_linia_plan == '4' else '' }}>{{ t.linia_4 }}</option>
                        </select>
                    </div>
                </form>

                {% if wybrana_data_planu and wybrana_data_planu in plan_produkcyjny %}
                    {% set edytuj_kod = request.args.get('edytuj_kod', '') %}
                    <div style="background: white; padding: 15px; border-radius: 6px; margin-bottom: 10px; border: 1px solid #c8e1b9;">
                        <div style="margin-bottom: 8px;"><b>📅 {{ wybrana_data_planu }}</b> ({{ plan_wybrany_podglad|length }} pozycji)</div>
                        <div style="max-height: 520px; overflow-y: auto; border: 1px solid #cbd5e1; border-radius: 6px;">
                            <table class="progress-table" id="planTable" style="margin-top: 0;">
                                <thead>
                                    <tr>
                                        <th onclick="sortPlanTable(0, false)">{{ t.kol_kod }} ↕️<input type="text" id="filterPlanKod" class="filter-input" onkeyup="filtrPlanTabeli()" onclick="event.stopPropagation()" placeholder="..."></th>
                                        <th onclick="sortPlanTable(1, false)">{{ t.kol_nazwa }} ↕️<input type="text" id="filterPlanNazwa" class="filter-input" onkeyup="filtrPlanTabeli()" onclick="event.stopPropagation()" placeholder="..."></th>
                                        <th onclick="sortPlanTable(2, false)">{{ t.kol_odbiorca }} ↕️<input type="text" id="filterPlanOdbiorca" class="filter-input" onkeyup="filtrPlanTabeli()" onclick="event.stopPropagation()" placeholder="..."></th>
                                        <th onclick="sortPlanTable(3, false)">{{ t.th_linia }} / {{ t.th_zmiana }} ↕️<input type="text" id="filterPlanLinia" class="filter-input" onkeyup="filtrPlanTabeli()" onclick="event.stopPropagation()" placeholder="..."></th>
                                        <th style="width: 105px;" onclick="sortPlanTable(4, true)">{{ t.plan_lbl }} ↕️<input type="text" id="filterPlanIlosc" class="filter-input" onkeyup="filtrPlanTabeli()" onclick="event.stopPropagation()" placeholder="..."></th>
                                        <th style="width: 145px;" onclick="sortPlanTable(5, true)">{{ t.wykonano.replace(':', '') }} ↕️<input type="text" id="filterPlanWykonano" class="filter-input" onkeyup="filtrPlanTabeli()" onclick="event.stopPropagation()" placeholder="..."></th>
                                        <th onclick="sortPlanTable(6, false)">Przyczyna braku / nadwyżki ↕️<input type="text" id="filterPlanPrzyczyna" class="filter-input" onkeyup="filtrPlanTabeli()" onclick="event.stopPropagation()" placeholder="..."></th>
                                        <th onclick="sortPlanTable(7, false)">Uwagi ↕️<input type="text" id="filterPlanUwagi" class="filter-input" onkeyup="filtrPlanTabeli()" onclick="event.stopPropagation()" placeholder="..."></th>
                                        <th style="width: 140px;">{{ t.kol_akcja }}</th>
                                    </tr>
                                </thead>
                                <tbody id="planTableBody">
                                    {% for kod, szt in plan_wybrany_podglad.items() %}
                                        {% set p_info = produkty_baza.get(kod, {}) %}
                                        {% set m_info = plan_meta_wybrany.get(kod, {}) %}
                                        {% set lz_txt = ((('L' ~ m_info.get('linia')) if m_info.get('linia') else '') ~ ((' / Z' ~ m_info.get('zmiana')) if m_info.get('zmiana') else '')).lstrip(' /') %}
                                        {% set mhd_data_str = plan_mhd_daty.get(kod, '-') %}
                                        {% set ofol_str = [p_info.get('ofol_1'), p_info.get('ofol_2')] | select | join(' / ') %}
                                        {% set okub_str = [p_info.get('okub'), p_info.get('oban_okan')] | select | join(' / ') %}
                                        {% set oety_str = [p_info.get('oety_1'), p_info.get('oety_2')] | select | join(' / ') %}
                                        {% set wyk_plan = wykonane_dla_wybranej_daty_planu.get(kod, 0) %}
                                        {% set poz_plan = [szt - wyk_plan, 0] | max %}
                                        {% set nad_plan = [wyk_plan - szt, 0] | max %}
                                        {% set proc_plan = (wyk_plan / szt * 100) | round | int if szt > 0 else 0 %}
                                        {% set czy_wykonane = (szt > 0 and wyk_plan >= szt) %}
                                        {% set przyczyna_txt = m_info.get('przyczyna_rozbieznosci', '') %}
                                        <tr class="{{ 'plan-row-done' if czy_wykonane else '' }}" data-kod="{{ kod }}" data-nazwa="{{ p_info.get('nazwa', 'Nieznany') }} {{ p_info.get('indeks_luzu', '') }} {{ p_info.get('indeks_wg', '') }} {{ ofol_str }} {{ okub_str }} {{ oety_str }} {{ mhd_data_str }}" data-odbiorca="{{ p_info.get('odbiorca', '-') }}" data-lz="{{ lz_txt or '-' }}" data-ilosc="{{ szt }}" data-wykonano="{{ wyk_plan }} {{ proc_plan }}%" data-przyczyna="{{ przyczyna_txt or '-' }}" data-uwagi="{{ m_info.get('uwagi', '-') }}">
                                            <td><b>{{ kod }}</b></td>
                                            <td>
                                                <div><b>{{ p_info.get('nazwa', 'Nieznany') }}</b>{% if czy_wykonane %} ✅{% endif %}</div>
                                                <div class="plan-subdetails">
                                                    {% if p_info.get('indeks_luzu') %}Luz: <b>{{ p_info.get('indeks_luzu') }}</b>{% endif %}
                                                    {% if p_info.get('indeks_wg') %} • WG: <b>{{ p_info.get('indeks_wg') }}</b>{% endif %}
                                                    {% if p_info.get('mhd_max') %} • MHD: <b>{{ p_info.get('mhd_max') }}d</b> (<b>{{ mhd_data_str }}</b>){% endif %}
                                                </div>
                                                {% if ofol_str or okub_str or oety_str %}
                                                <div class="plan-subdetails">
                                                    {% if ofol_str %}OFOL: <b>{{ ofol_str }}</b>{% endif %}
                                                    {% if okub_str %} • OKUB/OBAN: <b>{{ okub_str }}</b>{% endif %}
                                                    {% if oety_str %} • OETY: <b>{{ oety_str }}</b>{% endif %}
                                                </div>
                                                {% endif %}
                                            </td>
                                            <td>{{ p_info.get('odbiorca', '-') }}</td>
                                            <td>{{ lz_txt if lz_txt else '-' }}</td>
                                            <td><b>{{ szt }}</b> szt.</td>
                                            <td>
                                                <div><b>{{ wyk_plan }}</b> szt. (<b>{{ proc_plan }}%</b>)</div>
                                                <div class="plan-subdetails">Z1: <b>{{ wykonane_plan_z1.get(kod, 0) }}</b> | Z2: <b>{{ wykonane_plan_z2.get(kod, 0) }}</b></div>
                                                <div class="plan-subdetails">{% if czy_wykonane %}{% if nad_plan > 0 %}+{{ nad_plan }} szt.{% else %}Zrobione{% endif %}{% else %}{{ t.pozostalo }} <b>{{ poz_plan }}</b> szt.{% endif %}</div>
                                            </td>
                                            <td>{{ przyczyna_txt if przyczyna_txt else '-' }}</td>
                                            <td>{{ m_info.get('uwagi') if m_info.get('uwagi') else '-' }}</td>
                                            <td>
                                                <a href="/?linia=plan&wybrana_data_planu={{ wybrana_data_planu }}&edytuj_kod={{ kod }}" style="color: #0284c7; text-decoration: none; font-weight: bold; margin-right: 6px;">{{ t.edytuj }}</a>
                                                <a href="/usun-z-planu?data={{ wybrana_data_planu }}&kod={{ kod }}" style="color: red; text-decoration: none;">{{ t.usun }}</a>
                                            </td>
                                        </tr>
                                        {% if edytuj_kod == kod %}
                                        <tr class="plan-edit-row">
                                            <td colspan="9" style="background: #f8fafc;">
                                                <form method="POST" action="/edytuj-plan" style="display: flex; gap: 8px; align-items: center; flex-wrap: wrap; margin: 0;">
                                                    <input type="hidden" name="data_planu" value="{{ wybrana_data_planu }}">
                                                    <input type="hidden" name="kod" value="{{ kod }}">
                                                    <span style="font-size: 12px; font-weight: bold;">{{ kod }} — {{ t.nowa_ilosc_szt }}</span>
                                                    <input type="number" name="ilosc" min="0" value="{{ szt }}" required style="width: 100px; margin-top: 0; padding: 5px 8px;">
                                                    <select name="linia" style="width: 95px; margin-top: 0; padding: 5px 6px;"><option value="" {{ 'selected' if not m_info.get('linia') else '' }}>Linia -</option><option value="1" {{ 'selected' if m_info.get('linia') == '1' else '' }}>L1</option><option value="2" {{ 'selected' if m_info.get('linia') == '2' else '' }}>L2</option><option value="3" {{ 'selected' if m_info.get('linia') == '3' else '' }}>L3</option><option value="4" {{ 'selected' if m_info.get('linia') == '4' else '' }}>L4</option></select>
                                                    <select name="zmiana" style="width: 95px; margin-top: 0; padding: 5px 6px;"><option value="" {{ 'selected' if not m_info.get('zmiana') else '' }}>Zmiana -</option><option value="1" {{ 'selected' if m_info.get('zmiana') == '1' else '' }}>Z1</option><option value="2" {{ 'selected' if m_info.get('zmiana') == '2' else '' }}>Z2</option></select>
                                                    <input type="text" name="przyczyna_rozbieznosci" value="{{ przyczyna_txt }}" placeholder="Przyczyna braku lub nadwyżki..." style="width: 210px; margin-top: 0; padding: 5px 8px;">
                                                    <input type="text" name="uwagi" value="{{ m_info.get('uwagi', '') }}" placeholder="Uwagi..." style="width: 140px; margin-top: 0; padding: 5px 8px;">
                                                    <button type="submit" style="width: auto; margin-top: 0; padding: 6px 12px; font-size: 12px; background: #0284c7;">{{ t.zapisz_zmiane_btn }}</button>
                                                    <a href="/?linia=plan&wybrana_data_planu={{ wybrana_data_planu }}" style="font-size: 12px; color: #475569; text-decoration: none; padding: 4px 6px;">{{ t.anuluj_btn }}</a>
                                                </form>
                                            </td>
                                        </tr>
                                        {% endif %}
                                    {% endfor %}
                                </tbody>
                            </table>
                        </div>
                    </div>
                {% else %}
                    <p style="color: #666; font-size: 13px;">{{ t.brak_planow }}</p>
                {% endif %}
            </div>
        {% elif linia == 'magazyn_opak' and 'magazyn_opak' in dostep %}
            {% set aktywne_wezwania = [] %}
            {% for lid_s, lp in linie_plan_all.items() %}
                {% if lp.wezwanieOpakowanAktywne %}{% set _ = aktywne_wezwania.append(lp) %}{% endif %}
            {% endfor %}
            <div class="mag-section">
                <h3 style="margin-top: 0; color: #0f766e;">📦 {{ t.magazyn_tab }} — Zapotrzebowanie i Partie Wydane na Produkcję</h3>
                <p style="font-size: 13px; color: #334155;">1 szt. planu = 1 szt. OETY / OKUB / OBAN. Dla OFOL wyświetlamy informację, że jest potrzebny. Wpisany numer partii jest automatycznie podpowiadany na końcówkach linii zgodnie z ustawieniem w Bazie Artykułów.</p>
                <div id="unackedCallsContainer" data-has-unacked="{{ '1' if aktywne_wezwania|length > 0 else '0' }}" style="background:#fff7ed;border:2px solid #ea580c;border-radius:8px;padding:12px;margin-bottom:14px;">
                    <div style="display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;">
                        <b>🔔 Zapotrzebowanie z produkcji ({{ aktywne_wezwania|length }} aktywnych)</b>
                        <button type="button" id="soundStatusBtn" onclick="wlaczDzwiek()" style="width:auto;margin:0;padding:6px 12px;font-size:12px;background:#0f172a;">🔊 Włącz dzwonek w przeglądarce</button>
                    </div>
                    {% for w_item in aktywne_wezwania %}
                    <div style="display:flex;justify-content:space-between;align-items:center;gap:10px;background:white;padding:8px 10px;border-radius:6px;margin-top:8px;border:1px solid #fed7aa;flex-wrap:wrap;">
                        <div><b>Linia {{ w_item.lineId }}</b>{% if w_item.aktualny %} — <b>{{ w_item.aktualny.kod }}</b> ({{ w_item.aktualny.nazwa }}){% endif %}{% if not w_item.opakowaniaOk %} • <span style="color:#b91c1c;font-weight:bold;">Brak zapasu opakowań</span>{% endif %}{% if w_item.uwagaOpakowania %} • <span>Notatka: <b>{{ w_item.uwagaOpakowania }}</b></span>{% endif %}</div>
                        <form method="POST" action="/potwierdz-wezwanie-opakowan/{{ w_item.lineId }}" style="margin:0;"><input type="hidden" name="data_planu" value="{{ wybrana_data_planu }}"><button type="submit" style="width:auto;margin:0;padding:5px 12px;font-size:12px;background:#16a34a;">✅ Odhacz</button></form>
                    </div>
                    {% else %}
                    <div style="font-size:12px;color:#475569;margin-top:6px;">Brak nieodhaczonych zgłoszeń zapotrzebowania z produkcji.</div>
                    {% endfor %}
                </div>
                <form method="GET" action="/" style="max-width: 260px; margin-bottom: 12px;">
                    <input type="hidden" name="linia" value="magazyn_opak">
                    <label><b>{{ t.wybierz_dzien_plan }}</b></label>
                    <select name="wybrana_data_planu" onchange="this.form.submit()">{% for dp in dostepne_daty_planu %}<option value="{{ dp }}" {{ 'selected' if dp == wybrana_data_planu else '' }}>📅 {{ dp }}</option>{% endfor %}</select>
                </form>
                <div style="max-height: 520px; overflow-y: auto; background: white; border-radius: 6px; border: 1px solid #cbd5e1;">
                    <table class="progress-table" style="margin-top: 0;">
                        <thead>
                            <tr>
                                <th>Typ<input type="text" id="fMagTyp" class="filter-input" onkeyup="filtrMagKolumny()" placeholder="..."></th>
                                <th>Indeks opakowania<input type="text" id="fMagInd" class="filter-input" onkeyup="filtrMagKolumny()" placeholder="..."></th>
                                <th>Zapotrzebowanie ({{ wybrana_data_planu }})<input type="text" id="fMagZap" class="filter-input" onkeyup="filtrMagKolumny()" placeholder="..."></th>
                                <th>Artykuły w planie<input type="text" id="fMagArt" class="filter-input" onkeyup="filtrMagKolumny()" placeholder="..."></th>
                                <th>Aktualna partia wydana na produkcję<input type="text" id="fMagPar" class="filter-input" onkeyup="filtrMagKolumny()" placeholder="..."></th>
                                <th>Status<input type="text" id="fMagSt" class="filter-input" onkeyup="filtrMagKolumny()" placeholder="..."></th>
                            </tr>
                        </thead>
                        <tbody id="magTableBody">
                            {% for op in zapotrzebowanie_opakowan %}
                            {% set zap_txt = 'Potrzebne' if op.wymaga_ofoli else ((op.ilosc_wymagana|string ~ ' szt.') if op.ilosc_wymagana > 0 else '-') %}
                            {% set st_txt = '✅' if op.aktualna_partia else '-' %}
                            <tr data-typ="{{ op.typ }}" data-ind="{{ op.indeks }}" data-zap="{{ zap_txt }}" data-art="{{ op.artykuly|join(', ') if op.artykuly else '-' }}" data-par="{{ op.aktualna_partia }}" data-st="{{ st_txt }}">
                                <td><b>{{ op.typ }}</b></td><td><b>{{ op.indeks }}</b></td>
                                <td>{% if op.wymaga_ofoli %}<b>Potrzebne</b>{% elif op.ilosc_wymagana > 0 %}<b>{{ op.ilosc_wymagana }}</b> szt.{% else %}-{% endif %}</td>
                                <td style="font-size: 11.5px;">{{ op.artykuly|join(', ') if op.artykuly else '-' }}</td>
                                <td>
                                    <form method="POST" action="/zapisz-partie-opakowania" style="display: flex; gap: 6px; align-items: center; margin: 0;">
                                        <input type="hidden" name="indeks" value="{{ op.indeks }}"><input type="hidden" name="typ" value="{{ op.typ }}"><input type="hidden" name="data_planu" value="{{ wybrana_data_planu }}">
                                        <input type="text" name="numer_partii" value="{{ op.aktualna_partia }}" placeholder="np. ZZ-95/11/26" style="margin: 0; padding: 5px 8px; width: 170px;">
                                        <button type="submit" style="width: auto; margin: 0; padding: 5px 10px; font-size: 12px; background: #0d9488;">💾 Zapisz</button>
                                    </form>
                                </td>
                                <td>{{ st_txt }}</td>
                            </tr>
                            {% endfor %}
                        </tbody>
                    </table>
                </div>
            </div>
        {% elif linia == 'magazyn_luz' and 'magazyn_luz' in dostep %}
            <div class="luz-section">
                <h3 style="margin-top: 0; color: #1d4ed8;">🥗 {{ t.magazyn_luz_tab }} — Regały WG (R1–R4 / BUFOR), Lista Luzów i Stany</h3>
                <p style="font-size: 13px; color: #334155;">Podgląd zajętości regałów z aktywnych nośników WG oraz stany magazynowe luzów (data przydatności / numer partii).</p>

                <div style="display:grid; grid-template-columns: repeat(auto-fit, minmax(170px, 1fr)); gap:10px; margin-bottom:16px;">
                    {% for rg in (regaly_wg_summary or []) %}
                    <div onclick="filtrujRegalLuz('{{ rg.kod }}')" style="cursor:pointer; background:white; border:2px solid #93c5fd; border-radius:8px; padding:10px 12px;">
                        <div style="display:flex; justify-content:space-between; align-items:center;">
                            <b style="color:#1d4ed8;">{{ rg.kod }}</b>
                            <span style="background:#dbeafe; color:#1e3a8a; padding:2px 7px; border-radius:999px; font-size:11px; font-weight:bold;">{{ rg.nosniki }} nośn.</span>
                        </div>
                        <div style="font-size:11.5px; color:#475569; margin-top:3px;">{{ rg.nazwa }}</div>
                        <div style="font-size:13px; font-weight:bold; color:#0f172a; margin-top:4px;">{{ rg.szt }} szt.</div>
                    </div>
                    {% endfor %}
                </div>

                <form method="POST" action="/dodaj-stan-luzu" style="background: white; padding: 15px; border-radius: 8px; border: 1px solid #93c5fd; margin-bottom: 18px;">
                    <input type="hidden" name="data_planu" value="{{ wybrana_data_planu }}">
                    <div class="row">
                        <div style="flex: 2;">
                            <label>Indeks luzu:</label>
                            <select id="luzIndeksSelect" name="indeks_luzu" onchange="pokazInfoWybranegoLuzu()" required>
                                <option value="">-- Wybierz indeks luzu z bazy --</option>
                                {% for lz in lista_luzow %}<option value="{{ lz.indeks_luzu }}" data-klient="{{ lz.odbiorca }}" data-stan="{{ lz.stan_magazyn }}">{{ lz.indeks_luzu }} — {{ lz.nazwa_luzu }}{% if lz.odbiorca and lz.odbiorca != '-' %} [{{ lz.odbiorca }}]{% endif %}</option>{% endfor %}
                            </select>
                        </div>
                        <div><label>Ilość (szt. / op.):</label><input type="number" id="luzIloscInput" name="ilosc" min="1" placeholder="np. 500" required></div>
                        <div><label>Data przydatności:</label><input type="date" name="data_przyjecia" value="{{ dzis }}" required></div>
                        <div><label>Nr partii luzu:</label><input type="text" name="partia" placeholder="np. L-2026-12-07" required></div>
                        <div><label>Lokalizacja WG (opcj.):</label><input type="text" id="luzLokInput" name="lokalizacja_wg" placeholder="np. WG-R4-001-000-A lub kliknij mapę"></div>
                        <div><label>Uwagi (opcjonalnie):</label><input type="text" name="uwagi" placeholder="np. chłodnia 2 / paleta 1"></div>
                    </div>
                    <div id="luzWybranyInfo" style="display:none;background:#eff6ff;border:1px solid #93c5fd;color:#1e3a8a;padding:8px 12px;border-radius:6px;margin-top:10px;font-size:12.5px;"></div>
                    <button type="submit" style="background: #2563eb; margin-top: 12px;">➕ Zapisz ilość luzu na magazynie</button>
                </form>

                
                <div style="background:white; border:1px solid #93c5fd; border-radius:8px; padding:14px; margin-bottom:18px;">
                    <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px; margin-bottom:10px;">
                        <h4 style="margin:0; color:#1d4ed8;">🗺️ Interaktywna mapa regałów WG (kliknij gniazdo)</h4>
                        <div style="display:flex; gap:6px; flex-wrap:wrap; align-items:center;">
                            <select id="mapRegalSel" onchange="renderujMapeRegalu()" style="width:auto; margin:0; padding:5px 8px; font-weight:bold;">
                                <option value="R1">Regał R1 (9 przęseł)</option>
                                <option value="R2">Regał R2 (6 przęseł)</option>
                                <option value="R3">Regał R3 (7 przęseł)</option>
                                <option value="R4" selected>Regał R4 (8 przęseł)</option>
                            </select>
                            <select id="mapPoziomSel" onchange="renderujMapeRegalu()" style="width:auto; margin:0; padding:5px 8px;">
                                <option value="ALL">Oba poziomy (001 nad 000)</option>
                                <option value="001">Tylko 001 (1. piętro)</option>
                                <option value="000">Tylko 000 (podłoga)</option>
                            </select>
                            <input type="text" id="mapSearchInp" onkeyup="renderujMapeRegalu()" placeholder="Szukaj L / partii / nośnika..." style="width:190px; margin:0; padding:5px 8px;">
                        </div>
                    </div>
                    <div id="wgMapGrid" style="overflow-x:auto; padding-bottom:6px;"></div>
                    <div id="wgSlotPanel" style="display:none; margin-top:12px; background:#eff6ff; border:2px solid #2563eb; border-radius:8px; padding:12px;"></div>
                </div>

                <h4>📋 Zestawienie wszystkich indeksów luzu ({{ lista_luzow|length }})</h4>
                <div style="max-height: 380px; overflow-y: auto; background: white; border-radius: 6px; border: 1px solid #cbd5e1; margin-bottom: 20px;">
                    <table class="progress-table" style="margin-top: 0;">
                        <thead>
                            <tr>
                                <th>Indeks luzu<input type="text" id="fLuzInd" class="filter-input" onkeyup="filtrLuzKolumny()" placeholder="..."></th>
                                <th>Nazwa produktu / luzu<input type="text" id="fLuzNaz" class="filter-input" onkeyup="filtrLuzKolumny()" placeholder="..."></th>
                                <th>Regały WG<input type="text" id="fLuzReg" class="filter-input" onkeyup="filtrLuzKolumny()" placeholder="R1..R4 / BUFOR..."></th>
                                <th>Powiązane artykuły WG<input type="text" id="fLuzArt" class="filter-input" onkeyup="filtrLuzKolumny()" placeholder="..."></th>
                                <th>Plan ({{ wybrana_data_planu }})<input type="text" id="fLuzPln" class="filter-input" onkeyup="filtrLuzKolumny()" placeholder="..."></th>
                                <th>Stan na magazynie<input type="text" id="fLuzStn" class="filter-input" onkeyup="filtrLuzKolumny()" placeholder="..."></th>
                                <th>Aktywne partie<input type="text" id="fLuzPar" class="filter-input" onkeyup="filtrLuzKolumny()" placeholder="..."></th>
                                <th>Akcja</th>
                            </tr>
                        </thead>
                        <tbody id="luzTableBody">
                            {% for lz in lista_luzow %}
                            {% set regs_lz = (nosniki_by_luz or {}).get(lz.indeks_luzu, []) %}
                            <tr data-ind="{{ lz.indeks_luzu }}" data-naz="{{ lz.nazwa_luzu }}" data-reg="{{ regs_lz|join(', ') }}" data-art="{{ lz.artykuly|join(', ') }}" data-pln="{{ lz.plan_szt }}" data-stn="{{ lz.stan_magazyn }}" data-par="{{ lz.partie|join(', ') }}">
                                <td><b>{{ lz.indeks_luzu }}</b></td><td>{{ lz.nazwa_luzu or '-' }}</td>
                                <td style="font-size:11.5px;">{% if regs_lz %}{% for rgc in regs_lz %}<span style="display:inline-block;background:#dbeafe;color:#1e3a8a;padding:1px 6px;border-radius:4px;font-weight:bold;margin:1px;">{{ rgc }}</span>{% endfor %}{% else %}<span style="color:#94a3b8;">-</span>{% endif %}</td>
                                <td style="font-size: 11.5px;">{{ lz.artykuly|join(', ') if lz.artykuly else '-' }}</td>
                                <td>{{ lz.plan_szt }} szt.</td>
                                <td><b style="color: {{ '#15803d' if lz.stan_magazyn > 0 else '#64748b' }};">{{ lz.stan_magazyn }} szt.</b></td>
                                <td style="font-size: 11.5px;">{{ lz.partie|join(', ') if lz.partie else '-' }}</td>
                                <td><button type="button" onclick='wybierzLuzDoDodania({{ lz.indeks_luzu|tojson }}, {{ lz.nazwa_luzu|tojson }})' style="width:auto;margin:0;padding:4px 10px;font-size:12px;background:#2563eb;">+ Dodaj partię</button></td>
                            </tr>
                            {% endfor %}
                        </tbody>
                    </table>
                </div>

                <h4>📦 Szczegółowy wykaz partii luzu na magazynie ({{ stany_luzow_rows|length }})</h4>
                <div style="max-height: 320px; overflow-y: auto; background: white; border-radius: 6px; border: 1px solid #cbd5e1;">
                    <table class="progress-table" style="margin-top: 0;">
                        <thead><tr><th>Indeks luzu</th><th>Nazwa</th><th>Klient</th><th>Lokalizacja / Nośnik</th><th>Ilość</th><th>Data przydatności</th><th>Nr partii</th><th>Uwagi</th><th>Dodał</th><th>Akcja</th></tr></thead>
                        <tbody>
                            {% for st in stany_luzow_rows %}
                            <tr>
                                <td><b>{{ st.indeks_luzu }}</b></td><td>{{ st.nazwa_luzu or '-' }}</td><td>{{ st.odbiorca or '-' }}</td>
                                <td>{% if st.lokalizacja %}<span style="background:#dbeafe;color:#1e3a8a;padding:1px 6px;border-radius:4px;font-weight:bold;font-size:11.5px;">{{ st.lokalizacja }}</span>{% if st.kod_nosnika %}<div style="font-size:10.5px;color:#475569;">{{ st.kod_nosnika }}</div>{% endif %}{% else %}<span style="color:#94a3b8;">-</span>{% endif %}</td>
                                <td><b>{{ st.ilosc }}</b> szt.</td><td>{{ st.data_przyjecia }}</td><td><b>{{ st.partia }}</b></td>
                                <td>{{ st.uwagi or '-' }}</td><td>{{ st.updated_by }}</td>
                                <td>{% if st.id %}<a href="/usun-stan-luzu/{{ st.id }}?wybrana_data_planu={{ wybrana_data_planu }}" style="color: red; text-decoration: none;">{{ t.usun }}</a>{% else %}<span style="color:#64748b;font-size:11px;">Nośnik WG</span>{% endif %}</td>
                            </tr>
                            {% else %}
                            <tr><td colspan="10" style="text-align: center; color: #64748b; padding: 15px;">Brak wprowadzonych partii luzów na magazynie.</td></tr>
                            {% endfor %}
                        </tbody>
                    </table>
                </div>
                <script>
                    const WG_NOSNIKI_MAP = {{ (nosniki_by_slot_json | default('{}')) | safe }};
                    const WG_MAX_PRZ = { R1: 9, R2: 6, R3: 7, R4: 8 };
                    const WG_DATA_PLANU = {{ (wybrana_data_planu | default('')) | tojson }};

                    function filtrujRegalLuz(kod) {
                        const inp = document.getElementById('fLuzReg');
                        if (inp) {
                            inp.value = (inp.value === kod) ? '' : kod;
                            filtrLuzKolumny();
                        }
                        if (['R1','R2','R3','R4'].includes(kod)) {
                            const sel = document.getElementById('mapRegalSel');
                            if (sel) { sel.value = kod; renderujMapeRegalu(); }
                        }
                    }

                    function escapeAttr(val) {
                        return String(val == null ? '' : val)
                            .replace(/&/g, '&amp;')
                            .replace(/"/g, '&quot;')
                            .replace(/'/g, '&#39;')
                            .replace(/</g, '&lt;')
                            .replace(/>/g, '&gt;');
                    }

                    function renderujMapeRegalu() {
                        const rz = document.getElementById('mapRegalSel')?.value || 'R4';
                        const pozF = document.getElementById('mapPoziomSel')?.value || 'ALL';
                        const q = (document.getElementById('mapSearchInp')?.value || '').toLowerCase().trim();
                        const grid = document.getElementById('wgMapGrid');
                        if (!grid) return;

                        const slotMap = (WG_NOSNIKI_MAP && typeof WG_NOSNIKI_MAP === 'object') ? WG_NOSNIKI_MAP : {};
                        const maxP = WG_MAX_PRZ[rz] || 8;
                        const poziomy = (pozF === 'ALL') ? ['001', '000'] : [pozF];
                        let html = '<div style="display:grid; grid-template-columns: repeat(' + maxP + ', minmax(115px, 1fr)); gap:8px;">';
                        for (let p = 1; p <= maxP; p++) {
                            const pStr = String(p).padStart(3, '0');
                            html += '<div style="border:1px solid #cbd5e1; border-radius:6px; padding:6px; background:#f8fafc;">';
                            html += '<div style="font-size:11px; font-weight:bold; text-align:center; color:#334155; margin-bottom:4px;">' + escapeAttr(rz) + '-' + pStr + '</div>';
                            poziomy.forEach(poz => {
                                const miejsca = ((rz === 'R1' || rz === 'R4') && p === 1) ? ['A', 'B'] : ['A', 'B', 'C'];
                                html += '<div style="font-size:10px; color:#64748b; margin-top:3px;">Poz. ' + poz + '</div>';
                                html += '<div style="display:flex; gap:3px; margin-top:2px;">';
                                miejsca.forEach(m => {
                                    const code = 'WG-' + rz + '-' + pStr + '-' + poz + '-' + m;
                                    const items = Array.isArray(slotMap[code]) ? slotMap[code] : [];
                                    const hasMatch = !q || items.some(it =>
                                        (String(it.indeks_luzu || '') + ' ' + String(it.partia || '') + ' ' + String(it.kod_nosnika || '') + ' ' + String(it.nazwa_luzu || '')).toLowerCase().includes(q)
                                    );
                                    const bg = items.length > 0 ? (hasMatch ? '#2563eb' : '#94a3b8') : '#e2e8f0';
                                    const fg = items.length > 0 ? '#ffffff' : '#334155';
                                    const totalQty = items.reduce((a, b) => a + (Number(b.ilosc) || 0), 0);
                                    const label = items.length > 0 ? (m + ' (' + totalQty + ')') : m;
                                    html += '<button type="button" class="wg-slot-btn" data-slot-code="' + escapeAttr(code) + '" title="' + escapeAttr(code) + '" style="flex:1; margin:0; padding:5px 2px; font-size:10px; border:none; border-radius:4px; cursor:pointer; background:' + bg + '; color:' + fg + '; font-weight:bold;">' + escapeAttr(label) + '</button>';
                                });
                                html += '</div>';
                            });
                            html += '</div>';
                        }
                        html += '</div>';
                        grid.innerHTML = html;
                    }

                    function pokazGniazdoWG(code) {
                        const panel = document.getElementById('wgSlotPanel');
                        const lokInp = document.getElementById('luzLokInput');
                        if (lokInp) lokInp.value = code;
                        if (!panel) return;
                        const slotMap = (WG_NOSNIKI_MAP && typeof WG_NOSNIKI_MAP === 'object') ? WG_NOSNIKI_MAP : {};
                        const items = Array.isArray(slotMap[code]) ? slotMap[code] : [];
                        panel.style.display = 'block';
                        panel.innerHTML = '';

                        const title = document.createElement('div');
                        title.style.marginBottom = '6px';
                        if (items.length === 0) {
                            title.innerHTML = '<b>Gniazdo: ' + escapeAttr(code) + '</b> — <span style="color:#15803d; font-weight:bold;">WOLNE</span> (wstawiono do formularza przyjęcia powyżej).';
                            panel.appendChild(title);
                            return;
                        }
                        title.innerHTML = '<b>Gniazdo: ' + escapeAttr(code) + '</b> (' + items.length + ' nośn.)';
                        panel.appendChild(title);

                        items.forEach(it => {
                            const row = document.createElement('div');
                            row.style.cssText = 'background:white; border:1px solid #bfdbfe; border-radius:6px; padding:8px; margin-bottom:6px; display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:8px;';

                            const info = document.createElement('div');
                            info.style.fontSize = '12px';
                            info.innerHTML = '<b>' + escapeAttr(it.indeks_luzu) + '</b> (' + escapeAttr(it.nazwa_luzu || '-') + ') • <b>' + escapeAttr(it.ilosc) + ' szt.</b> • Partia: <b>' + escapeAttr(it.partia || '-') + '</b> • MHD: <b>' + escapeAttr(it.mhd || '-') + '</b> • Nośnik: <b>' + escapeAttr(it.kod_nosnika) + '</b>';

                            const actions = document.createElement('div');
                            actions.style.cssText = 'display:flex; gap:6px; flex-wrap:wrap;';

                            const fMove = document.createElement('form');
                            fMove.method = 'POST';
                            fMove.action = '/magazyn-luz/nosnik-akcja';
                            fMove.style.cssText = 'display:flex; gap:4px; margin:0;';
                            fMove.innerHTML =
                                '<input type="hidden" name="data_planu" value="' + escapeAttr(WG_DATA_PLANU) + '">' +
                                '<input type="hidden" name="nosnik_id" value="' + escapeAttr(it.id) + '">' +
                                '<input type="hidden" name="akcja" value="przenies">' +
                                '<input type="text" name="nowa_lokalizacja" placeholder="Nowa lok. / WG-BUFOR" style="width:155px; margin:0; padding:3px 6px; font-size:11px;" required>' +
                                '<button type="submit" style="width:auto; margin:0; padding:3px 8px; font-size:11px; background:#0284c7;">Przenieś</button>';

                            const fUse = document.createElement('form');
                            fUse.method = 'POST';
                            fUse.action = '/magazyn-luz/nosnik-akcja';
                            fUse.style.margin = '0';
                            fUse.innerHTML =
                                '<input type="hidden" name="data_planu" value="' + escapeAttr(WG_DATA_PLANU) + '">' +
                                '<input type="hidden" name="nosnik_id" value="' + escapeAttr(it.id) + '">' +
                                '<input type="hidden" name="akcja" value="zuzyj">' +
                                '<button type="submit" style="width:auto; margin:0; padding:3px 8px; font-size:11px; background:#dc2626;">Zużyte</button>';
                            fUse.addEventListener('submit', function(ev) {
                                if (!confirm('Oznaczyć nośnik jako zużyty?')) ev.preventDefault();
                            });

                            actions.appendChild(fMove);
                            actions.appendChild(fUse);
                            row.appendChild(info);
                            row.appendChild(actions);
                            panel.appendChild(row);
                        });
                    }

                    window.addEventListener('DOMContentLoaded', () => {
                        const grid = document.getElementById('wgMapGrid');
                        if (grid && !grid.dataset.boundClick) {
                            grid.dataset.boundClick = '1';
                            grid.addEventListener('click', function(ev) {
                                const btn = ev.target.closest('.wg-slot-btn');
                                if (!btn) return;
                                const code = btn.getAttribute('data-slot-code');
                                if (code) pokazGniazdoWG(code);
                            });
                        }
                        renderujMapeRegalu();
                    });
                </script>
            </div>
        {% elif linia == 'progress' and 'progress' in dostep %}
            <div class="progress-section">
                <h3 style="margin-top: 0; color: #333;">📊 {{ t.postep_tytul }}</h3>
                <div style="display: flex; justify-content: space-between; align-items: flex-end; gap: 15px; margin-bottom: 20px; flex-wrap: wrap;">
                    <form method="GET" action="/" style="flex: 1; max-width: 300px; margin: 0;">
                        <input type="hidden" name="linia" value="progress"><label><b>{{ t.wybierz_dzien_prog }}</b></label>
                        <select name="wybrana_data_progress" onchange="this.form.submit()">{% for data_d in dostepne_daty_wpisow_lub_planu %}<option value="{{ data_d }}" {{ 'selected' if data_d == wybrana_data_progress else '' }}>📅 {{ data_d }}</option>{% endfor %}</select>
                    </form>
                    <div><button type="button" onclick="window.print()" style="background: #007bff; width: auto; padding: 10px 18px; margin: 0; font-size: 13px;">🖨️ PDF / Print</button></div>
                </div>
                <div style="background: white; padding: 20px; border-radius: 8px; margin-bottom: 25px; border: 2px solid #28a745; box-shadow: 0 2px 6px rgba(0,0,0,0.05);">
                    <div style="font-size: 16px; font-weight: bold; margin-bottom: 10px; color: #155724; display: flex; justify-content: space-between; flex-wrap: wrap; gap: 8px;">
                        <span>🚀 {{ t.podsumowanie_dnia }} ({{ wybrana_data_progress }})</span>
                        <span>{{ t.realizacja_podstawowa }} <b>{{ procent_podstawowy_prog }}%</b> | {{ t.realizacja_z_nadwyzka }} <b>{{ procent_calkowity_prog }}%</b></span>
                    </div>
                    <div style="margin-bottom: 6px; font-size: 12px; color: #004085; font-weight: bold;">{{ t.realizacja_podstawowa }} {{ suma_wkladu_plan_prog }} / {{ suma_planu_calkowita_prog }} szt. ({{ procent_podstawowy_prog }}%)</div>
                    <div style="background: #e9ecef; border-radius: 8px; height: 22px; overflow: hidden; border: 1px solid #ced4da; margin-bottom: 12px;">
                        <div style="background: {{ '#28a745' if procent_podstawowy_prog >= 100 else '#007bff' }}; width: {{ [procent_podstawowy_prog, 100] | min }}%; height: 100%; display: flex; align-items: center; justify-content: center; color: white; font-weight: bold; font-size: 12px;">{{ procent_podstawowy_prog }}%</div>
                    </div>
                    <div style="margin-bottom: 6px; font-size: 12px; color: #155724; font-weight: bold;">{{ t.realizacja_z_nadwyzka }} {{ suma_wykonana_calkowita_prog }} / {{ suma_planu_calkowita_prog }} szt. ({{ procent_calkowity_prog }}%)</div>
                    <div style="background: #e9ecef; border-radius: 8px; height: 22px; overflow: hidden; border: 1px solid #ced4da; margin-bottom: 12px;">
                        <div style="background: {{ '#16a34a' if procent_calkowity_prog >= 100 else '#17a2b8' }}; width: {{ [procent_calkowity_prog, 100] | min }}%; height: 100%; display: flex; align-items: center; justify-content: center; color: white; font-weight: bold; font-size: 12px;">{{ procent_calkowity_prog }}%</div>
                    </div>
                    <div style="font-size: 14px; color: #333; display: flex; justify-content: space-between; flex-wrap: wrap; gap: 10px;">
                        <span>📋 {{ t.do_zrobienia }} <b>{{ suma_planu_calkowita_prog }} szt.</b></span>
                        <span>✅ {{ t.wykonano }} <b>{{ suma_wykonana_calkowita_prog }} szt.</b></span>
                        <span>⚠️ {{ t.pozostalo }} <b style="color: #dc3545;">{{ pozostalo_calkowite_prog }} szt.</b></span>
                        <span>➕ {{ t.nadwyzka }}: <b style="color: #16a34a;">{{ nadwyzka_calkowita_prog }} szt.</b></span>
                    </div>
                </div>

                <h4 style="margin-top: 20px; color: #333;">{{ t.postep_art }}</h4>
                <div style="max-height: 500px; overflow-y: auto; background: white; border-radius: 6px; border: 1px solid #cbd5e1;">
                    <table class="progress-table" id="progressTable">
                        <thead>
                            <tr>
                                <th onclick="sortTable(0, false)">{{ t.kol_kod }} ↕️<input type="text" id="filterKod" class="filter-input" onkeyup="filtrKolumnTabeli()" onclick="event.stopPropagation()" placeholder="..."></th>
                                <th onclick="sortTable(1, false)">{{ t.kol_nazwa }} ↕️<input type="text" id="filterNazwa" class="filter-input" onkeyup="filtrKolumnTabeli()" onclick="event.stopPropagation()" placeholder="..."></th>
                                <th onclick="sortTable(2, false)">{{ t.kol_odbiorca }} ↕️<input type="text" id="filterOdbiorca" class="filter-input" onkeyup="filtrKolumnTabeli()" onclick="event.stopPropagation()" placeholder="..."></th>
                                <th style="width: 90px;" onclick="sortTable(3, true)">{{ t.plan_lbl }} ↕️<input type="text" id="filterPlan" class="filter-input" onkeyup="filtrKolumnTabeli()" onclick="event.stopPropagation()" placeholder="..."></th>
                                <th style="width: 90px;" onclick="sortTable(4, true)">Zmiana 1 ↕️<input type="text" id="filterZ1" class="filter-input" onkeyup="filtrKolumnTabeli()" onclick="event.stopPropagation()" placeholder="..."></th>
                                <th style="width: 90px;" onclick="sortTable(5, true)">Zmiana 2 ↕️<input type="text" id="filterZ2" class="filter-input" onkeyup="filtrKolumnTabeli()" onclick="event.stopPropagation()" placeholder="..."></th>
                                <th style="width: 90px;" onclick="sortTable(6, true)">{{ t.tabela_ilosc }} ↕️<input type="text" id="filterWykonano" class="filter-input" onkeyup="filtrKolumnTabeli()" onclick="event.stopPropagation()" placeholder="..."></th>
                                <th style="width: 90px;" onclick="sortTable(7, true)">{{ t.pozostalo }} ↕️<input type="text" id="filterPozostalo" class="filter-input" onkeyup="filtrKolumnTabeli()" onclick="event.stopPropagation()" placeholder="..."></th>
                                <th style="width: 90px;" onclick="sortTable(8, true)">{{ t.nadwyzka }} ↕️<input type="text" id="filterNadwyzka" class="filter-input" onkeyup="filtrKolumnTabeli()" onclick="event.stopPropagation()" placeholder="..."></th>
                                <th style="width: 120px;" onclick="sortTable(9, true)">% ↕️<input type="text" id="filterProcent" class="filter-input" onkeyup="filtrKolumnTabeli()" onclick="event.stopPropagation()" placeholder="..."></th>
                            </tr>
                        </thead>
                        <tbody id="progressTableBody">
                            {% for kod, plan_val in plan_wybrany_prog.items() %}
                                {% set wykonane = wykonane_dla_wybranej_daty_prog.get(kod, 0) %}
                                {% set wyk_z1 = wykonane_prog_z1.get(kod, 0) %}
                                {% set wyk_z2 = wykonane_prog_z2.get(kod, 0) %}
                                {% set left_amt = [plan_val - wykonane, 0] | max %}
                                {% set nadwyzka_amt = [wykonane - plan_val, 0] | max %}
                                {% set procent = (wykonane / plan_val * 100) | round | int if plan_val > 0 else 0 %}
                                {% set prod_info = produkty_baza.get(kod, {}) %}
                                <tr data-kod="{{ kod }}" data-nazwa="{{ prod_info.get('nazwa', 'Nieznany') }}" data-odbiorca="{{ prod_info.get('odbiorca', '-') }}" data-plan="{{ plan_val }}" data-z1="{{ wyk_z1 }}" data-z2="{{ wyk_z2 }}" data-wykonano="{{ wykonane }}" data-pozostalo="{{ left_amt }}" data-nadwyzka="{{ nadwyzka_amt }}" data-procent="{{ procent }}%">
                                    <td><b>{{ kod }}</b></td><td>{{ prod_info.get('nazwa', 'Nieznany') }}</td><td>{{ prod_info.get('odbiorca', '-') }}</td>
                                    <td>{{ plan_val }} szt.</td><td><b>{{ wyk_z1 }}</b> szt.</td><td><b>{{ wyk_z2 }}</b> szt.</td><td><b>{{ wykonane }}</b> szt.</td>
                                    <td><b style="color: #dc3545;">{{ left_amt }}</b> szt.</td><td><b style="color: #16a34a;">{{ nadwyzka_amt }}</b> szt.</td>
                                    <td><div style="display: flex; align-items: center; gap: 8px;"><span><b>{{ procent }}%</b></span><div style="background: #e9ecef; border-radius: 4px; height: 10px; flex: 1; overflow: hidden; border: 1px solid #ced4da;"><div style="background: {{ '#28a745' if procent >= 100 else '#007bff' }}; width: {{ [procent, 100] | min }}%; height: 100%;"></div></div></div></td>
                                </tr>
                            {% else %}
                                <tr><td colspan="10" style="text-align: center; color: #777; padding: 20px;">{{ t.brak_planu_dzis }}</td></tr>
                            {% endfor %}
                        </tbody>
                    </table>
                </div>
            </div>
        {% elif linia == 'wydajnosc' and 'wydajnosc' in dostep %}
            <div class="wydajnosc-section">
                <h3 style="margin-top: 0; color: #5a32a3;">⏱️ {{ t.raport_wyd_tytul }}</h3>
                <p style="font-size: 13px; color: #555;">{{ t.raport_wyd_opis }}</p>
                <form method="GET" action="/" style="margin-bottom: 20px; display: flex; gap: 10px; align-items: flex-end;">
                    <input type="hidden" name="linia" value="wydajnosc">
                    <div style="flex: 1; max-width: 300px;">
                        <label><b>{{ t.data_raportu_hist }}</b></label>
                        <select name="wybrana_data_wydajnosc" onchange="this.form.submit()">{% for data_d in dostepne_daty_wpisow %}<option value="{{ data_d }}" {{ 'selected' if data_d == wybrana_data_wydajnosc else '' }}>📅 {{ data_d }}</option>{% endfor %}</select>
                    </div>
                </form>
                <div class="wyd-layout">
                    <div class="wyd-table-col">
                        <table class="progress-table" id="wydajnoscTable" style="margin-top: 0;">
                            <thead>
                                <tr>
                                    <th onclick="sortWydTable(0, false)">{{ t.th_linia }} ↕️<input type="text" id="filterWydLinia" class="filter-input" onkeyup="filtrWydajnosci()" onclick="event.stopPropagation()" placeholder="..."></th>
                                    <th onclick="sortWydTable(1, false)">{{ t.th_zmiana }} ↕️<input type="text" id="filterWydZmiana" class="filter-input" onkeyup="filtrWydajnosci()" onclick="event.stopPropagation()" placeholder="..."></th>
                                    <th onclick="sortWydTable(2, true)">{{ t.th_wyprodukowano }} ↕️<input type="text" id="filterWydSztuki" class="filter-input" onkeyup="filtrWydajnosci()" onclick="event.stopPropagation()" placeholder="..."></th>
                                    <th onclick="sortWydTable(3, true)">{{ t.th_czas_pracy }} ↕️<input type="text" id="filterWydCzas" class="filter-input" onkeyup="filtrWydajnosci()" onclick="event.stopPropagation()" placeholder="..."></th>
                                    <th onclick="sortWydTable(4, true)">{{ t.th_wydajnosc }} ↕️<input type="text" id="filterWydSztH" class="filter-input" onkeyup="filtrWydajnosci()" onclick="event.stopPropagation()" placeholder="..."></th>
                                </tr>
                            </thead>
                            <tbody id="wydajnoscTableBody">
                                {% for stat in statystyki_wydajnosci_lista %}
                                <tr data-linia="{{ t.linia_prefix }} {{ stat.linia }}" data-zmiana="{{ t.th_zmiana }} {{ stat.zmiana }}" data-sztuki="{{ stat.suma_sztuk }}" data-czas="{{ stat.czas_godz }}" data-wyd="{{ stat.sztuk_na_godzine }}">
                                    <td><b>{{ t.linia_prefix }} {{ stat.linia }}</b></td><td>{{ t.th_zmiana }} {{ stat.zmiana }}</td>
                                    <td><b>{{ stat.suma_sztuk }} szt.</b></td><td>{{ stat.czas_godz }} h</td>
                                    <td><b style="color: #6f42c1; font-size: 15px;">{{ stat.sztuk_na_godzine }} szt/h</b></td>
                                </tr>
                                {% endfor %}
                            </tbody>
                        </table>
                    </div>
                    <div class="wyd-side-summary">
                        <h4 style="margin-top: 0; color: #5a32a3; border-bottom: 1px solid #e2e8f0; padding-bottom: 8px;">📌 {{ t.podsumowanie_dnia.split()[0] }}</h4>
                        <div class="wyd-stat-row"><div style="font-size: 12px; color: #555;">{{ t.laczna_suma_wypr }}</div><div id="wydSumaSztuk" style="font-size: 20px; font-weight: bold; color: #28a745; margin-top: 2px;">0 szt.</div></div>
                        <div class="wyd-stat-row"><div style="font-size: 12px; color: #555;">{{ t.laczny_czas }}</div><div id="wydSumaCzas" style="font-size: 15px; font-weight: bold; color: #333; margin-top: 2px;">0.00 h</div></div>
                        <div class="wyd-stat-row"><div style="font-size: 12px; color: #555;">{{ t.srednia_wyd }}</div><div id="wydSrednia" style="font-size: 16px; font-weight: bold; color: #6f42c1; margin-top: 2px;">0.0 szt/h</div></div>
                    </div>
                </div>
            </div>
        {% elif linia == 'raporty' and 'raporty' in dostep %}
            <div class="raporty-section">
                <h3 style="margin-top: 0; color: #d9480f;">📈 {{ t.raporty_tab }}</h3>
                <p style="font-size: 13px; color: #555;">{{ t.data_raportu_hist }}</p>
                <div style="background: white; padding: 22px; border-radius: 8px; border: 1px solid #ffd8a8; max-width: 780px;">
                    <form action="/generate" method="GET">
                        <label><b>{{ t.data_raportu_hist }}</b></label>
                        <input type="date" name="data" value="{{ wybrana_data }}" style="margin-bottom: 15px; max-width: 280px;" required>
                        <label><b>{{ t.raporty_tab }}:</b></label>
                        <select name="typ_raportu" style="margin-bottom: 20px;">
                            <optgroup label="{{ t.mod_koncowki_nazwa }}">
                                <option value="rozchod_zmiana_1">📦 {{ t.raporty_tab }} — {{ t.th_zmiana }} 1</option>
                                <option value="rozchod_zmiana_2">📦 {{ t.raporty_tab }} — {{ t.th_zmiana }} 2</option>
                                <option value="rozchod_osobne_arkusze">📦 {{ t.raporty_tab }} — {{ t.th_zmiana }} 1 + 2</option>
                                <option value="postep_realizacja">📊 {{ t.prog_tab }}</option>
                                <option value="wydajnosc">⏱️ {{ t.wydajnosc_tab }}</option>
                            </optgroup>
                            <optgroup label="{{ t.mod_produkcja_nazwa }}">
                                <option value="wydajnosc_rbh">⚡ {{ t.wydajnosc_tab }} (rbh — {{ t.th_linia }} 1–6 / {{ t.th_zmiana }} 1–2)</option>
                                <option value="monitoring_linie_pracownicy">👥 {{ t.mod_produkcja_nazwa }} (Zdarzenia + Sumy pracowników + Zmiany)</option>
                            </optgroup>
                            <optgroup label="{{ t.mod_kompletacja_nazwa }}">
                                <option value="kompletacja_dzien">🛒 Raport Kompletacji (Stoły 1–3 / Klienci / MHD i partie L)</option>
                                <option value="miejsca_paletowe_przewoznik">🚛 Dzienny raport miejsc paletowych (Operatorzy i Zlecenia / MIX)</option>
                            </optgroup>
                        </select>
                        <button type="submit" style="background: #fd7e14; color: white;">📥 XLSX</button>
                    </form>
                </div>
            </div>
        {% elif linia == 'db_art' and 'db_art' in dostep %}
            <div class="db-section">
                <h3 style="margin-top: 0; color: #856404;">📦 {{ t.zarzadzanie_art }}</h3>
                {% if role == 'admin' %}
                <form action="/import-artykuly-excel" method="POST" style="margin-bottom: 15px; background: #fef9c3; padding: 12px 15px; border-radius: 6px; border: 1px solid #facc15; display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 10px;">
                    <div style="font-size: 13px; color: #713f12;"><b>📥 Import z pliku Excel:</b> <code>zestawienie do planu.xlsx</code> (uzupełni EAN, klienta, nazwę luzu, indeks luzu, wyrób gotowy, etykiety, folie i MHD MAX).</div>
                    <button type="submit" style="width: auto; margin-top: 0; padding: 8px 16px; font-size: 13px; background: #ca8a04; color: white;">📥 Importuj z Excela</button>
                </form>
                {% endif %}
                <form id="artykulForm" action="/dodaj-artykul" method="POST" style="margin-bottom: 25px; background: white; padding: 15px; border-radius: 6px;">
                    <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 8px; gap: 10px; flex-wrap: wrap;">
                        <span id="editArtBadge" style="display: none; background: #0284c7; color: white; padding: 3px 10px; border-radius: 5px; font-size: 12px; font-weight: bold;"></span>
                        <button type="button" id="cancelArtEditBtn" onclick="wyczyscFormularzArtykulu()" style="display: none; width: auto; margin-top: 0; padding: 5px 12px; font-size: 12px; background: #64748b;">{{ t.anuluj_btn }}</button>
                    </div>
                    <div class="row">
                        <div><label>{{ t.kol_kod }}:</label><input type="text" name="kod" placeholder="{{ t.ph_kod }}" required></div>
                        <div><label>{{ t.kol_nazwa }}:</label><input type="text" name="nazwa" placeholder="{{ t.ph_nazwa }}" required></div>
                        <div><label>{{ t.kol_odbiorca }}:</label><input type="text" name="odbiorca" placeholder="{{ t.ph_odbiorca }}" required></div>
                        <div><label>MHD MAX (dni):</label><input type="number" name="mhd_max" min="0" placeholder="np. 20"></div>
                    </div>
                    <div class="row" style="margin-top: 8px;">
                        <div><label>Indeks luzu:</label><input type="text" name="indeks_luzu" placeholder="np. LWRA-0400-0064"></div>
                        <div><label>Indeks WG:</label><input type="text" name="indeks_wg" placeholder="np. WWRA-0400-0038"></div>
                        <div><label>Nazwa WG:</label><input type="text" name="nazwa_wg" placeholder="Nazwa wyrobu gotowego"></div>
                    </div>
                    <div class="row" style="margin-top: 8px;">
                        <div><label>OETY 1 / OETY 2:</label><input type="text" name="oety_1" placeholder="OETY 1"><input type="text" name="oety_2" placeholder="OETY 2" style="margin-top: 4px;"></div>
                        <div><label>OKUB / OBAN-OKAN:</label><input type="text" name="okub" placeholder="OKUB"><input type="text" name="oban_okan" placeholder="OBAN/OKAN" style="margin-top: 4px;"></div>
                        <div><label>OFOL 1 / OFOL 2:</label><input type="text" name="ofol_1" placeholder="OFOL 1"><input type="text" name="ofol_2" placeholder="OFOL 2" style="margin-top: 4px;"></div>
                    </div>
                    <div class="row" style="margin-top: 8px;">
                        <div><label>Źródło partii — Etykieta GÓRNA / OKUB (do rozchodu):</label><select name="partia_gora_zrodlo"><option value="oety_1">OETY 1</option><option value="oety_2">OETY 2</option><option value="okub">OKUB</option><option value="oban_okan">OBAN/OKAN</option><option value="ofol_1">OFOL 1</option><option value="ofol_2">OFOL 2</option></select></div>
                        <div><label>Źródło partii — Etykieta DOLNA (do rozchodu):</label><select name="partia_dol_zrodlo"><option value="oety_2">OETY 2</option><option value="oety_1">OETY 1</option><option value="oban_okan">OBAN/OKAN</option><option value="okub">OKUB</option><option value="ofol_1">OFOL 1</option><option value="ofol_2">OFOL 2</option></select></div>
                    </div>
                    <button type="submit" style="background: #ffc107; color: #000; margin-top: 12px;">{{ t.dodaj_art_btn }}</button>
                </form>
                <h4>{{ t.istniejace_art }} ({{ produkty_baza|length }})</h4>
                <div style="max-height: 420px; overflow-y: auto; background: white; border-radius: 6px;">
                    <table>
                        <tr><th>{{ t.kol_kod }}</th><th>{{ t.kol_nazwa }}</th><th>{{ t.kol_odbiorca }}</th><th>Luz / WG</th><th>Etykiety / Folie</th><th>Partie z</th><th>MHD</th><th>{{ t.kol_akcja }}</th></tr>
                        {% for kod in posortowane_kody %}
                        {% set info = produkty_baza[kod] %}
                        <tr>
                            <td><b>{{ kod }}</b></td><td>{{ info.nazwa }}</td><td>{{ info.odbiorca }}</td>
                            <td style="font-size: 11.5px;">{% if info.indeks_luzu %}<div>Luz: {{ info.indeks_luzu }}</div>{% endif %}{% if info.indeks_wg %}<div>WG: {{ info.indeks_wg }}</div>{% endif %}</td>
                            <td style="font-size: 11.5px;">{% if info.oety_1 or info.oety_2 %}<div>OETY: {{ [info.oety_1, info.oety_2] | select | join(' / ') }}</div>{% endif %}{% if info.okub or info.oban_okan %}<div>OKUB/OBAN: {{ [info.okub, info.oban_okan] | select | join(' / ') }}</div>{% endif %}{% if info.ofol_1 or info.ofol_2 %}<div>OFOL: {{ [info.ofol_1, info.ofol_2] | select | join(' / ') }}</div>{% endif %}</td>
                            <td style="font-size: 11.5px;">G: {{ info.partia_gora_zrodlo }}<br>D: {{ info.partia_dol_zrodlo }}</td>
                            <td>{{ info.mhd_max if info.mhd_max else '-' }}</td>
                            <td><a href="javascript:void(0)" onclick="wypelnijFormularzEdycji('{{ kod }}')" style="color: #0284c7; text-decoration: none; font-weight: bold; margin-right: 6px;">{{ t.edytuj }}</a><a href="/usun-artykul/{{ kod }}" style="color: red; text-decoration: none;">{{ t.usun }}</a></td>
                        </tr>
                        {% endfor %}
                    </table>
                </div>
            </div>
        {% elif linia == 'admin' and 'admin' in dostep %}
            <div class="admin-section">
                <h3 style="margin-top: 0; color: #721c24;">🔐 {{ t.zarzadzanie_uzyt }}</h3>
                <form id="koncUsrForm" action="/admin/dodaj-uzytkownika" method="POST" style="background: white; padding: 15px; border-radius: 6px; margin-bottom: 25px;">
                    <h4 style="margin-top:0;">{{ t.dodaj_nowego_uzyt }}</h4>
                    <div class="row">
                        <div><label>{{ t.login }}</label><input type="text" name="username" placeholder="np. anna" required></div>
                        <div><label>{{ t.haslo }}</label><input type="password" name="password" placeholder="hasło (zostaw puste przy edycji)" required></div>
                        <div><label>{{ t.imie_nazwisko }}</label><input type="text" name="pelna_nazwa" placeholder="np. Anna Nowak" required></div>
                        <div><label>{{ t.rola }}</label><select name="rola"><option value="operator">operator</option><option value="wozkowy">wozkowy</option><option value="admin">admin</option></select></div>
                    </div>
                    <label>{{ t.uprawnienia_lbl }}</label>
                    <div style="display: flex; gap: 15px; margin-top: 5px; flex-wrap: wrap; font-size: 13px;">
                        <label style="display:flex; align-items:center; gap:5px; font-weight:bold;"><input type="checkbox" name="dostep" value="mod_koncowki" checked style="width:auto; margin:0;"> {{ t.mod_koncowki_nazwa }}</label>
                        <label style="display:flex; align-items:center; gap:5px; font-weight:bold;"><input type="checkbox" name="dostep" value="mod_produkcja" checked style="width:auto; margin:0;"> {{ t.mod_produkcja_nazwa }}</label>
                        <label style="display:flex; align-items:center; gap:5px; font-weight:bold;"><input type="checkbox" name="dostep" value="mod_kompletacja" checked style="width:auto; margin:0;"> {{ t.mod_kompletacja_nazwa }}</label>
                        <label style="display:flex; align-items:center; gap:5px; font-weight:bold;"><input type="checkbox" name="dostep" value="wozek_only" style="width:auto; margin:0;"> Tylko Wózek (kiosk WG)</label>
                        <label style="display:flex; align-items:center; gap:5px;"><input type="checkbox" name="dostep" value="1" checked style="width:auto; margin:0;"> {{ t.linia_1 }}</label>
                        <label style="display:flex; align-items:center; gap:5px;"><input type="checkbox" name="dostep" value="2" checked style="width:auto; margin:0;"> {{ t.linia_2 }}</label>
                        <label style="display:flex; align-items:center; gap:5px;"><input type="checkbox" name="dostep" value="3" checked style="width:auto; margin:0;"> {{ t.linia_3 }}</label>
                        <label style="display:flex; align-items:center; gap:5px;"><input type="checkbox" name="dostep" value="4" checked style="width:auto; margin:0;"> {{ t.linia_4 }}</label>
                        <label style="display:flex; align-items:center; gap:5px;"><input type="checkbox" name="dostep" value="plan" style="width:auto; margin:0;"> {{ t.plan_tab }}</label>
                        <label style="display:flex; align-items:center; gap:5px;"><input type="checkbox" name="dostep" value="progress" checked style="width:auto; margin:0;"> {{ t.prog_tab }}</label>
                        <label style="display:flex; align-items:center; gap:5px;"><input type="checkbox" name="dostep" value="wydajnosc" checked style="width:auto; margin:0;"> {{ t.wydajnosc_tab }}</label>
                        <label style="display:flex; align-items:center; gap:5px;"><input type="checkbox" name="dostep" value="raporty" checked style="width:auto; margin:0;"> {{ t.raporty_tab }}</label>
                        <label style="display:flex; align-items:center; gap:5px;"><input type="checkbox" name="dostep" value="db_art" style="width:auto; margin:0;"> {{ t.db_art_tab }}</label>
                        <label style="display:flex; align-items:center; gap:5px;"><input type="checkbox" name="dostep" value="magazyn_opak" checked style="width:auto; margin:0;"> {{ t.magazyn_tab }}</label>
                        <label style="display:flex; align-items:center; gap:5px;"><input type="checkbox" name="dostep" value="magazyn_luz" checked style="width:auto; margin:0;"> {{ t.magazyn_luz_tab }}</label>
                        <label style="display:flex; align-items:center; gap:5px;"><input type="checkbox" name="dostep" value="admin" style="width:auto; margin:0;"> {{ t.admin_tab }}</label>
                    </div>
                    <button type="submit" style="background: #dc3545; color: white; margin-top: 15px;">{{ t.zapisz_uzyt_btn }}</button>
                </form>

                <h4>{{ t.zarejestrowani_uzyt }}:</h4>
                <div style="background: white; padding: 15px; border-radius: 6px;">
                    <table>
                        <tr><th>{{ t.login }}</th><th>{{ t.imie_nazwisko }}</th><th>{{ t.rola }}</th><th>{{ t.uprawnienia_lbl.split()[0] }}</th><th>{{ t.kol_akcja }}</th></tr>
                        {% for usr, info in uzytkownicy_baza.items() %}
                        <tr>
                            <td><b>{{ usr }}</b></td><td>{{ info.pelna_nazwa }}</td><td>{{ info.rola }}</td><td>{{ info.dostep | join(', ') }}</td>
                            <td>
                                <a href="javascript:void(0)" onclick='wypelnijFormularzUzytkownika({{ usr|tojson }}, {{ info.pelna_nazwa|tojson }}, {{ info.rola|tojson }}, {{ info.dostep|tojson }})' style="color:#0284c7;font-weight:bold;margin-right:8px;">{{ t.edytuj }}</a>
                                {% if usr != 'admin' %}<a href="/admin/usun-uzytkownika/{{ usr }}" style="color: red; text-decoration: none;">{{ t.usun }}</a>{% else %}<i>{{ t.systemowy }}</i>{% endif %}
                            </td>
                        </tr>
                        {% endfor %}
                    </table>
                </div>
            </div>
        {% elif linia in ['1', '2', '3', '4'] and linia in dostep %}
            {% if linia_plan_aktywny and (linia_plan_aktywny.aktualny or linia_plan_aktywny.nastepny or not linia_plan_aktywny.opakowaniaOk or linia_plan_aktywny.uwagaOpakowania) %}
            <div class="line-plan-banner">
                <div style="display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 8px; margin-bottom: 6px;">
                    <b>📋 Informacja z produkcji — {{ t.linia_prefix }} {{ linia }} ({{ linia_plan_aktywny.dataPlanu }})</b>
                    {% if linia_plan_aktywny.opakowaniaOk %}<span class="pack-ok-pill">✅ Zapas opakowań na produkcji OK</span>{% else %}<span class="pack-need-pill">🚚 Uwaga: trzeba dostarczyć opakowania!</span>{% endif %}
                </div>
                {% if linia_plan_aktywny.aktualny %}
                    <div style="margin-bottom: 4px;"><b>Produkujemy teraz:</b> <b>{{ linia_plan_aktywny.aktualny.kod }}</b> - {{ linia_plan_aktywny.aktualny.nazwa }} (Plan: <b>{{ linia_plan_aktywny.aktualny.plan_szt }}</b> szt., {{ t.wykonano }} <b>{{ linia_plan_aktywny.aktualny.wykonane_szt }}</b> szt.)</div>
                {% endif %}
                {% if linia_plan_aktywny.nastepny %}
                    <div style="margin-bottom: 4px;"><b>Następne w kolejce:</b> <b>{{ linia_plan_aktywny.nastepny.kod }}</b> - {{ linia_plan_aktywny.nastepny.nazwa }} (Plan: <b>{{ linia_plan_aktywny.nastepny.plan_szt }}</b> szt.)</div>
                {% endif %}
                {% if linia_plan_aktywny.uwagaOpakowania %}
                    <div style="font-size: 12px; color: #0369a1;"><b>Uwaga do opakowań:</b> {{ linia_plan_aktywny.uwagaOpakowania }}</div>
                {% endif %}
            </div>
            {% endif %}

            <form method="POST" action="/dodaj?linia={{ linia }}" onsubmit="return walidujFormularz(event)">
                <h3>➕ {{ t.zarejestruj }} {{ t.linia_prefix }} {{ linia }}</h3>
                <div class="row">
                    <div>
                        <label>{{ t.data_prod }}</label>
                        {% if role == 'admin' %}<input type="date" id="dataProdInput" name="data" value="{{ wybrana_data }}" required onchange="aktualizujDane(true)">{% else %}<input type="date" id="dataProdInput" name="data" value="{{ dzis }}" readonly style="background: #e9ecef;">{% endif %}
                    </div>
                    <div>
                        <label>{{ t.kod_art }}</label>
                        <select id="kodSelect" name="kod" onchange="aktualizujDane(true)" required>
                            <option value="">{{ t.wybierz_kod }}</option>
                            {% for kod in posortowane_kody %}{% set info = produkty_baza[kod] %}<option value="{{ kod }}">{{ kod }} - {{ info.nazwa }} ({{ info.odbiorca }})</option>{% endfor %}
                        </select>
                    </div>
                    <div><label>{{ t.ilosc_szt }}</label><input type="number" name="ilosc" min="1" placeholder="{{ t.ph_ilosc }}"></div>
                </div>
                <div id="planInfoBox" class="plan-info-box"></div>
                <div class="row">
                    <div style="flex: 2;"><label>{{ t.nazwa_ind }}</label><input type="text" id="nazwaInput" name="nazwa" required readonly style="background: #e9ecef;"></div>
                    <div style="flex: 2;"><label>{{ t.odbiorca }}</label><input type="text" id="odbiorcaInput" name="odbiorca" required readonly style="background: #e9ecef;"></div>
                    <div style="flex: 1;"><label>{{ t.data_przyd }}</label><input type="date" name="data_przyd" min="{{ min_data }}" required></div>
                </div>
                <div class="row">
                    <div><label>{{ t.nr_partii }}</label><input type="text" name="partia_prod" value="{{ domyslna_partia }}" required></div>
                    <div><label>{{ t.ety_gora }}</label><input type="text" name="etykieta_gora" placeholder="{{ t.ph_etygora }}" required></div>
                    <div><label>{{ t.ety_dol }}</label><input type="text" name="etykieta_dol" placeholder="{{ t.ph_etydol }}" required></div>
                    <div><label>{{ t.operator }}</label><input type="text" name="operator" value="{{ pelna_nazwa }}" readonly style="background: #e9ecef; font-weight: bold;"></div>
                </div>
                <div style="background: #e8f4fd; padding: 15px; border-radius: 6px; margin-top: 15px; border: 1px solid #b8daff;">
                    <label style="margin-top:0; color: #004085; font-size: 14px;">🛡️ {{ t.bhp_tytul }}</label>
                    <div style="margin-top: 10px; display: flex; flex-direction: column; gap: 8px; font-size: 13px;">
                        <label style="font-weight: normal; display: flex; align-items: center; gap: 8px; cursor: pointer;"><input type="checkbox" name="potwierdzenie_kontroli" required style="width: auto; margin:0;"><span>{{ t.bhp_1 }}</span></label>
                        <label style="font-weight: normal; display: flex; align-items: center; gap: 8px; cursor: pointer;"><input type="checkbox" name="potwierdzenie_oczyszczenia" required style="width: auto; margin:0;"><span>{{ t.bhp_2 }}</span></label>
                    </div>
                </div>
                <div style="background: #f8f9fa; padding: 12px; border-radius: 6px; margin-top: 15px; border: 1px dashed #007bff; display: flex; gap: 15px; align-items: center;">
                    <div style="flex: 1;"><label style="margin-top:0; color: #004085;">⏱️ {{ t.czas_pracy_tytul }}</label><span style="font-size: 12px; color: #666;">{{ t.czas_opis }}</span></div>
                    <div style="display: flex; gap: 10px;">
                        <button type="button" onclick="ustawCzas('start')" style="background: #17a2b8; margin-top:0; padding: 8px 15px; font-size: 13px;">▶️ {{ t.start_palety }}</button>
                        <button type="button" onclick="ustawCzas('koniec')" style="background: #6c757d; margin-top:0; padding: 8px 15px; font-size: 13px;">⏹️ {{ t.koniec_palety }}</button>
                    </div>
                </div>
                <div class="row" style="margin-top: 10px;">
                    <div><label>{{ t.czas_start_lbl }}</label><input type="time" id="czasStart" name="czas_start" onchange="zapiszSzkic()" required></div>
                    <div><label>{{ t.czas_koniec_lbl }}</label><input type="time" id="czasKoniec" name="czas_koniec" onchange="zapiszSzkic()" required></div>
                </div>
                <script>
                    function ustawCzas(typ) {
                        const now = new Date();
                        const czasStr = String(now.getHours()).padStart(2, '0') + ':' + String(now.getMinutes()).padStart(2, '0');
                        if (typ === 'start') document.getElementById('czasStart').value = czasStr;
                        else document.getElementById('czasKoniec').value = czasStr;
                        zapiszSzkic();
                    }
                </script>
                <button type="submit">{{ t.dodaj_btn }}</button>
            </form>

            <hr style="margin: 25px 0;">
            {% if role == 'admin' %}
                <h3>📊 {{ t.wybierz_dzien_hist }}</h3>
                <form method="GET" action="/" style="display: flex; gap: 10px; align-items: flex-end; margin-bottom: 15px;">
                    <input type="hidden" name="linia" value="{{ linia }}">
                    <div style="flex: 1;"><label>{{ t.data_raportu_hist }}</label><input type="date" name="wybrana_data" value="{{ wybrana_data }}" onchange="this.form.submit()"></div>
                </form>
            {% endif %}

            {% if nowa_etykieta_dane %}
            <div id="nowaEtykietaBanner" style="background:#f0fdf4; border:2px solid #16a34a; border-radius:10px; padding:16px 18px; margin-bottom:18px; display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:12px;">
                <div>
                    <div style="font-size:15px; font-weight:bold; color:#15803d;">✅ Zarejestrowano paletę — gotowa etykieta towarowa 90×100 mm</div>
                    <div style="font-size:13px; color:#1e293b; margin-top:4px;">
                        Luz (L): <b>{{ nowa_etykieta_dane.indeks_luzu }}</b> | <b>{{ nowa_etykieta_dane.nazwa }}</b> |
                        Ilość: <b>{{ nowa_etykieta_dane.ilosc }} szt.</b> | Data przyd.: <b>{{ nowa_etykieta_dane.data_przyd }}</b> | Partia: <b>{{ nowa_etykieta_dane.partia_prod }}</b>
                    </div>
                </div>
                <div style="display:flex; gap:8px; flex-wrap:wrap;">
                    <a href="/etykieta-palety/{{ nowa_etykieta_dane.id }}?autoprint=1" target="_blank" style="background:#0f172a; color:white; padding:9px 14px; border-radius:6px; text-decoration:none; font-weight:bold; font-size:13px;">🖨️ Otwórz podgląd i drukuj (90×100 mm)</a>
                    <a href="/etykieta-palety/{{ nowa_etykieta_dane.id }}/pdf" target="_blank" style="background:#dc2626; color:white; padding:9px 14px; border-radius:6px; text-decoration:none; font-weight:bold; font-size:13px;">📄 Otwórz załącznik PDF (90×100 mm)</a>
                </div>
            </div>
            <script>
                window.addEventListener('DOMContentLoaded', function() {
                    const w = window.open('/etykieta-palety/{{ nowa_etykieta_dane.id }}?autoprint=1', '_blank', 'width=520,height=680');
                    if (w) { w.focus(); }
                });
            </script>
            {% endif %}

            <h3>📊 {{ t.realizacja_biez }} {{ t.linia_prefix }} {{ linia }} ({{ wybrana_data }})</h3>
            <table>
                <tr><th>{{ t.tabela_nr }}</th><th>{{ t.kol_kod }}</th><th>{{ t.kol_nazwa }}</th><th>{{ t.tabela_ilosc }}</th><th>{{ t.tabela_czas }}</th><th>{{ t.tabela_bhp }}</th><th>{{ t.tabela_szczegoly }}</th><th>Etykieta 90×100 mm</th><th>{{ t.kol_akcja }}</th></tr>
                {% for wpis in wpisy_dla_linii %}
                <tr>
                    <td>{{ loop.index }}</td><td>{{ wpis.kod }}</td><td>{{ wpis.nazwa }}</td><td><b>{{ wpis.ilosc }}</b> szt.</td>
                    <td>{{ wpis.czas_start }} - {{ wpis.czas_koniec }}</td><td>✅ BHP</td>
                    <td>{{ wpis.data_przyd }} | {{ wpis.partia_prod }} | {{ wpis.operator }}</td>
                    <td style="white-space:nowrap;">
                        <a href="/etykieta-palety/{{ wpis.id }}?autoprint=1" target="_blank" style="background:#0f172a; color:white; padding:4px 8px; border-radius:4px; text-decoration:none; font-size:11.5px; font-weight:bold; margin-right:4px;">🖨️ Drukuj</a>
                        <a href="/etykieta-palety/{{ wpis.id }}/pdf" target="_blank" style="background:#dc2626; color:white; padding:4px 8px; border-radius:4px; text-decoration:none; font-size:11.5px; font-weight:bold;">📄 PDF</a>
                    </td>
                    <td><a href="/usun/{{ wpis.id }}?data={{ wybrana_data }}" style="color: red; text-decoration: none;">{{ t.usun }}</a></td>
                </tr>
                {% else %}
                <tr><td colspan="9" style="text-align: center; color: #777;">{{ t.brak_wpisow }}</td></tr>
                {% endfor %}
            </table>
            <div class="summary-box">{{ t.lacznie }} {{ suma_sztuk }} szt.</div>
        {% else %}
            <div style="text-align: center; padding: 40px; color: #dc3545;"><h3>⚠️ {{ t.brak_dostepu }}</h3></div>
        {% endif %}

    {% endif %}
</div>
</body>
</html>
"""

KOMPLETACJA_TEMPLATE = """
<!DOCTYPE html>
<html lang="{{ lang }}">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Moduł Kompletacji — Stoły 1–3 / Paletyzacja / Katalog W</title>
    <style>
        body { font-family: Arial, sans-serif; background: #f0f2f5; margin: 0; padding: 20px; color: #1e293b; }
        .wrap { max-width: 1380px; margin: 0 auto; background: white; padding: 22px 26px; border-radius: 10px; box-shadow: 0 4px 12px rgba(0,0,0,0.08); }
        .header-bar { display: flex; justify-content: space-between; align-items: center; background: #ede9fe; border: 1px solid #c4b5fd; padding: 10px 15px; border-radius: 8px; margin-bottom: 18px; flex-wrap: wrap; gap: 10px; }
        .lang-box { display: inline-flex; gap: 4px; background: white; padding: 3px 6px; border-radius: 6px; border: 1px solid #cbd5e1; }
        .lang-btn { padding: 4px 8px; border-radius: 4px; font-size: 12px; font-weight: bold; text-decoration: none; color: #334155; }
        .lang-btn.active { background: #6d28d9; color: white; }
        .btn-nav { padding: 7px 13px; border-radius: 6px; text-decoration: none; font-weight: bold; font-size: 13px; border: none; cursor: pointer; display: inline-flex; align-items: center; gap: 5px; }
        .btn-purple { background: #6d28d9; color: white; }
        .btn-purple:hover { background: #5b21b6; }
        .btn-blue { background: #0284c7; color: white; }
        .btn-green { background: #16a34a; color: white; }
        .btn-red { background: #dc3545; color: white; }
        .btn-outline-purple { background: white; color: #6d28d9; border: 2px solid #6d28d9; }
        .btn-outline-purple:hover { background: #f5f3ff; }
        .alert { padding: 11px 15px; border-radius: 7px; margin-bottom: 14px; font-weight: bold; font-size: 13px; }
        .alert-ok { background: #dcfce7; color: #166534; border: 1px solid #86efac; }
        .alert-err { background: #fee2e2; color: #991b1b; border: 1px solid #fca5a5; }
        .summary-strip { background: #f8fafc; border-radius: 8px; padding: 12px 16px; border: 1px solid #cbd5e1; display: flex; align-items: center; gap: 18px; flex-wrap: wrap; margin-bottom: 16px; }
        .prog-track { flex: 1; min-width: 220px; height: 14px; background: #e2e8f0; border-radius: 999px; overflow: hidden; }
        .prog-fill { height: 100%; background: linear-gradient(90deg, #6d28d9, #10b981); transition: width 0.35s; }
        .tabs { display: flex; gap: 6px; margin-bottom: 18px; border-bottom: 2px solid #ddd; padding-bottom: 10px; flex-wrap: wrap; }
        .tabs a { padding: 10px 16px; background: #e2e6ea; color: #333; text-decoration: none; border-radius: 6px; font-weight: bold; font-size: 14px; }
        .tabs a.active { background: #6d28d9; color: white; }
        .sec-box { background: #fafafe; border: 1px solid #ddd6fe; border-radius: 8px; padding: 18px; margin-bottom: 18px; }
        .sec-box h3 { margin-top: 0; color: #4c1d95; }
        .row { display: flex; gap: 12px; flex-wrap: wrap; align-items: flex-end; }
        .row > div { flex: 1; min-width: 170px; }
        label { font-weight: bold; display: block; margin-top: 8px; color: #334155; font-size: 12.5px; }
        input, select { width: 100%; padding: 8px 10px; margin-top: 4px; border: 1px solid #cbd5e1; border-radius: 6px; box-sizing: border-box; font-size: 13.5px; background: #fff; }
        input[readonly] { background: #e2e8f0; font-weight: bold; color: #1e293b; }
        table { width: 100%; border-collapse: collapse; margin-top: 12px; font-size: 13px; background: white; }
        th, td { border: 1px solid #cbd5e1; padding: 8px 10px; text-align: left; }
        th { background: #f1f5f9; color: #334155; font-weight: bold; }
        tr.selected-row td { background: #ede9fe !important; }
        .editor-panel { background: #f5f3ff; border: 2px solid #8b5cf6; border-radius: 10px; padding: 18px; margin-top: 18px; }
        .editor-grid { display: grid; grid-template-columns: 1fr 1.15fr; gap: 16px; margin-top: 12px; }
        @media (max-width: 960px) { .editor-grid { grid-template-columns: 1fr; } }
        .sub-card { background: white; border: 1px solid #cbd5e1; border-radius: 8px; padding: 14px; }
        .sub-card h4 { margin-top: 0; color: #1e293b; border-bottom: 1px solid #e2e8f0; padding-bottom: 6px; }
        .pal-pills { display: flex; gap: 6px; margin-top: 4px; }
        .pal-pill { flex: 1; text-align: center; padding: 7px; border: 1px solid #cbd5e1; border-radius: 6px; cursor: pointer; font-weight: bold; font-size: 13px; background: #f8fafc; margin-top: 0; }
        .pal-pill input { display: none; }
        .pal-pill.active { background: #6d28d9; color: white; border-color: #6d28d9; }
        .station-overlay { background: #faf5ff; border: 2px dashed #6d28d9; border-radius: 12px; padding: 30px 18px; text-align: center; margin-bottom: 18px; }
        .station-cards { display: grid; grid-template-columns: repeat(auto-fit, minmax(200px, 1fr)); gap: 12px; max-width: 920px; margin: 16px auto 0 auto; }
        .st-pick-btn { background: white; border: 2px solid #8b5cf6; border-radius: 10px; padding: 16px 12px; cursor: pointer; font-weight: bold; font-size: 15px; color: #3b0764; }
        .st-pick-btn:hover { background: #6d28d9; color: white; }
        .station-banner { background: #ede9fe; border: 1px solid #c4b5fd; border-radius: 8px; padding: 10px 14px; margin-bottom: 14px; display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 10px; }
        .tables-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(410px, 1fr)); gap: 16px; }
        .order-card { border: 1px solid #cbd5e1; border-radius: 8px; padding: 13px; background: #f8fafc; margin-bottom: 12px; }
        .order-card.done { background: #f0fdf4; border-color: #86efac; }
        .l-item-box { background: white; border: 1px solid #ddd6fe; border-left: 4px solid #6d28d9; border-radius: 6px; padding: 9px 11px; margin-top: 8px; }
        .badge { display: inline-block; padding: 2px 7px; border-radius: 5px; font-size: 11px; font-weight: bold; }
        .b-purple { background: #ede9fe; color: #5b21b6; }
        .b-green { background: #dcfce7; color: #166534; }
        .b-amber { background: #fef3c7; color: #92400e; }
        .b-slate { background: #e2e8f0; color: #334155; }
    </style>
    <script>
        function przeliczPalete() {
            const kNaW = parseInt(document.getElementById('inp_kartony_na_warstwie')?.value || '0', 10) || 0;
            const warstw = parseInt(document.getElementById('inp_ilosc_warstw')?.value || '0', 10) || 0;
            const luzWKart = parseInt(document.getElementById('inp_ilosc_luzu_w_kartonie')?.value || '1', 10) || 1;
            const maksKart = kNaW * warstw;
            const maksSzt = maksKart * luzWKart;
            const out = document.getElementById('out_maks_paleta');
            if (out) {
                out.value = maksKart > 0 ? `${maksKart} kartonów / ${maksSzt} szt.` : '0 kartonów / 0 szt.';
            }
        }

        function wybierzTypPalety(val) {
            document.querySelectorAll('.pal-pill').forEach(el => {
                const inp = el.querySelector('input');
                if (inp && inp.value === val) {
                    inp.checked = true;
                    el.classList.add('active');
                } else {
                    el.classList.remove('active');
                }
            });
        }

        function dodajWierszLuzu() {
            const tbody = document.getElementById('luzyWBody');
            if (!tbody) return;
            const tr = document.createElement('tr');
            tr.innerHTML = `
                <td><input type="text" name="l_indeks[]" list="dl_luzy_katalog" placeholder="np. LKAN-0400-0002" required style="margin-top:0;"></td>
                <td><input type="text" name="l_nazwa[]" placeholder="Nazwa indeksu luzu" style="margin-top:0;"></td>
                <td><input type="number" name="l_ilosc_na_w[]" value="1" min="1" required style="width:80px; margin-top:0;"></td>
                <td><input type="text" name="l_jm[]" value="szt." style="width:60px; margin-top:0;"></td>
                <td><button type="button" onclick="this.closest('tr').remove()" style="background:#fee2e2; color:#b91c1c; border:none; padding:5px 9px; border-radius:5px; font-weight:bold; cursor:pointer;">🗑️ Usuń</button></td>
            `;
            tbody.appendChild(tr);
        }

        function ustawPodpowiedzLuzu(selectEl, mhdInputId, partiaInputId) {
            const opt = selectEl.options[selectEl.selectedIndex];
            if (!opt || !opt.value) return;
            const d = opt.getAttribute('data-mhd') || '';
            const p = opt.getAttribute('data-partia') || '';
            const mhdEl = document.getElementById(mhdInputId);
            const parEl = document.getElementById(partiaInputId);
            if (mhdEl && d) mhdEl.value = d;
            if (parEl && p) parEl.value = p;
        }

        window.addEventListener('DOMContentLoaded', () => {
            przeliczPalete();
        });
    </script>
</head>
<body>
<div class="wrap">
    <div class="header-bar">
        <div>
            <b>🛒 {{ t.mod_kompletacja_nazwa }}</b> |
            <b>{{ t.zalog_op }}:</b> {{ pelna_nazwa }} ({{ role }})
            {% if aktywny_stol %}
                | 🪑 Stanowisko: <b>{{ 'Wszystkie stoły (1–3)' if aktywny_stol == 'ALL' else 'Stół ' + aktywny_stol }}</b>
            {% endif %}
        </div>
        <div style="display:flex; gap:8px; align-items:center; flex-wrap:wrap;">
            {% if not kiosk_zablokowany %}
            <div class="lang-box">
                <a href="/set-lang/pl" class="lang-btn {{ 'active' if lang == 'pl' else '' }}">PL</a>
                <a href="/set-lang/en" class="lang-btn {{ 'active' if lang == 'en' else '' }}">EN</a>
                <a href="/set-lang/uk" class="lang-btn {{ 'active' if lang == 'uk' else '' }}">UK</a>
                <a href="/set-lang/es" class="lang-btn {{ 'active' if lang == 'es' else '' }}">ES</a>
            </div>
            {% if role == 'admin' or can_access_koncowki %}
                <a href="/przelacz-modul/koncowki" class="btn-nav btn-green">🔀 {{ t.mod_koncowki_nazwa.split('(')[0] }}</a>
            {% endif %}
            {% if role == 'admin' or can_access_produkcja %}
                <a href="/przelacz-modul/produkcja" class="btn-nav btn-blue">🔀 {{ t.mod_produkcja_nazwa.split('(')[0] }}</a>
            {% endif %}
            {% endif %}
            <a href="/logout" class="btn-nav btn-red">{{ t.wyloguj }}</a>
        </div>
    </div>

    {% if komunikat %}<div class="alert alert-ok">✅ {{ komunikat }}</div>{% endif %}
    {% if blad %}<div class="alert alert-err">⚠️ {{ blad }}</div>{% endif %}

    <div class="summary-strip">
        <form method="GET" action="/kompletacja" style="display:flex; align-items:center; gap:10px; margin:0;">
            <input type="hidden" name="tab" value="{{ aktywna_karta }}">
            <label style="margin:0;">📅 Data wysyłki:</label>
            <input type="date" name="data" value="{{ wybrana_data }}" onchange="this.form.submit()" style="width:auto; margin:0; font-weight:bold;">
        </form>
        <div style="font-size:14px;">
            📊 Postęp kompletacji (<b>{{ wybrana_data }}</b>): <b>{{ suma_spakowana }} / {{ suma_zamowiona }} szt.</b>
        </div>
        <div class="prog-track">
            <div class="prog-fill" style="width: {{ [procent_kompletacji, 100]|min }}%;"></div>
        </div>
        <div style="font-weight:bold; color:#4c1d95;">{{ procent_kompletacji }}%</div>
    </div>

    {% if not kiosk_zablokowany %}
    <div class="tabs">
        <a href="/kompletacja?tab=stoly&data={{ wybrana_data }}" class="{{ 'active' if aktywna_karta == 'stoly' else '' }}">🪑 Stoły kompletacyjne (1–3) i Historia ({{ historia_dnia|length }})</a>
        <a href="/kompletacja?tab=zlecenia&data={{ wybrana_data }}" class="{{ 'active' if aktywna_karta == 'zlecenia' else '' }}">📋 Zlecenia klientów i Przypisywanie ({{ zamowienia_dnia|length }})</a>
        <a href="/kompletacja?tab=katalog&data={{ wybrana_data }}" class="{{ 'active' if aktywna_karta == 'katalog' else '' }}">📚 Katalog wyrobów W ({{ katalog_w|length }})</a>
        <a href="/kompletacja?tab=wozek&data={{ wybrana_data }}" class="{{ 'active' if aktywna_karta == 'wozek' else '' }}">🚜 Wózek / Przesunięcia WG ({{ nosniki_aktywne|length }})</a>
    </div>
    {% endif %}

    {% if aktywna_karta == 'stoly' %}
        {% if not kiosk_zablokowany %}
        <div class="sec-box" style="background:#f5f3ff; border:2px solid #7c3aed;">
            <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px;">
                <div>
                    <h3 style="margin:0; color:#4c1d95;">🔒 Przypisywanie urządzenia do stołu (Wariant B — Brygadzista / Lider)</h3>
                    <p style="font-size:12.5px; color:#475569; margin:4px 0 0 0;">Zaloguj to urządzenie jako konkretny stół (1, 2 lub 3). Po przypięciu operator widzi wyłącznie swój stół, a jedyną opcją wyjścia jest <b>Wyloguj</b>.</p>
                </div>
                <form method="POST" action="/kompletacja/przypnij-urzadzenie" style="display:flex; gap:8px; align-items:center; flex-wrap:wrap; margin:0;">
                    <input type="hidden" name="data_powrotu" value="{{ wybrana_data }}">
                    <select name="stol_kiosk_nr" style="width:auto; margin:0; font-weight:bold;">
                        <option value="1">Przypnij do Stołu 1</option>
                        <option value="2">Przypnij do Stołu 2</option>
                        <option value="3">Przypnij do Stołu 3 (MIX)</option>
                    </select>
                    <button type="submit" class="btn-nav btn-purple" style="margin:0; padding:8px 14px;">🔒 Zaloguj urządzenie jako stół</button>
                </form>
            </div>
        </div>
        {% endif %}

        {% if not aktywny_stol %}
        <div class="station-overlay">
            <h2 style="margin-top:0; color:#4c1d95;">🪑 Wybierz lub przypnij stanowisko kompletacyjne</h2>
            <p style="color:#475569; max-width:680px; margin:0 auto;">Wybierz stół do podglądu lub przypnij to urządzenie na stałe do wybranego stołu.</p>
            <form method="POST" action="/kompletacja/wybierz-stol" class="station-cards">
                <input type="hidden" name="data_powrotu" value="{{ wybrana_data }}">
                <button type="submit" name="stol_nr" value="1" class="st-pick-btn">🪑 Stół 1<div style="font-size:12px; font-weight:normal; margin-top:4px;">1 aktywne zlecenie + lista kolejki z boku</div></button>
                <button type="submit" name="stol_nr" value="2" class="st-pick-btn">🪑 Stół 2<div style="font-size:12px; font-weight:normal; margin-top:4px;">1 aktywne zlecenie + lista kolejki z boku</div></button>
                <button type="submit" name="stol_nr" value="3" class="st-pick-btn">🪑 Stół 3 (MIX)<div style="font-size:12px; font-weight:normal; margin-top:4px;">Palety MIX + lista zleceń Stołu 3 z filtrem</div></button>
                <button type="submit" name="stol_nr" value="ALL" class="st-pick-btn" style="background:#f8fafc; border-color:#64748b; color:#1e293b;">👁️ Podgląd wszystkich (1–3)<div style="font-size:12px; font-weight:normal; margin-top:4px;">Widok brygadzisty / lidera</div></button>
            </form>
        </div>
        {% else %}
        <div class="station-banner">
            <div>
                🪑 Stanowisko: <b>{{ 'Wszystkie stoły (1–3)' if aktywny_stol == 'ALL' else 'Stół ' + aktywny_stol }}</b>
                {% if kiosk_zablokowany %}<span class="badge b-purple" style="margin-left:6px;">TRYB STANOWISKA (ZABLOKOWANE)</span>{% endif %}
                | 👤 Operator: <b>{{ pelna_nazwa }}</b>
            </div>
            {% if not kiosk_zablokowany %}
            <form method="POST" action="/kompletacja/wybierz-stol" style="display:flex; gap:6px; align-items:center; flex-wrap:wrap; margin:0;">
                <input type="hidden" name="data_powrotu" value="{{ wybrana_data }}">
                <span style="font-size:12px; font-weight:bold; color:#4c1d95;">Przełącz stół:</span>
                <button type="submit" name="stol_nr" value="1" class="btn-nav {{ 'btn-purple' if aktywny_stol == '1' else 'btn-outline-purple' }}" style="padding:5px 10px;">Stół 1</button>
                <button type="submit" name="stol_nr" value="2" class="btn-nav {{ 'btn-purple' if aktywny_stol == '2' else 'btn-outline-purple' }}" style="padding:5px 10px;">Stół 2</button>
                <button type="submit" name="stol_nr" value="3" class="btn-nav {{ 'btn-purple' if aktywny_stol == '3' else 'btn-outline-purple' }}" style="padding:5px 10px;">Stół 3</button>
                <button type="submit" name="stol_nr" value="ALL" class="btn-nav {{ 'btn-purple' if aktywny_stol == 'ALL' else 'btn-outline-purple' }}" style="padding:5px 10px;">Wszystkie (1–3)</button>
            </form>
            {% endif %}
        </div>

        {% if aktywny_stol == '3' %}
        <!-- WIDOK STOŁU 3: PALETY MIX (SZKIC OBOK KAŻDEGO MIX-A + 1 PRZYCISK ZBIORCZY + PUSTE MHD) -->
        <div class="sec-box" style="margin-bottom:0;">
            <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px; margin-bottom:12px;">
                <h3 style="margin:0;">🧩 Palety MIX wyliczone dla Stołu 3 ({{ palety_mix_stol3|length }})</h3>
                <input type="text" id="filtrPaletyMixKart" onkeyup="filtrujPaletyMixKart()" placeholder="🔍 Filtruj paletę: nr zlecenia, paleta #1/#2, klient, W, nazwa..." style="max-width:420px; margin:0;">
            </div>
            {% if palety_mix_stol3 %}
                {% for pm in palety_mix_stol3 %}
                {% set w_codes_p = pm.pozycje_palety | map(attribute='zam.indeks_w') | join(' ') %}
                {% set w_names_p = pm.pozycje_palety | map(attribute='zam.nazwa_w') | join(' ') %}
                {% set paleta_typ_hdr = (pm.pozycje_palety[0].zam and katalog_w_map.get(pm.pozycje_palety[0].zam.indeks_w) and katalog_w_map.get(pm.pozycje_palety[0].zam.indeks_w).typ_palety) or 'EUR' %}
                <div id="mix-card-{{ pm.klucz }}" class="order-card mix-palette-card" data-search="paleta mix #{{ pm.nr_palety }} zlecenie {{ pm.nr_zlecenia }} {{ pm.klient }} {{ w_codes_p }} {{ w_names_p }}" style="background:#fff; border:2px solid #8b5cf6; padding:16px; margin-bottom:16px;">
                    <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:8px; border-bottom:1px solid #ede9fe; padding-bottom:10px; margin-bottom:12px;">
                        <div>
                            <div style="font-size:17px; font-weight:bold; color:#4c1d95;">🧩 PALETA MIX #{{ pm.nr_palety }} z {{ pm.liczba_palet_mix }} — Zlecenie: {{ pm.nr_zlecenia }}</div>
                            <div style="font-size:12.5px; color:#475569; margin-top:2px;">
                                Klient: <b>{{ pm.klient }}</b> ({{ pm.oddzial_klienta or '-' }}) | Wysyłka: <b>{{ pm.data_wysylki }}</b>
                                {% if pm.firma_transportowa %} | Transport: <b>{{ pm.firma_transportowa }}</b>{% endif %}
                            </div>
                        </div>
                        <div style="display:flex; gap:6px; align-items:center; flex-wrap:wrap;">
                            <span class="badge b-purple" style="font-size:12.5px;">Wysokość palety: {{ pm.wysokosc_cm }} / 185.0 cm</span>
                            <span class="badge b-amber" style="font-size:12.5px;">Priorytet: {{ pm.priorytet }}</span>
                        </div>
                    </div>

                    <div style="display:grid; grid-template-columns: 310px 1fr; gap:16px; align-items:start;">
                        <!-- LEWA KOLUMNA: JASNY SZKIC PALETY OD DOŁU DO GÓRY -->
                        <div style="background:#f8fafc; border:1px solid #cbd5e1; border-radius:8px; padding:12px;">
                            <div style="font-size:12.5px; font-weight:bold; color:#4c1d95; margin-bottom:8px; text-align:center;">
                                📐 Szkic palety MIX #{{ pm.nr_palety }} (od dołu do góry)
                            </div>
                            <div style="display:flex; flex-direction:column-reverse; gap:4px; background:#fff; border:1px dashed #cbd5e1; border-radius:6px; padding:10px;">
                                <!-- Nośnik na podłodze -->
                                <div style="background:#475569; color:#fff; text-align:center; font-size:11px; font-weight:bold; padding:5px 6px; border-radius:4px;">
                                    PALETA {{ paleta_typ_hdr }} (PODŁOGA)
                                </div>
                                {% for blk in pm.bloki %}
                                    {% if not loop.first %}
                                    <div style="background:{{ '#dbeafe' if paleta_typ_hdr == 'CHEP' else '#e2e8f0' }}; color:{{ '#1e40af' if paleta_typ_hdr == 'CHEP' else '#334155' }}; border:1px solid {{ '#93c5fd' if paleta_typ_hdr == 'CHEP' else '#cbd5e1' }}; text-align:center; font-size:10.5px; font-weight:bold; padding:3px 6px; border-radius:3px;">
                                        ═ PRZEKŁADKA / PALETA {{ paleta_typ_hdr }} ═
                                    </div>
                                    {% endif %}
                                    <div style="background:#f5f3ff; border:1.5px solid #8b5cf6; border-radius:5px; padding:7px 9px; font-size:11.5px; color:#1e1b4b; text-align:center;">
                                        <b>{{ blk }}</b>
                                    </div>
                                {% endfor %}
                            </div>
                            <div style="display:flex; justify-content:center; gap:10px; flex-wrap:wrap; margin-top:8px; font-size:11px; color:#475569;">
                                <span><span style="display:inline-block;width:10px;height:10px;background:#f5f3ff;border:1px solid #8b5cf6;border-radius:2px;"></span> Warstwa W</span>
                                <span><span style="display:inline-block;width:10px;height:10px;background:{{ '#dbeafe' if paleta_typ_hdr == 'CHEP' else '#e2e8f0' }};border:1px solid {{ '#93c5fd' if paleta_typ_hdr == 'CHEP' else '#cbd5e1' }};border-radius:2px;"></span> Przekładka</span>
                            </div>
                        </div>

                        <!-- PRAWA KOLUMNA: JEDEN FORMULARZ ZBIORCZY DLA CAŁEJ PALETY MIX -->
                        <form method="POST" action="/kompletacja/zatwierdz-mix-zbiorczo" onsubmit="const b=this.querySelector('button[type=submit]'); if(b){b.disabled=true; b.innerText='⏳ Zapisywanie...';}">
                            <input type="hidden" name="data_powrotu" value="{{ wybrana_data }}">
                            <input type="hidden" name="paleta_mix" value="MIX-{{ pm.nr_palety }}-{{ pm.nr_zlecenia }}">
                            <input type="hidden" name="kotwica" value="mix-card-{{ pm.klucz }}">

                            <div style="font-size:12.5px; font-weight:bold; color:#1e1b4b; margin-bottom:6px;">
                                Wyroby W na Palecie MIX #{{ pm.nr_palety }} ({{ pm.pozycje_palety|length }}) — uzupełnij tylko gotowe pozycje i zatwierdź raz:
                            </div>

                            {% for p_entry in pm.pozycje_palety %}
                            {% set z_item = p_entry.zam %}
                            {% set kw_i = katalog_w_map.get(z_item.indeks_w) %}
                            {% set luzy_i = luzy_dla_w_map.get(z_item.indeks_w, []) %}
                            {% set poz_i = [z_item.ilosc_w - z_item.ilosc_spakowana, 0]|max %}
                            {% set dom_qty_pal = [p_entry.ilosc_na_palecie, poz_i]|min if poz_i > 0 else p_entry.ilosc_na_palecie %}
                            {% set entry_key = z_item.id ~ '_' ~ loop.index %}
                            <div class="l-item-box" style="{{ 'background:#f0fdf4; border-left-color:#16a34a;' if z_item.status == 'ZAKONCZONE' else '' }}">
                                <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:6px;">
                                    <div>
                                        <b>{{ z_item.indeks_w }}</b> — {{ z_item.nazwa_w }}
                                        <span class="badge b-purple">Na tej palecie: {{ p_entry.ilosc_na_palecie }} {{ z_item.jm }}</span>
                                        <span class="badge b-slate">Zlecenie razem: {{ z_item.ilosc_spakowana }}/{{ z_item.ilosc_w }} {{ z_item.jm }}</span>
                                        <span class="badge b-slate">Min. MHD: {{ z_item.data_minimalna or '-' }}</span>
                                        {% if kw_i %}
                                            <span class="badge b-purple">Paleta: {{ kw_i.typ_palety or 'EUR' }}</span>
                                            {% if kw_i.karton_okar %}<span class="badge b-slate">OKAR: {{ kw_i.karton_okar }}</span>{% endif %}
                                            {% if kw_i.wieczko_okaw %}<span class="badge b-slate">OKAW: {{ kw_i.wieczko_okaw }}</span>{% endif %}
                                        {% endif %}
                                    </div>
                                    <span class="badge {{ 'b-green' if z_item.status == 'ZAKONCZONE' else 'b-amber' }}">{{ z_item.status }}</span>
                                </div>

                                {% if z_item.status != 'ZAKONCZONE' %}
                                <input type="hidden" name="entry_keys[]" value="{{ entry_key }}">
                                <input type="hidden" name="zam_id_{{ entry_key }}" value="{{ z_item.id }}">
                                <div class="row" style="margin-top:6px;">
                                    <div style="max-width:120px;">
                                        <label>Zamówiona ({{ z_item.jm }}):</label>
                                        <input type="text" value="{{ z_item.ilosc_w }} {{ z_item.jm }}" readonly>
                                    </div>
                                    <div style="max-width:130px;">
                                        <label>Spakowana ({{ z_item.jm }}):</label>
                                        <input type="number" name="ilosc_{{ entry_key }}" value="{{ dom_qty_pal if dom_qty_pal > 0 else 1 }}" min="1">
                                    </div>
                                    {% for lw_i in luzy_i %}
                                    <div>
                                        <input type="hidden" name="l_indeks_{{ entry_key }}[]" value="{{ lw_i.indeks_luzu }}">
                                        <input type="hidden" name="l_nazwa_{{ entry_key }}[]" value="{{ lw_i.nazwa_luzu }}">
                                        <input type="hidden" name="l_przelicznik_{{ entry_key }}[]" value="{{ lw_i.ilosc_na_w }}">
                                        <label>Data MHD ({{ lw_i.indeks_luzu }}):</label>
                                        <input type="date" name="l_mhd_{{ entry_key }}[]" value="">
                                    </div>
                                    <div>
                                        <label>Partia ({{ lw_i.indeks_luzu }}):</label>
                                        <input type="text" name="l_partia_{{ entry_key }}[]" placeholder="Nr partii L...">
                                    </div>
                                    {% endfor %}
                                </div>
                                {% endif %}
                            </div>
                            {% endfor %}

                            <div class="row" style="margin-top:10px; align-items:flex-end;">
                                <div style="max-width:160px;">
                                    <label>Zmiana:</label>
                                    <select name="zmiana">
                                        <option value="1" {{ 'selected' if wypr_zmiana != '2' else '' }}>Zmiana 1</option>
                                        <option value="2" {{ 'selected' if wypr_zmiana == '2' else '' }}>Zmiana 2</option>
                                    </select>
                                </div>
                                <div>
                                    <label>Uwagi operatora (opcjonalnie):</label>
                                    <input type="text" name="uwagi" placeholder="np. Paleta MIX sprawdzona">
                                </div>
                                <div style="flex:0 0 auto;">
                                    <button type="submit" class="btn-nav btn-green" style="padding:10px 18px; font-size:14px;">✅ Zatwierdź wprowadzone</button>
                                </div>
                            </div>
                            <div style="font-size:11.5px; color:#64748b; margin-top:6px;">
                                ℹ️ Pozycje z pustą datą MHD lub pustym numerem partii L nie zostaną zapisane — zostaną otwarte do dokończenia.
                            </div>
                        </form>
                    </div>
                </div>
                {% endfor %}
            {% else %}
                <p style="color:#64748b; font-size:13px;">Brak pozycji MIX z uzupełnioną wysokością warstwy na Stole 3 dla daty {{ wybrana_data }}.</p>
            {% endif %}
        </div>

        {% else %}
        <!-- WIDOK STOŁÓW 1 i 2 (LUB ALL): 1 AKTYWNE ZLECENIE + LISTA PRZYPISANYCH ZLECEŃ Z BOKU -->
        {% set wyswietlane_stoly = ['1', '2'] if aktywny_stol == 'ALL' else [aktywny_stol] %}
        {% for snr in wyswietlane_stoly %}
        {% set lista_z = zlecenia_na_stolach.get(snr, []) %}
        {% set wybrany_z_id = request.args.get('wybierz_zlec') or session.get('aktywne_zlec_st_' ~ snr, '') %}
        {% set aktywne_z = none %}
        {% if wybrany_z_id %}
            {% for cand in lista_z %}
                {% if (cand.id|string) == (wybrany_z_id|string) and (cand.status or '').upper() != 'ZAKONCZONE' %}
                    {% set aktywne_z = cand %}
                {% endif %}
            {% endfor %}
        {% endif %}
        {% if not aktywne_z %}
            {% set aktywne_z = aktywne_zlecenie_na_stole.get(snr) %}
        {% endif %}
        {% set zakonczone_s = lista_z | selectattr('status', 'equalto', 'ZAKONCZONE') | list | length %}

        <div style="display:grid; grid-template-columns: 320px 1fr; gap:16px; align-items:start; margin-bottom:18px;">
            <div class="sec-box" style="margin-bottom:0;">
                <h3>📋 Zlecenia na Stole {{ snr }} ({{ zakonczone_s }}/{{ lista_z|length }})</h3>
                <input type="text" id="filtrStolLista_{{ snr }}" onkeyup="filtrujListeStolu('{{ snr }}')" placeholder="🔍 Filtruj: zlecenie, klient, W..." style="margin-bottom:8px;">
                <div style="max-height:560px; overflow-y:auto;">
                    {% for z_row in lista_z %}
                    {% set is_curr = aktywne_z and z_row.id == aktywne_z.id %}
                    <div class="order-card {{ 'done' if z_row.status == 'ZAKONCZONE' else '' }} stol-lista-{{ snr }}" data-search="{{ (z_row.nr_zlecenia or '') }} {{ z_row.klient }} {{ z_row.indeks_w }} {{ z_row.nazwa_w }} {{ z_row.status }}" style="padding:8px 10px; margin-bottom:7px; {{ 'border:2px solid #6d28d9; background:#f5f3ff;' if is_curr else '' }}">
                        <div style="display:flex; justify-content:space-between; align-items:center; gap:4px;">
                            <a href="/kompletacja/aktywuj-zlecenie/{{ z_row.id }}?data={{ wybrana_data }}" style="color:inherit; text-decoration:none;"><b>Zlec. {{ z_row.nr_zlecenia or '-' }}</b></a>
                            <span class="badge b-amber">Prio: {{ z_row.priorytet or 0 }}</span>
                        </div>
                        <div style="font-size:12px; font-weight:bold; margin-top:2px;">{{ z_row.indeks_w }}</div>
                        <div style="font-size:11px; color:#475569;">{{ z_row.nazwa_w }}</div>
                        <div style="display:flex; justify-content:space-between; align-items:center; font-size:11px; margin-top:6px; gap:6px;">
                            <span>{{ z_row.ilosc_spakowana }}/{{ z_row.ilosc_w }} {{ z_row.jm }}</span>
                            {% if is_curr %}
                                <span class="badge b-purple">AKTYWNE</span>
                            {% elif z_row.status == 'ZAKONCZONE' %}
                                <span class="badge b-green">ZAKOŃCZONE</span>
                            {% else %}
                                <a href="/kompletacja/aktywuj-zlecenie/{{ z_row.id }}?data={{ wybrana_data }}" class="btn-nav btn-outline-purple" style="padding:2px 8px; font-size:11px;">▶ Przełącz</a>
                            {% endif %}
                        </div>
                    </div>
                    {% else %}
                    <p style="color:#64748b; font-size:12.5px;">Brak zleceń przypisanych do Stołu {{ snr }}.</p>
                    {% endfor %}
                </div>
            </div>

            <div class="sec-box" style="margin-bottom:0;">
                <h3>🪑 Stół {{ snr }} — Aktywne zlecenie ({{ zakonczone_s }}/{{ lista_z|length }} ukończono)</h3>
                {% if aktywne_z %}
                    {% set kw = katalog_w_map.get(aktywne_z.indeks_w) %}
                    {% set luzy_w = luzy_dla_w_map.get(aktywne_z.indeks_w, []) %}
                    {% set pozostalo_z = [aktywne_z.ilosc_w - aktywne_z.ilosc_spakowana, 0]|max %}
                    {% set mp_a = miejsca_po_zam_id.get(aktywne_z.id) %}

                    <div class="order-card" style="background:#fff; border:2px solid #7c3aed; padding:16px;">
                        <div style="display:flex; justify-content:space-between; align-items:flex-start; gap:10px; flex-wrap:wrap;">
                            <div>
                                <div style="font-size:18px; font-weight:bold; color:#1e1b4b;">Zlecenie: {{ aktywne_z.nr_zlecenia or '-' }} — {{ aktywne_z.indeks_w }}</div>
                                <div style="font-size:14px; font-weight:bold; color:#334155; margin-top:2px;">{{ aktywne_z.nazwa_w }}</div>
                                <div style="font-size:12px; color:#475569; margin-top:4px;">
                                    Klient: <b>{{ aktywne_z.klient }}</b> ({{ aktywne_z.oddzial_klienta or '-' }}) | Wysyłka: <b>{{ aktywne_z.data_zlecenia }}</b>
                                    {% if aktywne_z.firma_transportowa %} | Transport: <b>{{ aktywne_z.firma_transportowa }}</b>{% endif %}
                                </div>
                            </div>
                            <div style="text-align:right;">
                                <span class="badge b-amber" style="font-size:12.5px;">PRIORYTET: {{ (aktywne_z.priorytet or 0) }}</span>
                                <div style="font-size:14px; font-weight:bold; margin-top:4px;">Spakowano: {{ aktywne_z.ilosc_spakowana }} / {{ aktywne_z.ilosc_w }} {{ aktywne_z.jm }}</div>
                            </div>
                        </div>

                        <div style="background:#f8fafc; border:1px solid #cbd5e1; border-radius:8px; padding:10px 12px; margin-top:10px; display:flex; gap:14px; flex-wrap:wrap; font-size:12.5px;">
                            <div><b>Paleta:</b> <span class="badge b-purple">{{ kw.typ_palety if kw and kw.typ_palety else 'EUR' }}</span></div>
                            <div><b>Paletyzacja:</b> <b>{{ kw.kartony_na_warstwie if kw else 0 }} kt/war. × {{ kw.ilosc_warstw if kw else 0 }} war.</b>{% if mp_a and mp_a.miejsca is not none %} ({{ mp_a.miejsca }} pal.){% endif %}</div>
                            <div><b>Karton (OKAR):</b> <b>{{ kw.karton_okar if kw and kw.karton_okar else '-' }}</b></div>
                            <div><b>Wieczko (OKAW):</b> <b>{{ kw.wieczko_okaw if kw and kw.wieczko_okaw else '-' }}</b></div>
                            <div><b>Min. MHD klienta:</b> <span class="badge b-slate">{{ aktywne_z.data_minimalna or 'Brak' }}</span></div>
                        </div>

                        <form method="POST" action="/kompletacja/zatwierdz-pakowanie" style="margin-top:12px; border-top:1px solid #cbd5e1; padding-top:10px;">
                            <input type="hidden" name="zamowienie_id" value="{{ aktywne_z.id }}">
                            <input type="hidden" name="stol_nr" value="{{ snr }}">
                            <input type="hidden" name="data_powrotu" value="{{ wybrana_data }}">

                            <div class="row">
                                <div>
                                    <label>Ilość zamówiona ({{ aktywne_z.jm }} W):</label>
                                    <input type="text" value="{{ aktywne_z.ilosc_w }} {{ aktywne_z.jm }}" readonly>
                                </div>
                                <div>
                                    <label>Ilość spakowana ({{ aktywne_z.jm }} W):</label>
                                    <input type="number" name="ilosc_pakowana" value="{{ pozostalo_z if pozostalo_z > 0 else aktywne_z.ilosc_w }}" min="1" required>
                                </div>
                                <div>
                                    <label>Zmiana:</label>
                                    <select name="zmiana">
                                        <option value="1" {{ 'selected' if wypr_zmiana != '2' else '' }}>Zmiana 1</option>
                                        <option value="2" {{ 'selected' if wypr_zmiana == '2' else '' }}>Zmiana 2</option>
                                    </select>
                                </div>
                                <div>
                                    <label>Uwagi operatora (opcjonalnie):</label>
                                    <input type="text" name="uwagi" placeholder="np. Pełna paleta, etykiety OK">
                                </div>
                            </div>

                            <div style="font-size:12.5px; font-weight:bold; color:#4c1d95; margin-top:10px;">
                                🔗 Skład luzu (L) — uzupełnij datę MHD i partię dla każdego L ({{ luzy_w|length }}):
                            </div>

                            {% for lw in luzy_w %}
                            {% set dostepne_stany = stany_luzow_by_idx.get(lw.indeks_luzu, []) %}
                            <div class="l-item-box">
                                <input type="hidden" name="l_indeks[]" value="{{ lw.indeks_luzu }}">
                                <input type="hidden" name="l_nazwa[]" value="{{ lw.nazwa_luzu }}">
                                <input type="hidden" name="l_przelicznik[]" value="{{ lw.ilosc_na_w }}">
                                <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:6px; margin-bottom:4px;">
                                    <div style="font-size:12.5px;">
                                        <b>{{ lw.indeks_luzu }}</b> — {{ lw.nazwa_luzu or 'Indeks luzu' }}
                                        <span class="badge b-purple">×{{ lw.ilosc_na_w }} {{ lw.jm }} / 1 W</span>
                                    </div>
                                    {% if dostepne_stany %}
                                    <select onchange="ustawPodpowiedzLuzu(this, 'mhd_{{ aktywne_z.id }}_{{ loop.index }}', 'partia_{{ aktywne_z.id }}_{{ loop.index }}')" style="font-size:11px; padding:4px 6px; margin:0; max-width:260px;">
                                        <option value="">-- Podpowiedź z mag. luzów ({{ dostepne_stany|length }}) --</option>
                                        {% for st in dostepne_stany %}
                                        <option value="{{ st.id }}" data-mhd="{{ st.data_przyjecia }}" data-partia="{{ st.partia }}">Partia: {{ st.partia or '-' }} | Data: {{ st.data_przyjecia }} ({{ st.ilosc }} szt.)</option>
                                        {% endfor %}
                                    </select>
                                    {% endif %}
                                </div>
                                <div class="row">
                                    <div>
                                        <label>Spakowana data MHD (L):</label>
                                        <input type="date" id="mhd_{{ aktywne_z.id }}_{{ loop.index }}" name="l_mhd[]" value="{{ aktywne_z.data_minimalna }}" required>
                                    </div>
                                    <div>
                                        <label>Spakowany numer partii (L):</label>
                                        <input type="text" id="partia_{{ aktywne_z.id }}_{{ loop.index }}" name="l_partia[]" placeholder="Nr partii L..." required>
                                    </div>
                                    <div>
                                        <label>Ilość tego L (opcjonalnie):</label>
                                        <input type="number" name="l_ilosc_reczna[]" min="1" placeholder="Auto: {{ (pozostalo_z if pozostalo_z > 0 else aktywne_z.ilosc_w) * lw.ilosc_na_w }}">
                                    </div>
                                </div>
                            </div>
                            {% endfor %}

                            <button type="submit" class="btn-nav btn-green" style="width:100%; justify-content:center; padding:11px; margin-top:12px; font-size:14px;">
                                ✅ Zatwierdź i przejdź do następnego zlecenia na Stole {{ snr }}
                            </button>
                        </form>
                    </div>
                {% else %}
                    <div style="background:#f0fdf4; border:1px solid #86efac; color:#166534; padding:16px; border-radius:8px; font-weight:bold;">
                        ✅ Wszystkie przypisane zlecenia na Stole {{ snr }} (data: {{ wybrana_data }}) zostały zakończone!
                    </div>
                {% endif %}
            </div>
        </div>
        {% endfor %}
        {% endif %}
        {% endif %}

        {% if not kiosk_zablokowany %}
        <div class="sec-box">
            <h3>📡 Podgląd na żywo — co dzieje się aktualnie na Stołach 1–3 ({{ wybrana_data }})</h3>
            <div class="tables-grid">
                {% for pl in podglad_stolow_live %}
                <div class="order-card" style="margin-bottom:0; background:#fff;">
                    <div style="display:flex; justify-content:space-between; align-items:center;">
                        <b>🪑 Stół {{ pl.stol_nr }}</b>
                        <span class="badge b-purple">{{ pl.zakonczone }} / {{ pl.razem_zlecen }} ukończono</span>
                    </div>
                    {% if pl.aktywne_zlecenie %}
                        <div style="font-size:12.5px; margin-top:6px;">
                            Aktualnie pakowane: <b>{{ pl.aktywne_zlecenie.indeks_w }}</b> (Zlec. <b>{{ pl.aktywne_zlecenie.nr_zlecenia or '-' }}</b>, Prio: <b>{{ pl.aktywne_zlecenie.priorytet or 0 }}</b>)<br>
                            Postęp pozycji: <b>{{ pl.aktywne_zlecenie.ilosc_spakowana }} / {{ pl.aktywne_zlecenie.ilosc_w }} {{ pl.aktywne_zlecenie.jm }}</b>
                        </div>
                    {% else %}
                        <div style="font-size:12px; color:#16a34a; margin-top:6px;">Brak aktywnego zlecenia w kolejce.</div>
                    {% endif %}
                    {% if pl.ostatni_wpis %}
                        <div style="font-size:11.5px; color:#475569; border-top:1px dashed #cbd5e1; margin-top:6px; padding-top:5px;">
                            Ostatni wpis: <b>{{ pl.ostatni_wpis.godzina }}</b> — {{ pl.ostatni_wpis.indeks_w }} ({{ pl.ostatni_wpis.ilosc_spakowana }} {{ pl.ostatni_wpis.jm }}), partia <b>{{ pl.ostatni_wpis.numer_partii or '-' }}</b>, MHD <b>{{ pl.ostatni_wpis.data_przydatnosci_spakowana or '-' }}</b> ({{ pl.ostatni_wpis.operator }})
                        </div>
                    {% endif %}
                </div>
                {% endfor %}
            </div>
        </div>
        {% endif %}

        <div class="sec-box">
            <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px;">
                <h3 style="margin:0;">📜 Historia kompletacji ({{ wybrana_data }})</h3>
                {% if not kiosk_zablokowany %}
                <a href="/kompletacja/raport/{{ wybrana_data }}" class="btn-nav btn-green">📥 Pobierz Raport Excel Kompletacji ({{ wybrana_data }})</a>
                {% endif %}
            </div>
            {% if historia_dnia %}
            <div style="overflow-x:auto;">
            <table>
                <thead>
                    <tr>
                        <th>Godz.</th><th>Stół</th><th>Zlecenie / Klient</th><th>Wyrób W</th><th>Ilość W</th>
                        <th>Składnik Luzu (L)</th><th>Ilość L</th><th>Spakowane MHD</th><th>Partia L</th>
                        <th>Opakowania / Paleta</th><th>MIX</th><th>Operator</th>
                    </tr>
                </thead>
                <tbody>
                    {% for h in historia_dnia %}
                    <tr>
                        <td>{{ h.godzina }}</td>
                        <td><b>Stół {{ h.stol_nr }}</b></td>
                        <td><b>{{ h.nr_zlecenia or '-' }}</b><br><span style="font-size:11px; color:#64748b;">{{ h.klient }} {{ h.oddzial_klienta }}</span></td>
                        <td><b>{{ h.indeks_w }}</b><br><span style="font-size:11px;">{{ h.nazwa_w }}</span></td>
                        <td><b>{{ h.ilosc_spakowana }} {{ h.jm }}</b></td>
                        <td><b>{{ h.indeks_luzu }}</b><br><span style="font-size:11px;">{{ h.nazwa_luzu }}</span></td>
                        <td><b>{{ h.ilosc_luzu_spakowana }} szt.</b></td>
                        <td><b>{{ h.data_przydatnosci_spakowana }}</b></td>
                        <td><b>{{ h.numer_partii }}</b></td>
                        <td style="font-size:11px;">
                            Paleta: <b>{{ h.typ_palety or '-' }}</b>
                            {% if h.karton_okar %}<br>OKAR: {{ h.karton_okar }}{% endif %}
                            {% if h.wieczko_okaw %}<br>OKAW: {{ h.wieczko_okaw }}{% endif %}
                        </td>
                        <td>{{ h.paleta_mix or '-' }}</td>
                        <td>{{ h.operator }}</td>
                    </tr>
                    {% endfor %}
                </tbody>
            </table>
            </div>
            {% else %}
            <p style="color:#64748b; margin-top:10px;">Brak zapisanych kompletacji dla daty {{ wybrana_data }}.</p>
            {% endif %}
        </div>

        <script>
            function filtrujPaletyMixKart() {
                const q = (document.getElementById('filtrPaletyMixKart')?.value || '').toLowerCase().trim();
                document.querySelectorAll('.mix-palette-card').forEach(el => {
                    const txt = (el.getAttribute('data-search') || '').toLowerCase();
                    el.style.display = txt.includes(q) ? '' : 'none';
                });
            }
            function filtrujListeStolu3() {
                const q = (document.getElementById('filtrStol3Lista')?.value || '').toLowerCase().trim();
                document.querySelectorAll('.stol3-item-card').forEach(el => {
                    const txt = (el.getAttribute('data-search') || '').toLowerCase();
                    el.style.display = txt.includes(q) ? '' : 'none';
                });
            }
            function filtrujListeStolu(snr) {
                const q = (document.getElementById('filtrStolLista_' + snr)?.value || '').toLowerCase().trim();
                document.querySelectorAll('.stol-lista-' + snr).forEach(el => {
                    const txt = (el.getAttribute('data-search') || '').toLowerCase();
                    el.style.display = txt.includes(q) ? '' : 'none';
                });
            }
        </script>

{% elif aktywna_karta == 'zlecenia' %}
        <div class="sec-box">
            <h3>📋 Wklej listę zleceń z Excela (10 kolumn: ID zamówienia → Data minimalna)</h3>
            <p style="font-size:12.5px; color:#475569; margin-top:-4px; margin-bottom:10px;">
                Skopiuj wiersze z Excela (z nagłówkiem lub bez) w kolejności 10 kolumn rozdzielonych tabulatorem:<br>
                <code>ID zamówienia [Tab] data wysyłki [Tab] nazwa klienta [Tab] nazwa oddziału [Tab] nazwa firmy transportowej [Tab] ID wyrobu [Tab] opis wyrobu [Tab] ilość wyrobu [Tab] jednostka [Tab] data minimalna</code>
            </p>
            <form method="POST" action="/kompletacja/wklej-zlecenia">
                <input type="hidden" name="data_zlecenia" value="{{ wybrana_data }}">
                <div class="row" style="margin-bottom:10px;">
                    <div style="max-width:260px;">
                        <label>Przypisz wklejone zlecenia do stołu:</label>
                        <select name="domyslny_stol_nr">
                            <option value="">-- Auto (MIX → Stół 3, reszta bez stołu) --</option>
                            <option value="1">Stół 1</option>
                            <option value="2">Stół 2</option>
                            <option value="3">Stół 3</option>
                        </select>
                    </div>
                </div>
                <textarea name="surowe_zlecenia" rows="8" placeholder="336556&#9;2026-12-11&#9;Lidl Węgry&#9;Lidl Magyarország&#9;JAS&#9;WWRA-0200-0024&#9;&quot;Select &amp; Go&quot; Wraps SK6 (6) 190g-PK HU&#9;200&#9;kt&#9;2026-12-27" style="font-family: monospace; font-size: 12.5px;"></textarea>
                <div style="display:flex; justify-content:flex-end; margin-top:10px;">
                    <button type="submit" class="btn-nav btn-purple" style="padding:10px 20px; font-size:14px;">📥 Zapisz wklejoną listę zleceń</button>
                </div>
            </form>
        </div>

        <div class="sec-box">
            <h3>➕ Dodaj zlecenie klienta do kompletacji (pojedynczo, każde osobno)</h3>
            <p style="font-size:12.5px; color:#475569; margin-top:-4px; margin-bottom:10px;">Wypełnij dane i kliknij <b>Dodaj zlecenie</b>, aby dodać pojedyncze zlecenie na listę dnia <b>{{ wybrana_data }}</b>.</p>
            <form id="formDodajZlecenie" method="POST" action="/kompletacja/dodaj-zlecenie" class="row">
                <input type="hidden" name="data_zlecenia" value="{{ wybrana_data }}">
                <div><label>Nr zlecenia / zamówienia:</label><input type="text" id="zlec_nr" name="nr_zlecenia" value="{{ sticky_nr_zlecenia or '' }}" placeholder="np. ZAM-2026-104"></div>
                <div><label>Klient:</label><input type="text" id="zlec_klient" name="klient" value="{{ sticky_klient or '' }}" placeholder="np. Lidl DE / Aldi" required></div>
                <div><label>Oddział / magazyn klienta:</label><input type="text" id="zlec_oddzial" name="oddzial_klienta" value="{{ sticky_oddzial or '' }}" placeholder="np. Magazyn Centralny"></div>
                <div style="flex: 1.5;">
                    <label>Wyrób gotowy (W):</label>
                    <select id="zlec_indeks_w" name="indeks_w" required>
                        <option value="">-- Wybierz wyrób W z katalogu --</option>
                        {% for kw in katalog_w %}
                        <option value="{{ kw.indeks_w }}">{{ kw.indeks_w }} — {{ kw.nazwa_w }}</option>
                        {% endfor %}
                    </select>
                </div>
                <div><label>Ilość W (szt.):</label><input type="number" id="zlec_ilosc_w" name="ilosc_w" min="1" placeholder="np. 720" required></div>
                <div><label>Priorytet:</label><input type="number" id="zlec_prio" name="priorytet" value="0" placeholder="np. 0, 1, 2..."></div>
                <div><label>Min. data MHD klienta:</label><input type="date" id="zlec_mhd" name="data_minimalna" value="{{ sticky_mhd or '' }}"></div>
                <div>
                    <label>Przypisz od razu do stołu:</label>
                    <select id="zlec_stol" name="stol_nr">
                        <option value="" {{ 'selected' if not sticky_stol else '' }}>-- Auto (MIX → Stół 3) --</option>
                        <option value="1" {{ 'selected' if sticky_stol == '1' else '' }}>Stół 1</option>
                        <option value="2" {{ 'selected' if sticky_stol == '2' else '' }}>Stół 2</option>
                        <option value="3" {{ 'selected' if sticky_stol == '3' else '' }}>Stół 3</option>
                    </select>
                </div>
                <div style="width:100%; display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px; margin-top:6px;">
                    <label style="display:inline-flex; align-items:center; gap:6px; margin:0; font-weight:normal; font-size:12.5px; cursor:pointer;">
                        <input type="checkbox" name="zachowaj_naglowek" value="1" {{ 'checked' if sticky_zachowaj else '' }} style="width:auto; margin:0;">
                        Zachowaj nr zlecenia, klienta, oddział i MHD przy dodawaniu kolejnego osobnego wpisu
                    </label>
                    <div style="display:flex; gap:8px;">
                        <button type="button" onclick="wyczyscFormularzZlecenia()" class="btn-nav" style="background:#e2e8f0; color:#334155; padding:9px 14px;">Wyczyść pola</button>
                        <button type="submit" class="btn-nav btn-purple" style="padding:9px 18px;">💾 Dodaj zlecenie</button>
                    </div>
                </div>
            </form>
            <script>
                function wyczyscFormularzZlecenia() {
                    ['zlec_nr', 'zlec_klient', 'zlec_oddzial', 'zlec_indeks_w', 'zlec_ilosc_w', 'zlec_mhd'].forEach(id => {
                        const el = document.getElementById(id);
                        if (el) el.value = '';
                    });
                    const pr = document.getElementById('zlec_prio');
                    if (pr) pr.value = '0';
                    const st = document.getElementById('zlec_stol');
                    if (st) st.value = '';
                }
            </script>
        </div>

        <div class="sec-box">
            <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px; margin-bottom:8px;">
                <h3 style="margin:0;">🚛 Liczba miejsc paletowych wg daty wysyłki i przewoźnika ({{ wybrana_data }})</h3>
                <form method="GET" action="/kompletacja/raport-palety/{{ wybrana_data }}" style="display:flex; gap:6px; align-items:center; flex-wrap:wrap; margin:0;">
                    <select name="przewoznik" style="width:auto; margin:0; padding:6px 10px; font-weight:bold;">
                        <option value="WSZYSCY">Wszyscy operatorzy</option>
                        {% for pw in podsumowanie_wysylek %}
                        <option value="{{ pw.przewoznik }}">{{ pw.przewoznik }}</option>
                        {% endfor %}
                    </select>
                    <button type="submit" class="btn-nav btn-green" style="margin:0; padding:7px 14px;">📥 Pobierz Excel (Miejsca paletowe)</button>
                </form>
            </div>
            <p style="font-size:12.5px; color:#475569; margin-top:-4px; margin-bottom:10px;">
                <b>Palety jednorodne:</b> wyliczone z pełnej paletyzacji (kartony na warstwie × warstwy). <b>Palety MIX:</b> łączone wyłącznie w obrębie jednego zlecenia klienta (wysokość bloku = warstwy × wys. warstwy + nośnik 14,4 cm, limit <b>185 cm</b>, małe ilości &lt;50% warstwy łączone na 1 wspólnej warstwie).
            </p>
            {% if podsumowanie_wysylek %}
            <div style="overflow-x:auto;">
            <table>
                <thead>
                    <tr>
                        <th>Data wysyłki</th>
                        <th>Przewoźnik / Firma transportowa</th>
                        <th>Jednorodne</th>
                        <th>Palety MIX</th>
                        <th>Razem miejsc paletowych</th>
                        <th>Kartony łącznie</th>
                        <th>Brak danych (pal./wys.)</th>
                        <th>Szczegóły palet MIX i W na wysyłce</th>
                    </tr>
                </thead>
                <tbody>
                    {% for pw in podsumowanie_wysylek %}
                    <tr>
                        <td><b>{{ pw.data_wysylki }}</b></td>
                        <td><b>{{ pw.przewoznik }}</b></td>
                        <td><span class="badge b-green" style="font-size:12.5px;">{{ pw.miejsca_jednorodne }} pal.</span></td>
                        <td><span class="badge b-purple" style="font-size:12.5px;">{{ pw.miejsca_mix }} pal. MIX</span></td>
                        <td><span class="badge" style="background:#0f172a; color:#fff; font-size:13px;">{{ pw.miejsca_razem }} palet</span></td>
                        <td><b>{{ pw.kartony_razem }} kt</b></td>
                        <td>{% if pw.pozycje_brak_danych > 0 %}<span class="badge b-amber">{{ pw.pozycje_brak_danych }} poz.</span>{% else %}<span class="badge b-slate">0</span>{% endif %}</td>
                        <td style="font-size:11.5px;">
                            {% if pw.palety_mix_szczegoly %}
                            <div style="margin-bottom:6px; padding:5px 7px; background:#f5f3ff; border:1px solid #ddd6fe; border-radius:5px;">
                                <b>Rozpisane palety MIX ({{ pw.miejsca_mix }}):</b>
                                {% for pm in pw.palety_mix_szczegoly %}
                                <div style="margin-top:2px;">• Zlec. <b>{{ pm.nr_zlecenia }}</b> — MIX #{{ pm.nr_palety }} (<b>{{ pm.wysokosc_cm }} cm</b>): {{ pm.bloki | join(' | ') }}</div>
                                {% endfor %}
                            </div>
                            {% endif %}
                            {% for wl in pw.wyroby_lista %}
                                <div>• <b>{{ wl.indeks_w }}</b>: {{ wl.kartony }} kt → {% if wl.tryb_palety == 'TYLKO_JEDNORODNA' and wl.ma_paletyzacje %}<b>{{ wl.miejsca }} pal.</b> (jednorodna){% elif wl.tryb_palety == 'MOZNA_LACZYC' and wl.ma_wysokosc_mix %}<i>wliczono do palet MIX</i>{% elif wl.tryb_palety == 'MOZNA_LACZYC' %}<i>brak wys. warstwy / kart. na war.</i>{% else %}<i>brak paletyzacji</i>{% endif %}</div>
                            {% endfor %}
                        </td>
                    </tr>
                    {% endfor %}
                </tbody>
            </table>
            </div>
            {% else %}
            <p style="color:#64748b;">Brak danych wysyłkowych dla daty {{ wybrana_data }}.</p>
            {% endif %}
        </div>

        <div class="sec-box">
            <h3>📋 Lista zleceń — data wysyłki {{ wybrana_data }} ({{ zamowienia_dnia|length }})</h3>

            <form method="POST" action="/kompletacja/przypisz-grupowo" onsubmit="return przygotujPrzypisanieGrupowe(this)" style="background:#f5f3ff; border:1px solid #c4b5fd; border-radius:8px; padding:10px 14px; margin-bottom:10px; display:flex; gap:10px; align-items:center; flex-wrap:wrap;">
                <input type="hidden" name="data_powrotu" value="{{ wybrana_data }}">
                <input type="hidden" name="zam_ids" id="grupoweZamIds" value="">
                <span style="font-size:12.5px; font-weight:bold; color:#4c1d95;">☑️ Zaznaczono: <span id="licznikZaznaczonych">0</span></span>
                <button type="button" onclick="zaznaczWszystkieWidoczne(true)" class="btn-nav btn-outline-purple" style="padding:5px 10px; font-size:12px;">Zaznacz widoczne</button>
                <button type="button" onclick="zaznaczWszystkieWidoczne(false)" class="btn-nav" style="background:#e2e8f0; color:#334155; padding:5px 10px; font-size:12px;">Odznacz wszystkie</button>
                <select name="grupowy_stol_nr" style="width:auto; margin:0; padding:6px 10px; font-weight:bold;">
                    <option value="1">Przypisz do: Stół 1</option>
                    <option value="2">Przypisz do: Stół 2</option>
                    <option value="3">Przypisz do: Stół 3</option>
                    <option value="">Przypisz do: Brak stołu</option>
                </select>
                <input type="number" name="grupowy_priorytet" placeholder="Nowy priorytet (opcj.)" style="width:170px; margin:0; padding:6px 8px;">
                <button type="submit" class="btn-nav btn-purple" style="margin:0; padding:6px 14px;">💾 Zastosuj do zaznaczonych</button>
                <button type="submit" formaction="/kompletacja/usun-zlecenia-grupowo" onclick="return confirm('Usunąć wszystkie zaznaczone zlecenia?')" class="btn-nav btn-red" style="margin:0; padding:6px 14px;">🗑️ Usuń zaznaczone</button>
            </form>

            {% if zamowienia_dnia %}
            <div style="overflow-x:auto;">
            <table id="tabelaZlecenKomp">
                <thead>
                    <tr>
                        <th style="width:36px;"><input type="checkbox" id="chkAllHeader" onchange="zaznaczWszystkieWidoczne(this.checked)" style="width:auto; margin:0;"></th>
                        <th>ID zlecenia / Wysyłka<input type="text" id="fzId" class="filter-input" onkeyup="filtrujTabeleZlecen()" placeholder="Filtr..."></th>
                        <th>Klient / Oddział / Transport<input type="text" id="fzKlient" class="filter-input" onkeyup="filtrujTabeleZlecen()" placeholder="Filtr..."></th>
                        <th>Wyrób W / Opis<input type="text" id="fzW" class="filter-input" onkeyup="filtrujTabeleZlecen()" placeholder="Filtr..."></th>
                        <th>Składniki L<input type="text" id="fzL" class="filter-input" onkeyup="filtrujTabeleZlecen()" placeholder="Filtr..."></th>
                        <th>Ilość (Spak. / Zam.)<input type="text" id="fzIlosc" class="filter-input" onkeyup="filtrujTabeleZlecen()" placeholder="Filtr..."></th>
                        <th>Miejsca paletowe<input type="text" id="fzPal" class="filter-input" onkeyup="filtrujTabeleZlecen()" placeholder="Filtr..."></th>
                        <th>Priorytet<input type="text" id="fzPrio" class="filter-input" onkeyup="filtrujTabeleZlecen()" placeholder="Filtr..."></th>
                        <th>Min. MHD<input type="text" id="fzMhd" class="filter-input" onkeyup="filtrujTabeleZlecen()" placeholder="Filtr..."></th>
                        <th>Status<input type="text" id="fzStatus" class="filter-input" onkeyup="filtrujTabeleZlecen()" placeholder="Filtr..."></th>
                        <th>Przypisany stół<input type="text" id="fzStol" class="filter-input" onkeyup="filtrujTabeleZlecen()" placeholder="Filtr..."></th>
                        <th>Akcja</th>
                    </tr>
                </thead>
                <tbody>
                    {% for z in zamowienia_dnia %}
                    {% set luzy_w = luzy_dla_w_map.get(z.indeks_w, []) %}
                    {% set l_texts = luzy_w | map(attribute='indeks_luzu') | join(', ') %}
                    {% set mp = miejsca_po_zam_id.get(z.id) %}
                    {% set pal_txt = ((mp.miejsca|string ~ ' pal.') if (mp and mp.kategoria == 'jednorodna') else ('MIX' if (mp and mp.kategoria == 'mix_paletowy') else 'Brak')) %}
                    <tr class="zlec-row"
                        data-id="{{ z.nr_zlecenia or '-' }} {{ z.data_zlecenia }}"
                        data-klient="{{ z.klient }} {{ z.oddzial_klienta or '' }} {{ z.firma_transportowa or '' }}"
                        data-w="{{ z.indeks_w }} {{ z.nazwa_w }}"
                        data-l="{{ l_texts }}"
                        data-ilosc="{{ z.ilosc_spakowana }} / {{ z.ilosc_w }} {{ z.jm }}"
                        data-pal="{{ pal_txt }}"
                        data-prio="{{ (z.priorytet or 0) }}"
                        data-mhd="{{ z.data_minimalna or '-' }}"
                        data-status="{{ z.status }}"
                        data-stol="{{ 'Stół ' + z.stol_nr if z.stol_nr else 'Brak' }}">
                        <td><input type="checkbox" class="zlec-chk" value="{{ z.id }}" onchange="aktualizujLicznikZaznaczonych()" style="width:auto; margin:0;"></td>
                        <td><b>{{ z.nr_zlecenia or '-' }}</b><br><span style="font-size:11px; color:#64748b;">Wysyłka: {{ z.data_zlecenia }}</span></td>
                        <td><b>{{ z.klient }}</b><br><span style="font-size:11px; color:#64748b;">{{ z.oddzial_klienta or '-' }}{% if z.firma_transportowa %} • {{ z.firma_transportowa }}{% endif %}</span></td>
                        <td><b>{{ z.indeks_w }}</b><br><span style="font-size:12px;">{{ z.nazwa_w }}</span></td>
                        <td style="font-size:11.5px;">
                            {% for lw in luzy_w %}
                                <div>• <b>{{ lw.indeks_luzu }}</b> (×{{ lw.ilosc_na_w }})</div>
                            {% else %}
                                <span style="color:#94a3b8;">Brak L</span>
                            {% endfor %}
                        </td>
                        <td><b>{{ z.ilosc_spakowana }} / {{ z.ilosc_w }} {{ z.jm }}</b></td>
                        <td>
                            {% if mp and mp.kategoria == 'jednorodna' %}
                                <span class="badge b-green">{{ mp.miejsca }} pal.</span>
                                <div style="font-size:11px; color:#64748b;">({{ mp.kartony }} kt)</div>
                            {% elif mp and mp.kategoria == 'mix_paletowy' %}
                                <span class="badge b-amber">MIX</span>
                                <div style="font-size:11px; color:#64748b;">({{ mp.kartony }} kt)</div>
                            {% else %}
                                <span class="badge b-slate">Brak paletyzacji</span>
                            {% endif %}
                        </td>
                        <td>
                            <form method="POST" action="/kompletacja/ustaw-priorytet" style="display:flex; gap:4px; align-items:center; margin:0;">
                                <input type="hidden" name="zamowienie_id" value="{{ z.id }}">
                                <input type="hidden" name="data_powrotu" value="{{ wybrana_data }}">
                                <input type="number" name="priorytet" value="{{ (z.priorytet or 0) }}" style="width:62px; margin:0; padding:4px 6px; font-weight:bold;">
                                <button type="submit" class="btn-nav btn-outline-purple" style="padding:4px 7px; font-size:11px;">OK</button>
                            </form>
                        </td>
                        <td>{{ z.data_minimalna or '-' }}</td>
                        <td><span class="badge {{ 'b-green' if z.status == 'ZAKONCZONE' else ('b-purple' if z.stol_nr else 'b-amber') }}">{{ z.status }}</span></td>
                        <td>
                            <form method="POST" action="/kompletacja/przypisz-stol" style="display:flex; gap:6px; align-items:center; margin:0;">
                                <input type="hidden" name="zamowienie_id" value="{{ z.id }}">
                                <input type="hidden" name="data_powrotu" value="{{ wybrana_data }}">
                                <select name="stol_nr" onchange="this.form.submit()" style="margin:0; padding:5px 8px; font-weight:bold;">
                                    <option value="" {{ 'selected' if not z.stol_nr else '' }}>-- Brak --</option>
                                    <option value="1" {{ 'selected' if z.stol_nr == '1' else '' }}>Stół 1</option>
                                    <option value="2" {{ 'selected' if z.stol_nr == '2' else '' }}>Stół 2</option>
                                    <option value="3" {{ 'selected' if z.stol_nr == '3' else '' }}>Stół 3</option>
                                </select>
                            </form>
                        </td>
                        <td>
                            <a href="/kompletacja/usun-zlecenie/{{ z.id }}?data={{ wybrana_data }}" style="color:#dc2626; font-weight:bold; text-decoration:none;" onclick="return confirm('Usunąć zlecenie?')">[Usuń]</a>
                        </td>
                    </tr>
                    {% endfor %}
                </tbody>
            </table>
            </div>
            {% else %}
            <p style="color:#64748b;">Brak zleceń dla daty {{ wybrana_data }}.</p>
            {% endif %}
        </div>

        <script>
            function filtrujTabeleZlecen() {
                const fId = (document.getElementById('fzId')?.value || '').toLowerCase();
                const fKl = (document.getElementById('fzKlient')?.value || '').toLowerCase();
                const fW  = (document.getElementById('fzW')?.value || '').toLowerCase();
                const fL  = (document.getElementById('fzL')?.value || '').toLowerCase();
                const fIl = (document.getElementById('fzIlosc')?.value || '').toLowerCase();
                const fPa = (document.getElementById('fzPal')?.value || '').toLowerCase();
                const fPr = (document.getElementById('fzPrio')?.value || '').toLowerCase();
                const fMh = (document.getElementById('fzMhd')?.value || '').toLowerCase();
                const fSt = (document.getElementById('fzStatus')?.value || '').toLowerCase();
                const fSo = (document.getElementById('fzStol')?.value || '').toLowerCase();

                document.querySelectorAll('#tabelaZlecenKomp tbody tr.zlec-row').forEach(row => {
                    const ok =
                        (row.getAttribute('data-id') || '').toLowerCase().includes(fId) &&
                        (row.getAttribute('data-klient') || '').toLowerCase().includes(fKl) &&
                        (row.getAttribute('data-w') || '').toLowerCase().includes(fW) &&
                        (row.getAttribute('data-l') || '').toLowerCase().includes(fL) &&
                        (row.getAttribute('data-ilosc') || '').toLowerCase().includes(fIl) &&
                        (row.getAttribute('data-pal') || '').toLowerCase().includes(fPa) &&
                        (row.getAttribute('data-prio') || '').toLowerCase().includes(fPr) &&
                        (row.getAttribute('data-mhd') || '').toLowerCase().includes(fMh) &&
                        (row.getAttribute('data-status') || '').toLowerCase().includes(fSt) &&
                        (row.getAttribute('data-stol') || '').toLowerCase().includes(fSo);
                    row.style.display = ok ? '' : 'none';
                });
            }

            function aktualizujLicznikZaznaczonych() {
                const cnt = document.querySelectorAll('#tabelaZlecenKomp tbody tr.zlec-row input.zlec-chk:checked').length;
                const el = document.getElementById('licznikZaznaczonych');
                if (el) el.textContent = cnt;
            }

            function zaznaczWszystkieWidoczne(state) {
                document.querySelectorAll('#tabelaZlecenKomp tbody tr.zlec-row').forEach(row => {
                    if (row.style.display !== 'none') {
                        const chk = row.querySelector('input.zlec-chk');
                        if (chk) chk.checked = state;
                    }
                });
                aktualizujLicznikZaznaczonych();
            }

            function przygotujPrzypisanieGrupowe(formEl) {
                const selected = Array.from(document.querySelectorAll('#tabelaZlecenKomp tbody tr.zlec-row input.zlec-chk:checked')).map(c => c.value);
                if (!selected.length) {
                    alert('Zaznacz przynajmniej jedno zlecenie.');
                    return false;
                }
                formEl.querySelector('input[name="zam_ids"]').value = selected.join(',');
                return true;
            }
        </script>

    {% elif aktywna_karta == 'katalog' %}
        <div class="sec-box">
            <h3>➕ Dodaj lub zaktualizuj wyrób gotowy (W)</h3>
            <form method="POST" action="/kompletacja/zapisz-w" class="row">
                <input type="hidden" name="data_powrotu" value="{{ wybrana_data }}">
                <div><label>Indeks W:</label><input type="text" name="indeks_w" placeholder="np. WWRA-0400-0018" required></div>
                <div style="flex:2;"><label>Nazwa wyrobu W:</label><input type="text" name="nazwa_w" placeholder="Nazwa wyrobu gotowego" required></div>
                <div><label>j.m.:</label><input type="text" name="jm" value="szt."></div>
                <div><label>Domyślny indeks luzu (L):</label><input type="text" name="indeks_luzu" list="dl_luzy_katalog" placeholder="np. LWRA-0400-0032"></div>
                <div style="flex:0 0 auto;"><button type="submit" class="btn-nav btn-purple" style="padding:9px 16px;">💾 Zapisz W</button></div>
            </form>
        </div>

        <datalist id="dl_luzy_katalog">
            {% for lz in magazyn_luzy %}
            <option value="{{ lz.indeks_luzu }}">{{ lz.indeks_luzu }} — {{ lz.nazwa_luzu }}</option>
            {% endfor %}
        </datalist>

        {% if edytowany_w %}
        <div class="editor-panel">
            <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px;">
                <h3 style="margin:0; color:#4c1d95;">✏️ Edycja wyrobu W: {{ edytowany_w.indeks_w }}</h3>
                <a href="/kompletacja?tab=katalog&data={{ wybrana_data }}" class="btn-nav" style="background:#e2e8f0; color:#334155;">✖ Zamknij edycję</a>
            </div>
            <form method="POST" action="/kompletacja/zapisz-edycje-w">
                <input type="hidden" name="data_powrotu" value="{{ wybrana_data }}">
                <input type="hidden" name="indeks_w" value="{{ edytowany_w.indeks_w }}">

                <div class="editor-grid">
                    <div class="sub-card">
                        <h4>📦 Paletyzacja i opakowania zbiorcze</h4>
                        <div class="row">
                            <div><label>Nazwa W:</label><input type="text" name="nazwa_w" value="{{ edytowany_w.nazwa_w }}" required></div>
                            <div><label>j.m.:</label><input type="text" name="jm" value="{{ edytowany_w.jm or 'szt.' }}"></div>
                        </div>
                        <div class="row">
                            <div><label>Kartony na warstwie:</label><input type="number" id="inp_kartony_na_warstwie" name="kartony_na_warstwie" min="0" value="{{ edytowany_w.kartony_na_warstwie or 0 }}" oninput="przeliczPalete()"></div>
                            <div><label>Liczba warstw:</label><input type="number" id="inp_ilosc_warstw" name="ilosc_warstw" min="0" value="{{ edytowany_w.ilosc_warstw or 0 }}" oninput="przeliczPalete()"></div>
                            <div><label>Sztuk luzu w kartonie:</label><input type="number" id="inp_ilosc_luzu_w_kartonie" name="ilosc_luzu_w_kartonie" min="1" value="{{ edytowany_w.ilosc_luzu_w_kartonie or 1 }}" oninput="przeliczPalete()"></div>
                        </div>
                        <div class="row">
                            <div><label>Wysokość warstwy (cm):</label><input type="text" name="wysokosc_warstwy_cm" value="{{ edytowany_w.wysokosc_warstwy_cm or 0 }}"></div>
                            <div><label>Maks. na palecie (wylicz.):</label><input type="text" id="out_maks_paleta" readonly></div>
                        </div>
                        <div class="row">
                            <div>
                                <label>Karton zbiorczy (OKAR):</label>
                                <input type="text" name="karton_okar" list="dl_kartony_okar" value="{{ edytowany_w.karton_okar or '' }}" placeholder="np. OKAR-0000-0279">
                                <datalist id="dl_kartony_okar">{% for k_o in sugerowane_kartony %}<option value="{{ k_o }}">{% endfor %}</datalist>
                            </div>
                            <div>
                                <label>Wieczko (OKAW):</label>
                                <input type="text" name="wieczko_okaw" list="dl_wieczka_okaw" value="{{ edytowany_w.wieczko_okaw or '' }}" placeholder="np. brak lub OKAW-...">
                                <datalist id="dl_wieczka_okaw">{% for w_o in sugerowane_wieczka %}<option value="{{ w_o }}">{% endfor %}</datalist>
                            </div>
                        </div>
                        <label>Typ palety:</label>
                        {% set cur_pal = edytowany_w.typ_palety or 'EUR' %}
                        <div class="pal-pills">
                            {% for tp_val in ['EUR', 'CHEP', 'Inna'] %}
                            <label class="pal-pill {{ 'active' if cur_pal == tp_val else '' }}" onclick="wybierzTypPalety('{{ tp_val }}')">
                                <input type="radio" name="typ_palety" value="{{ tp_val }}" {{ 'checked' if cur_pal == tp_val else '' }}>{{ tp_val }}
                            </label>
                            {% endfor %}
                        </div>
                        <div class="row">
                            <div>
                                <label>Tryb palety:</label>
                                <select name="tryb_palety">
                                    <option value="TYLKO_JEDNORODNA" {{ 'selected' if (edytowany_w.tryb_palety or 'TYLKO_JEDNORODNA') == 'TYLKO_JEDNORODNA' else '' }}>Tylko jednorodna</option>
                                    <option value="MOZNA_LACZYC" {{ 'selected' if edytowany_w.tryb_palety == 'MOZNA_LACZYC' else '' }}>Można łączyć (MIX — Stół 3)</option>
                                </select>
                            </div>
                            <div>
                                <label>Rodzaj kompletacji:</label>
                                <select name="rodzaj_kompletacji">
                                    <option value="JEDNORODNE" {{ 'selected' if (edytowany_w.rodzaj_kompletacji or 'JEDNORODNE') == 'JEDNORODNE' else '' }}>JEDNORODNE</option>
                                    <option value="MIX_LUZOW" {{ 'selected' if edytowany_w.rodzaj_kompletacji == 'MIX_LUZOW' else '' }}>MIX_LUZOW</option>
                                </select>
                            </div>
                        </div>
                    </div>

                    <div class="sub-card">
                        <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:8px;">
                            <h4 style="margin:0; border:none; padding:0;">🔗 Składniki luzu (L) dla {{ edytowany_w.indeks_w }}</h4>
                            <button type="button" onclick="dodajWierszLuzu()" class="btn-nav btn-outline-purple" style="padding:5px 10px; font-size:12px;">+ Dodaj luz (L)</button>
                        </div>
                        <table>
                            <thead>
                                <tr><th>Indeks L</th><th>Nazwa L</th><th>Ilość / 1 W</th><th>j.m.</th><th>Akcja</th></tr>
                            </thead>
                            <tbody id="luzyWBody">
                                {% for lw in edytowane_luzy_w %}
                                <tr>
                                    <td><input type="text" name="l_indeks[]" list="dl_luzy_katalog" value="{{ lw.indeks_luzu }}" required style="margin-top:0;"></td>
                                    <td><input type="text" name="l_nazwa[]" value="{{ lw.nazwa_luzu or '' }}" style="margin-top:0;"></td>
                                    <td><input type="number" name="l_ilosc_na_w[]" value="{{ lw.ilosc_na_w or 1 }}" min="1" required style="width:80px; margin-top:0;"></td>
                                    <td><input type="text" name="l_jm[]" value="{{ lw.jm or 'szt.' }}" style="width:60px; margin-top:0;"></td>
                                    <td><button type="button" onclick="this.closest('tr').remove()" style="background:#fee2e2; color:#b91c1c; border:none; padding:5px 9px; border-radius:5px; font-weight:bold; cursor:pointer;">🗑️ Usuń</button></td>
                                </tr>
                                {% endfor %}
                            </tbody>
                        </table>
                    </div>
                </div>

                <div style="display:flex; justify-content:flex-end; margin-top:14px;">
                    <button type="submit" class="btn-nav btn-green" style="padding:11px 22px; font-size:14px;">💾 Zapisz paletyzację i skład L</button>
                </div>
            </form>
        </div>
        {% endif %}

        <div class="sec-box">
            <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px; margin-bottom:10px;">
                <h3 style="margin:0;">📚 Katalog wyrobów W ({{ katalog_w|length }})</h3>
                <input type="text" id="filtrKatalogW" onkeyup="filtrujKatalogW()" placeholder="🔍 Filtruj: indeks W, nazwa, L, karton, typ palety..." style="max-width:360px; margin:0;">
            </div>
            <div style="overflow-x:auto;">
            <table id="tabelaKatalogW">
                <thead>
                    <tr>
                        <th>Indeks W</th>
                        <th>Nazwa wyrobu W</th>
                        <th>Składniki L</th>
                        <th>Paletyzacja (kt/war. × war.)</th>
                        <th>Wys. war.</th>
                        <th>OKAR / OKAW</th>
                        <th>Paleta / Tryb</th>
                        <th>Akcja</th>
                    </tr>
                </thead>
                <tbody>
                    {% for kw in katalog_w %}
                    {% set luzy_p = luzy_dla_w_map.get(kw.indeks_w, []) %}
                    {% set l_str = luzy_p | map(attribute='indeks_luzu') | join(', ') %}
                    <tr class="kat-w-row {{ 'selected-row' if edytowany_w and edytowany_w.indeks_w == kw.indeks_w else '' }}"
                        data-search="{{ kw.indeks_w }} {{ kw.nazwa_w }} {{ l_str }} {{ kw.karton_okar or '' }} {{ kw.wieczko_okaw or '' }} {{ kw.typ_palety or '' }} {{ kw.tryb_palety or '' }}">
                        <td><b>{{ kw.indeks_w }}</b></td>
                        <td>{{ kw.nazwa_w }}</td>
                        <td style="font-size:12px;">
                            {% for lp in luzy_p %}
                                <div>• <b>{{ lp.indeks_luzu }}</b> (×{{ lp.ilosc_na_w }} {{ lp.jm }})</div>
                            {% else %}
                                <span style="color:#94a3b8;">-</span>
                            {% endfor %}
                        </td>
                        <td><b>{{ kw.kartony_na_warstwie or 0 }}</b> kt/war. × <b>{{ kw.ilosc_warstw or 0 }}</b> war.</td>
                        <td>{{ kw.wysokosc_warstwy_cm or 0 }} cm</td>
                        <td style="font-size:12px;">OKAR: <b>{{ kw.karton_okar or '-' }}</b><br>OKAW: <b>{{ kw.wieczko_okaw or '-' }}</b></td>
                        <td style="font-size:12px;"><span class="badge b-purple">{{ kw.typ_palety or 'EUR' }}</span><br><span style="color:#475569;">{{ kw.tryb_palety or 'TYLKO_JEDNORODNA' }}</span></td>
                        <td>
                            <a href="/kompletacja?tab=katalog&data={{ wybrana_data }}&edit_w={{ kw.indeks_w }}" class="btn-nav btn-outline-purple" style="padding:5px 10px; font-size:12px;">✏️ Edytuj</a>
                        </td>
                    </tr>
                    {% endfor %}
                </tbody>
            </table>
            </div>
        </div>

        <script>
            function filtrujKatalogW() {
                const q = (document.getElementById('filtrKatalogW')?.value || '').toLowerCase().trim();
                document.querySelectorAll('#tabelaKatalogW tbody tr.kat-w-row').forEach(row => {
                    const txt = (row.getAttribute('data-search') || '').toLowerCase();
                    row.style.display = txt.includes(q) ? '' : 'none';
                });
            }
        </script>
    {% elif aktywna_karta == 'wozek' %}
        {% set tryb_wozek = request.args.get('proc') or session.get('wozek_proc') or 'odlozenie' %}
        <datalist id="dl_luzy_katalog">
            {% for lz in magazyn_luzy %}
            <option value="{{ lz.indeks_luzu }}">{{ lz.indeks_luzu }} — {{ lz.nazwa_luzu }}</option>
            {% endfor %}
        </datalist>
        <div class="sec-box" style="background:#f5f3ff; border:2px solid #7c3aed;">
            <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px;">
                <div>
                    <h3 style="margin:0; color:#4c1d95;">🚜 Widok Wózkowego — Przesunięcia i Lokalizacje WG</h3>
                    <p style="font-size:12.5px; color:#475569; margin:4px 0 0 0;">
                        Wybierz proces z listy i skanuj QR nośnika oraz lokalizację <b>WG-R[1-4]-&lt;przęsło&gt;-&lt;000|001&gt;-&lt;A|B|C&gt;</b> lub <b>WG-BUFOR</b>.
                    </p>
                </div>
                <div style="display:flex; gap:8px; flex-wrap:wrap; align-items:center;">
                    <label for="wozek_proc_select" style="margin:0; font-size:12.5px; color:#4c1d95;">Proces:</label>
                    <select id="wozek_proc_select" onchange="zmienProcesWozka(this.value)" style="width:auto; min-width:240px; margin:0; font-weight:bold;">
                        <option value="odlozenie" {{ 'selected' if tryb_wozek != 'na_stol' else '' }}>📦 Odłożenie / Przesunięcie na WG</option>
                        <option value="na_stol" {{ 'selected' if tryb_wozek == 'na_stol' else '' }}>🪑 Podstawienie / Pobranie na Stół</option>
                    </select>
                </div>
            </div>
        </div>

        <div id="panel_wozek_odlozenie" class="sub-card" style="{{ 'display:none;' if tryb_wozek == 'na_stol' else '' }}">
            <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:8px; margin-bottom:8px;">
                <h4 style="margin:0; border:none; padding:0;">📦 Przyjęcie / Odłożenie / Przesunięcie nośnika na WG</h4>
                <div style="display:flex; gap:6px; flex-wrap:wrap;">
                    <button type="button" class="btn-nav btn-purple" style="padding:5px 10px; font-size:12px;" onclick="otworzSkanerKamery('wozek_qr_input', '📷 Skanuj QR nośnika', (v)=>{ parsujQrWozek(v); })">📷 QR nośnika</button>
                    <button type="button" class="btn-nav btn-blue" style="padding:5px 10px; font-size:12px;" onclick="otworzSkanerKamery('wozek_lok_input', '📷 Skanuj lokalizację WG', null)">📷 Lokalizacja</button>
                </div>
            </div>
            <form method="POST" action="/kompletacja/wozek/ruch">
                <input type="hidden" name="data_powrotu" value="{{ wybrana_data }}">
                <div class="row">
                    <div>
                        <label>Kod nośnika / QR (z etykiety):</label>
                        <input type="text" id="wozek_qr_input" name="kod_nosnika" placeholder="Skanuj QR lub wpisz ID..." onchange="parsujQrWozek(this.value)">
                    </div>
                    <div>
                        <label>Typ ruchu:</label>
                        <select name="typ_ruchu">
                            <option value="ODLOZENIE">Odłożenie na WG</option>
                            <option value="PRZESUNIECIE">Przesunięcie między lokalizacjami</option>
                            <option value="PRZYJECIE_RECZNIE">Przyjęcie ręczne (nowy nośnik)</option>
                        </select>
                    </div>
                </div>
                <div class="row">
                    <div>
                        <label>Indeks luzu (L):</label>
                        <input type="text" id="wozek_l_input" name="indeks_luzu" list="dl_luzy_katalog" placeholder="np. LWRA-0400-0031">
                    </div>
                    <div>
                        <label>Ilość (szt.):</label>
                        <input type="number" id="wozek_qty_input" name="ilosc" min="0" value="0">
                    </div>
                    <div>
                        <label>Data MHD:</label>
                        <input type="date" id="wozek_mhd_input" name="data_przydatnosci">
                    </div>
                    <div>
                        <label>Partia:</label>
                        <input type="text" id="wozek_partia_input" name="numer_partii" placeholder="Nr partii...">
                    </div>
                </div>

                <div style="background:#f8fafc; border:1px solid #cbd5e1; border-radius:8px; padding:10px; margin-top:10px;">
                    <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:6px;">
                        <b style="font-size:12.5px; color:#1e293b;">📍 Lokalizacja docelowa WG (skanuj QR / wpisz):</b>
                        <button type="button" onclick="ustawBuforWG()" class="btn-nav" style="background:#fef3c7; color:#92400e; border:1px solid #f59e0b; padding:4px 10px; font-size:12px;">⚠️ Awaryjnie: WG-BUFOR</button>
                    </div>
                    <input type="text" id="wozek_lok_input" name="lokalizacja_do" placeholder="Zeskanuj QR lokalizacji lub wpisz np. WG-R2-003-000-A..." required autofocus style="margin-top:6px; font-weight:bold;">
                    <details style="margin-top:8px;">
                        <summary style="cursor:pointer; font-size:12px; color:#475569; font-weight:bold;">➕ Opcjonalnie: wybierz lokalizację z listy (Rząd / Przęsło / Poziom / Miejsce)</summary>
                        <div class="row" style="margin-top:6px;">
                            <div>
                                <label>Rząd:</label>
                                <select id="wg_rzad" onchange="aktualizujKreatorWG()">
                                    <option value="R1">R1</option><option value="R2">R2</option><option value="R3">R3</option><option value="R4" selected>R4</option>
                                </select>
                            </div>
                            <div>
                                <label>Przęsło:</label>
                                <select id="wg_przeslo" onchange="aktualizujKreatorWG()"></select>
                            </div>
                            <div>
                                <label>Poziom:</label>
                                <select id="wg_poziom" onchange="aktualizujKreatorWG()">
                                    <option value="000" selected>000 (podłoga)</option>
                                    <option value="001">001 (1. piętro)</option>
                                </select>
                            </div>
                            <div>
                                <label>Miejsce:</label>
                                <select id="wg_miejsce" onchange="aktualizujKreatorWG()"></select>
                            </div>
                        </div>
                    </details>
                </div>

                <button type="submit" class="btn-nav btn-green" style="width:100%; justify-content:center; padding:12px; margin-top:12px; font-size:15px;">✅ Zapisz odłożenie / przesunięcie na WG</button>
            </form>
        </div>

        <div id="panel_wozek_na_stol" class="sub-card" style="{{ 'display:none;' if tryb_wozek != 'na_stol' else '' }}">
            <h4>🪑 Podstawienie / Pobranie na Stół (z blokadą złego L + przycisk lidera)</h4>
            <form method="POST" action="/kompletacja/wozek/na-stol">
                <input type="hidden" name="data_powrotu" value="{{ wybrana_data }}">
                <div class="row">
                    <div>
                        <label>Kod nośnika (z aktywnego stanu):</label>
                        <input type="text" name="kod_nosnika" list="dl_nosniki_aktywne" placeholder="Skanuj lub wybierz nośnik...">
                    </div>
                    <div>
                        <label>Lub indeks luzu (L):</label>
                        <input type="text" name="indeks_luzu" list="dl_luzy_katalog" placeholder="np. LWRA-0400-0031">
                    </div>
                </div>
                <div class="row">
                    <div>
                        <label>Stół docelowy:</label>
                        <select name="stol_nr" required>
                            <option value="1">Stół 1</option>
                            <option value="2">Stół 2</option>
                            <option value="3">Stół 3 (MIX)</option>
                        </select>
                    </div>
                    <div>
                        <label>Ilość pobierana (szt.):</label>
                        <input type="number" name="ilosc_pobrana" min="1" value="1" required>
                    </div>
                </div>
                <div style="background:#fff7ed; border:1px solid #fed7aa; border-radius:8px; padding:10px; margin-top:10px;">
                    <label style="margin-top:0; color:#9a3412;">👑 Powód wymuszenia (wymagane tylko przy przycisku lidera):</label>
                    <input type="text" name="powod_wymuszenia" placeholder="np. Zatwierdzony zamiennik L przez lidera...">
                    <div style="display:flex; gap:8px; flex-wrap:wrap; margin-top:10px;">
                        <button type="submit" name="akcja_lidera" value="0" class="btn-nav btn-purple" style="flex:1; justify-content:center; padding:12px;">🚚 Pobierz na stół (walidacja L)</button>
                        <button type="submit" name="akcja_lidera" value="1" class="btn-nav" style="background:#dc2626; color:#fff; padding:12px 14px;" onclick="return confirm('Wymusić podstawienie niezgodnego L jako lider?')">👑 Wymuś (Lider)</button>
                    </div>
                </div>
            </form>
            <div style="font-size:11.5px; color:#64748b; margin-top:8px;">
                ℹ️ Jeśli nośnik nie ma kodu/stanu (starszy obieg), kompletacja nie jest blokowana — na stole operator wpisze partię i MHD ręcznie.
            </div>
        </div>

        <datalist id="dl_nosniki_aktywne">
            {% for n in nosniki_aktywne %}
            <option value="{{ n.kod_nosnika }}">{{ n.indeks_luzu }} | {{ n.lokalizacja }} | {{ n.ilosc_biezaca }} szt.</option>
            {% endfor %}
        </datalist>

        <details class="sec-box" style="margin-top:16px;">
            <summary style="cursor:pointer; font-weight:bold; color:#4c1d95;">📍 Aktywne nośniki i lokalizacje WG ({{ nosniki_aktywne|length }})</summary>
            <div style="overflow-x:auto; margin-top:10px;">
                <table>
                    <thead>
                        <tr><th>Kod nośnika</th><th>Indeks L</th><th>Nazwa</th><th>Ilość bieżąca</th><th>MHD</th><th>Partia</th><th>Lokalizacja WG</th><th>Akcja</th></tr>
                    </thead>
                    <tbody>
                        {% for n in nosniki_aktywne %}
                        <tr>
                            <td><b>{{ n.kod_nosnika }}</b></td>
                            <td><b>{{ n.indeks_luzu }}</b></td>
                            <td>{{ n.nazwa_luzu or '-' }}</td>
                            <td><b>{{ n.ilosc_biezaca }}</b> szt.</td>
                            <td>{{ n.data_przydatnosci or '-' }}</td>
                            <td>{{ n.numer_partii or '-' }}</td>
                            <td><span class="badge {{ 'b-amber' if n.lokalizacja == 'WG-BUFOR' else 'b-purple' }}">{{ n.lokalizacja }}</span></td>
                            <td><button type="button" class="btn-nav btn-outline-purple" style="padding:3px 8px; font-size:11px;" onclick="zmienProcesWozka('odlozenie'); document.getElementById('wozek_qr_input').value='{{ n.kod_nosnika }}'; parsujQrWozek('{{ n.kod_nosnika }}');">Wybierz</button></td>
                        </tr>
                        {% else %}
                        <tr><td colspan="8" style="text-align:center; color:#64748b;">Brak aktywnych nośników na WG.</td></tr>
                        {% endfor %}
                    </tbody>
                </table>
            </div>
        </details>

        <details class="sec-box">
            <summary style="cursor:pointer; font-weight:bold; color:#4c1d95;">📜 Ostatnie ruchy wózkowego ({{ ruchy_magazynowe|length }})</summary>
            <div style="overflow-x:auto; margin-top:10px;">
                <table>
                    <thead>
                        <tr><th>Godz.</th><th>Typ</th><th>Nośnik</th><th>Luz L</th><th>Ilość</th><th>Z</th><th>Do</th><th>Stół / W</th><th>Lider</th><th>Operator</th></tr>
                    </thead>
                    <tbody>
                        {% for r in ruchy_magazynowe %}
                        <tr>
                            <td>{{ r.godzina }}</td>
                            <td><b>{{ r.typ_ruchu }}</b></td>
                            <td>{{ r.kod_nosnika or '-' }}</td>
                            <td><b>{{ r.indeks_luzu }}</b></td>
                            <td>{{ r.ilosc }}</td>
                            <td>{{ r.lokalizacja_z or '-' }}</td>
                            <td><b>{{ r.lokalizacja_do or '-' }}</b></td>
                            <td>{% if r.stol_docelowy %}Stół {{ r.stol_docelowy }} ({{ r.indeks_w_docelowy }}){% else %}-{% endif %}</td>
                            <td>{% if r.wymuszono_lider %}<span class="badge b-amber">👑 {{ r.powod_wymuszenia or 'TAK' }}</span>{% else %}-{% endif %}</td>
                            <td>{{ r.operator }}</td>
                        </tr>
                        {% else %}
                        <tr><td colspan="10" style="text-align:center; color:#64748b;">Brak ruchów w tym dniu.</td></tr>
                        {% endfor %}
                    </tbody>
                </table>
            </div>
        </details>

        <script>
            const WG_MAX_PRZESLA = { R1: 9, R2: 6, R3: 7, R4: 8 };
            function zmienProcesWozka(proc) {
                const pOd = document.getElementById('panel_wozek_odlozenie');
                const pSt = document.getElementById('panel_wozek_na_stol');
                const sel = document.getElementById('wozek_proc_select');
                if (sel && sel.value !== proc) sel.value = proc;
                if (pOd) pOd.style.display = (proc === 'na_stol') ? 'none' : 'block';
                if (pSt) pSt.style.display = (proc === 'na_stol') ? 'block' : 'none';
                try { localStorage.setItem('wozek_proc_mode', proc); } catch (e) {}
            }
            function aktualizujKreatorWG() {
                const rz = document.getElementById('wg_rzad')?.value || 'R4';
                const prSel = document.getElementById('wg_przeslo');
                const poz = document.getElementById('wg_poziom')?.value || '000';
                const miSel = document.getElementById('wg_miejsce');
                const lokInp = document.getElementById('wozek_lok_input');
                if (!prSel || !miSel || !lokInp) return;

                const curPr = parseInt(prSel.value || '1', 10) || 1;
                const maxPr = WG_MAX_PRZESLA[rz] || 8;
                prSel.innerHTML = '';
                for (let i = 1; i <= maxPr; i++) {
                    const opt = document.createElement('option');
                    opt.value = String(i);
                    opt.textContent = String(i).padStart(3, '0');
                    if (i === Math.min(curPr, maxPr)) opt.selected = true;
                    prSel.appendChild(opt);
                }
                const prVal = parseInt(prSel.value || '1', 10) || 1;
                const allowed = ((rz === 'R1' || rz === 'R4') && prVal === 1) ? ['A', 'B'] : ['A', 'B', 'C'];
                const curMi = miSel.value || 'A';
                miSel.innerHTML = '';
                allowed.forEach(m => {
                    const opt = document.createElement('option');
                    opt.value = m;
                    opt.textContent = m;
                    if (m === curMi) opt.selected = true;
                    miSel.appendChild(opt);
                });
                const miVal = miSel.value || 'A';
                lokInp.value = `WG-${rz}-${String(prVal).padStart(3, '0')}-${poz}-${miVal}`;
            }
            function ustawBuforWG() {
                const lokInp = document.getElementById('wozek_lok_input');
                if (lokInp) lokInp.value = 'WG-BUFOR';
            }
            function parsujQrWozek(raw) {
                if (!raw || !raw.includes('=')) return;
                raw.split('|').forEach(part => {
                    const idx = part.indexOf('=');
                    if (idx < 0) return;
                    const k = part.slice(0, idx).trim().toUpperCase();
                    const v = part.slice(idx + 1).trim();
                    if (k === 'ID' && document.getElementById('wozek_qr_input')) document.getElementById('wozek_qr_input').value = v;
                    if (k === 'L' && document.getElementById('wozek_l_input')) document.getElementById('wozek_l_input').value = v;
                    if (k === 'Q' && document.getElementById('wozek_qty_input')) document.getElementById('wozek_qty_input').value = v;
                    if (k === 'MHD' && document.getElementById('wozek_mhd_input')) document.getElementById('wozek_mhd_input').value = v;
                    if (k === 'P' && document.getElementById('wozek_partia_input')) document.getElementById('wozek_partia_input').value = v;
                });
            }
            window.addEventListener('DOMContentLoaded', () => {
// Kreator WG aktualizuje pole tylko przy zmianie selektorów
                const urlParams = new URLSearchParams(window.location.search);
                if (!urlParams.get('proc')) {
                    try {
                        const saved = localStorage.getItem('wozek_proc_mode');
                        if (saved === 'na_stol' || saved === 'odlozenie') zmienProcesWozka(saved);
                    } catch (e) {}
                }
            });
        </script>

    {% endif %}
</div>
</body>
</html>
"""


@app.route('/set-lang/<lang_code>')
def set_lang(lang_code):
    if lang_code in T:
        session['lang'] = lang_code
    referer = request.headers.get('Referer')
    if referer:
        return redirect(referer)
    if session.get('modul') == 'produkcja':
        return redirect(url_for('produkcja_view'))
    if session.get('modul') == 'kompletacja':
        return redirect(url_for('kompletacja_view'))
    return redirect(url_for('index'))

@app.route('/login', methods=['GET', 'POST'])
def login():
    t, lang = get_lang_dict()
    wybrany_modul = request.form.get('modul', session.get('modul', 'koncowki'))
    if request.method == 'POST':
        username = (request.form.get('username') or '').strip()
        password = request.form.get('password') or ''
        modul = request.form.get('modul', 'koncowki')
        user_db = UzytkownikModel.query.filter_by(username=username, haslo=password).first()
        if not user_db:
            return render_template_string(LOGIN_TEMPLATE, t=t, lang=lang, wybrany_modul=modul, error="Nieprawidłowy login lub hasło!")
        dostep_lista = json.loads(user_db.dostep)
        if not czy_ma_dostep_do_modulu(dostep_lista, user_db.rola, modul):
            if modul == "produkcja":
                nazwa_m = t["mod_produkcja_nazwa"]
            elif modul == "kompletacja":
                nazwa_m = t["mod_kompletacja_nazwa"]
            else:
                nazwa_m = t["mod_koncowki_nazwa"]
            return render_template_string(LOGIN_TEMPLATE, t=t, lang=lang, wybrany_modul=modul, error=f"{t['brak_dostepu']} ({nazwa_m})")
        zachowany_lang = session.get('lang', lang)
        session.clear()
        session['lang'] = zachowany_lang
        session['user'] = user_db.username
        session['rola'] = user_db.rola
        session['pelna_nazwa'] = user_db.pelna_nazwa
        session['dostep'] = dostep_lista
        session['modul'] = modul
        if modul == 'produkcja':
            return redirect(url_for('produkcja_view'))
        if user_db.rola == 'wozkowy' or 'wozek_only' in dostep_lista:
            session['modul'] = 'kompletacja'
            session['wozkowy_kiosk'] = True
            return redirect(url_for('kompletacja_view', tab='wozek'))
        if modul == 'kompletacja':
            return redirect(url_for('kompletacja_view'))
        return redirect(url_for('index'))
    return render_template_string(LOGIN_TEMPLATE, t=t, lang=lang, wybrany_modul=wybrany_modul, error=None)

@app.route('/przelacz-modul/<modul>')
def przelacz_modul(modul):
    if 'user' not in session:
        return redirect(url_for('login'))
    if modul not in ['koncowki', 'produkcja', 'kompletacja']:
        return redirect(url_for('index'))
    dostep_lista = session.get('dostep', [])
    rola = session.get('rola')
    if not czy_ma_dostep_do_modulu(dostep_lista, rola, modul):
        return "Brak uprawnień do tego modułu!", 403
    session['modul'] = modul
    if modul == 'produkcja':
        return redirect(url_for('produkcja_view'))
    if modul == 'kompletacja':
        return redirect(url_for('kompletacja_view'))
    target_linia = request.args.get('linia')
    if target_linia:
        session['aktywna_linia'] = target_linia
        return redirect(url_for('index', linia=target_linia))
    return redirect(url_for('index'))

@app.route('/logout')
def logout():
    zachowany_lang = session.get('lang', 'pl')
    session.clear()
    session['lang'] = zachowany_lang
    return redirect(url_for('login'))

@app.route('/produkcja')
def produkcja_view():
    if 'user' not in session:
        return redirect(url_for('login'))
    dostep_lista = session.get('dostep', [])
    rola = session.get('rola')
    if not czy_ma_dostep_do_modulu(dostep_lista, rola, 'produkcja'):
        return "Brak uprawnień do Modułu Produkcyjnego!", 403
    t, lang = get_lang_dict()
    session['modul'] = 'produkcja'
    wypr_zmiana_prod = session.get('wybrana_zmiana_prod')
    dzis = teraz_pl().strftime('%Y-%m-%d')
    wybrana_data = request.args.get('wybrana_data', dzis) if rola == 'admin' else dzis
    pracownicy_rows = PracownikQrModel.query.order_by(PracownikQrModel.kolejnosc.asc(), PracownikQrModel.emp_id.asc()).all()
    employees_dict = {
        p.emp_id: {"emp_id": p.emp_id, "imie_nazwisko": p.imie_nazwisko, "stanowisko": p.stanowisko or "", "kolejnosc": p.kolejnosc}
        for p in pracownicy_rows
    }
    produkty_baza, _ = pobierz_posortowane_produkty()
    plan_dzis_rows = sorted(PlanModel.query.filter_by(data=dzis).all(), key=lambda x: klucz_sortowania_kodu(x.kod))
    plan_dzis_lista = [{
        "kod": pl.kod,
        "nazwa": produkty_baza.get(pl.kod, {}).get("nazwa", "Nieznany"),
        "odbiorca": produkty_baza.get(pl.kod, {}).get("odbiorca", "-"),
        "plan_szt": int(pl.ilosc),
        "okub_oban": " / ".join([x for x in [produkty_baza.get(pl.kod, {}).get("okub"), produkty_baza.get(pl.kod, {}).get("oban_okan")] if x]),
        "ofol": " / ".join([x for x in [produkty_baza.get(pl.kod, {}).get("ofol_1"), produkty_baza.get(pl.kod, {}).get("ofol_2")] if x]),
        "oety": " / ".join([x for x in [produkty_baza.get(pl.kod, {}).get("oety_1"), produkty_baza.get(pl.kod, {}).get("oety_2")] if x]),
        "mhd_max": int(produkty_baza.get(pl.kod, {}).get("mhd_max") or 0)
    } for pl in plan_dzis_rows]
    snapshot = build_monitor_snapshot(wybrana_data, active_shift=wypr_zmiana_prod)
    uzytkownicy_baza_dict = {
        u.username: {"pelna_nazwa": u.pelna_nazwa, "rola": u.rola, "dostep": json.loads(u.dostep)}
        for u in UzytkownikModel.query.all()
    }
    return render_template_string(
        PRODUKCJA_MODULE_TEMPLATE, t=t, lang=lang, pelna_nazwa=session.get('pelna_nazwa'),
        role=rola, dostep=dostep_lista,
        can_access_koncowki=czy_ma_dostep_do_modulu(dostep_lista, rola, 'koncowki'),
        can_access_kompletacja=czy_ma_dostep_do_modulu(dostep_lista, rola, 'kompletacja'),
        wypr_zmiana_prod=wypr_zmiana_prod, employees_json=json.dumps(employees_dict),
        initial_snapshot_json=json.dumps(snapshot), plan_dzis_lista=plan_dzis_lista,
        plan_dzis_lista_json=json.dumps(plan_dzis_lista), plan_data_dzis=dzis,
        uzytkownicy_baza=uzytkownicy_baza_dict
    )

@app.route('/api/produkcja/linia-plan', methods=['POST'])
def api_produkcja_linia_plan():
    if 'user' not in session:
        return jsonify({"error": "Brak sesji"}), 401
    try:
        payload = request.get_json(silent=True) or {}
        line_id = int(payload.get('lineId', 0))
        if line_id not in [1, 2, 3, 4, 5, 6]:
            return jsonify({"error": "Nieprawidłowy numer linii"}), 400
        now_dt = teraz_pl()
        st = LiniaPlanStanModel.query.get(line_id)
        if not st:
            st = LiniaPlanStanModel(linia_id=line_id)
            db.session.add(st)
        st.data_planu = (payload.get('dataPlanu') or now_dt.strftime('%Y-%m-%d')).strip()
        st.aktualny_kod = (payload.get('aktualnyKod') or '').strip()
        st.nastepny_kod = (payload.get('nastepnyKod') or '').strip()
        st.opakowania_ok = bool(payload.get('opakowaniaOk', True))
        st.uwaga_opakowania = (payload.get('uwagaOpakowania') or '').strip()
        st.wezwanie_opakowan_aktywne = (not st.opakowania_ok) or bool(st.uwaga_opakowania)
        st.updated_by = session.get('user') or '-'
        st.updated_at = now_dt.isoformat()
        db.session.commit()
        return jsonify({"ok": True, "linePlan": pobierz_linie_plan_info(st.data_planu)})
    except Exception as e:
        db.session.rollback()
        return jsonify({"error": f"Błąd serwera: {str(e)}"}), 500

@app.route('/potwierdz-wezwanie-opakowan/<int:line_id>', methods=['POST'])
def potwierdz_wezwanie_opakowan(line_id):
    if 'user' not in session:
        return redirect(url_for('login'))
    if line_id in [1, 2, 3, 4, 5, 6]:
        st = LiniaPlanStanModel.query.get(line_id)
        if st:
            st.wezwanie_opakowan_aktywne = False
            st.updated_by = session.get('user') or '-'
            st.updated_at = teraz_pl().isoformat()
            db.session.commit()
    dp = (request.form.get('data_planu') or '').strip()
    return redirect(url_for('index', linia='magazyn_opak', wybrana_data_planu=dp))

@app.route('/api/produkcja/snapshot')
def api_produkcja_snapshot():
    if 'user' not in session:
        return jsonify({"error": "Brak sesji"}), 401
    dzis = teraz_pl().strftime('%Y-%m-%d')
    wybrana_data = request.args.get('data', dzis) if session.get('rola') == 'admin' else dzis
    active_shift = session.get('wybrana_zmiana_prod')
    return jsonify(build_monitor_snapshot(wybrana_data, active_shift=active_shift))

@app.route('/api/produkcja/linia-akcja', methods=['POST'])
def api_produkcja_linia_akcja():
    if 'user' not in session:
        return jsonify({"error": "Brak sesji"}), 401
    try:
        login_uzytkownika = session.get('user') or '-'
        aktywna_zmiana = session.get('wybrana_zmiana_prod') or '1'
        payload = request.get_json(silent=True) or {}
        line_id = int(payload.get('lineId', 0))
        action = payload.get('action')
        reason = (payload.get('reason') or '').strip()
        if line_id not in [1, 2, 3, 4, 5, 6]:
            return jsonify({"error": "Nieprawidłowy numer linii"}), 400
        stan = LiniaMonitorStanModel.query.get(line_id)
        if not stan:
            stan = LiniaMonitorStanModel(linia_id=line_id, status='IDLE', start_time_iso=None, reason='', started_by_login=None, zmiana=aktywna_zmiana)
            db.session.add(stan)
        now_dt = teraz_pl()
        now_iso = now_dt.isoformat()
        today_iso = now_dt.strftime('%Y-%m-%d')

        def zamknij_poprzedni_okres():
            if stan.status != 'IDLE' and stan.start_time_iso:
                prev_dt = parse_iso_dt(stan.start_time_iso)
                dur = max(0, int((now_dt - prev_dt).total_seconds())) if prev_dt else 0
                ev_date = prev_dt.strftime('%Y-%m-%d') if prev_dt else (str(stan.start_time_iso)[:10] or today_iso)
                db.session.add(LiniaMonitorZdarzenieModel(
                    linia_id=line_id, event_type='PRACA' if stan.status == 'RUNNING' else 'POSTÓJ',
                    start_iso=str(stan.start_time_iso), end_iso=now_iso, duration_sec=dur,
                    reason=stan.reason or '-', iso_date=ev_date,
                    zmiana=stan.zmiana or aktywna_zmiana,
                    started_by_login=stan.started_by_login or login_uzytkownika, ended_by_login=login_uzytkownika
                ))

        if action == 'start':
            zamknij_poprzedni_okres()
            stan.status = 'RUNNING'
            stan.start_time_iso = now_iso
            stan.reason = ''
            stan.zmiana = aktywna_zmiana
            stan.started_by_login = login_uzytkownika
        elif action == 'stop':
            if not reason:
                return jsonify({"error": "Wybierz lub wpisz przyczynę postoju!"}), 400
            zamknij_poprzedni_okres()
            stan.status = 'STOPPED'
            stan.start_time_iso = now_iso
            stan.reason = reason
            stan.zmiana = aktywna_zmiana
            stan.started_by_login = login_uzytkownika
        elif action == 'end':
            zamknij_poprzedni_okres()
            for act in PracownikSesjaAktywnaModel.query.filter_by(line_id=line_id).all():
                act_dt = parse_iso_dt(act.start_time_iso)
                dur_emp = max(0, int((now_dt - act_dt).total_seconds())) if act_dt else 0
                db.session.add(PracownikSesjaHistoriaModel(
                    emp_id=act.emp_id, emp_name=act.emp_name, line_id=act.line_id,
                    zmiana=act.zmiana or aktywna_zmiana,
                    start_time_iso=str(act.start_time_iso), end_time_iso=now_iso,
                    duration_sec=dur_emp, iso_date=act.iso_date or today_iso
                ))
                db.session.delete(act)
            stan.status = 'IDLE'
            stan.start_time_iso = None
            stan.reason = ''
            stan.started_by_login = None
        else:
            return jsonify({"error": "Nieznana akcja"}), 400
        db.session.commit()
        return jsonify({"ok": True, "snapshot": build_monitor_snapshot(today_iso, active_shift=aktywna_zmiana)})
    except Exception as e:
        db.session.rollback()
        return jsonify({"error": f"Błąd serwera: {str(e)}"}), 500

@app.route('/api/produkcja/skan-pracownika', methods=['POST'])
def api_produkcja_skan_pracownika():
    if 'user' not in session:
        return jsonify({"error": "Brak sesji"}), 401
    try:
        aktywna_zmiana = session.get('wybrana_zmiana_prod') or '1'
        payload = request.get_json(silent=True) or {}
        line_id = int(payload.get('lineId', 0))
        emp_id = (payload.get('empId') or '').strip()
        new_name = (payload.get('newName') or '').strip()
        if line_id not in [1, 2, 3, 4, 5, 6] or not emp_id:
            return jsonify({"error": "Nieprawidłowe dane skanowania"}), 400
        prac = PracownikQrModel.query.get(emp_id)
        if not prac:
            if not new_name:
                return jsonify({"error": "Nieznany pracownik"}), 404
            max_kol = db.session.query(db.func.max(PracownikQrModel.kolejnosc)).scalar() or 0
            prac = PracownikQrModel(emp_id=emp_id, imie_nazwisko=new_name, stanowisko="", kolejnosc=max_kol + 1)
            db.session.add(prac)
            db.session.flush()
        now_dt = teraz_pl()
        now_iso = now_dt.isoformat()
        today_iso = now_dt.strftime('%Y-%m-%d')
        same_line_act = PracownikSesjaAktywnaModel.query.filter_by(emp_id=emp_id, line_id=line_id).first()
        if same_line_act:
            act_dt = parse_iso_dt(same_line_act.start_time_iso)
            dur = max(0, int((now_dt - act_dt).total_seconds())) if act_dt else 0
            db.session.add(PracownikSesjaHistoriaModel(
                emp_id=same_line_act.emp_id, emp_name=same_line_act.emp_name, line_id=same_line_act.line_id,
                zmiana=same_line_act.zmiana or aktywna_zmiana,
                start_time_iso=str(same_line_act.start_time_iso), end_time_iso=now_iso,
                duration_sec=dur, iso_date=same_line_act.iso_date or today_iso
            ))
            db.session.delete(same_line_act)
        else:
            for act in PracownikSesjaAktywnaModel.query.filter_by(emp_id=emp_id).all():
                act_dt = parse_iso_dt(act.start_time_iso)
                dur = max(0, int((now_dt - act_dt).total_seconds())) if act_dt else 0
                db.session.add(PracownikSesjaHistoriaModel(
                    emp_id=act.emp_id, emp_name=act.emp_name, line_id=act.line_id,
                    zmiana=act.zmiana or aktywna_zmiana,
                    start_time_iso=str(act.start_time_iso), end_time_iso=now_iso,
                    duration_sec=dur, iso_date=act.iso_date or today_iso
                ))
                db.session.delete(act)
            db.session.add(PracownikSesjaAktywnaModel(
                emp_id=prac.emp_id, emp_name=prac.imie_nazwisko, line_id=line_id,
                zmiana=aktywna_zmiana, start_time_iso=now_iso, iso_date=today_iso
            ))
        db.session.commit()
        pracownicy_rows = PracownikQrModel.query.order_by(PracownikQrModel.kolejnosc.asc(), PracownikQrModel.emp_id.asc()).all()
        employees_dict = {
            p.emp_id: {"emp_id": p.emp_id, "imie_nazwisko": p.imie_nazwisko, "stanowisko": p.stanowisko or "", "kolejnosc": p.kolejnosc}
            for p in pracownicy_rows
        }
        return jsonify({"ok": True, "snapshot": build_monitor_snapshot(today_iso, active_shift=aktywna_zmiana), "employees": employees_dict})
    except Exception as e:
        db.session.rollback()
        return jsonify({"error": f"Błąd serwera: {str(e)}"}), 500

@app.route('/api/produkcja/wymelduj-pracownika', methods=['POST'])
def api_produkcja_wymelduj_pracownika():
    if 'user' not in session:
        return jsonify({"error": "Brak sesji"}), 401
    try:
        aktywna_zmiana = session.get('wybrana_zmiana_prod') or '1'
        payload = request.get_json(silent=True) or {}
        line_id = int(payload.get('lineId', 0))
        emp_id = (payload.get('empId') or '').strip()
        now_dt = teraz_pl()
        now_iso = now_dt.isoformat()
        today_iso = now_dt.strftime('%Y-%m-%d')
        act = PracownikSesjaAktywnaModel.query.filter_by(emp_id=emp_id, line_id=line_id).first()
        if act:
            act_dt = parse_iso_dt(act.start_time_iso)
            dur = max(0, int((now_dt - act_dt).total_seconds())) if act_dt else 0
            db.session.add(PracownikSesjaHistoriaModel(
                emp_id=act.emp_id, emp_name=act.emp_name, line_id=act.line_id,
                zmiana=act.zmiana or aktywna_zmiana,
                start_time_iso=str(act.start_time_iso), end_time_iso=now_iso,
                duration_sec=dur, iso_date=act.iso_date or today_iso
            ))
            db.session.delete(act)
            db.session.commit()
        return jsonify({"ok": True, "snapshot": build_monitor_snapshot(today_iso, active_shift=aktywna_zmiana)})
    except Exception as e:
        db.session.rollback()
        return jsonify({"error": f"Błąd serwera: {str(e)}"}), 500

@app.route('/api/pracownicy/zapisz', methods=['POST'])
def api_pracownicy_zapisz():
    if 'user' not in session:
        return jsonify({"error": "Brak sesji"}), 401
    try:
        payload = request.get_json(silent=True) or {}
        emp_id = (payload.get('empId') or '').strip()
        imie_nazwisko = (payload.get('imieNazwisko') or '').strip()
        stanowisko = (payload.get('stanowisko') or '').strip()
        is_edit = bool(payload.get('isEdit'))
        if not emp_id or not imie_nazwisko:
            return jsonify({"error": "Wymagane ID oraz Imię i Nazwisko"}), 400
        prac = PracownikQrModel.query.get(emp_id)
        if prac:
            prac.imie_nazwisko = imie_nazwisko
            prac.stanowisko = stanowisko
        else:
            if is_edit:
                return jsonify({"error": "Nie znaleziono pracownika do edycji"}), 404
            max_kol = db.session.query(db.func.max(PracownikQrModel.kolejnosc)).scalar() or 0
            prac = PracownikQrModel(emp_id=emp_id, imie_nazwisko=imie_nazwisko, stanowisko=stanowisko, kolejnosc=max_kol + 1)
            db.session.add(prac)
        for act in PracownikSesjaAktywnaModel.query.filter_by(emp_id=emp_id).all():
            act.emp_name = imie_nazwisko
        db.session.commit()
        pracownicy_rows = PracownikQrModel.query.order_by(PracownikQrModel.kolejnosc.asc(), PracownikQrModel.emp_id.asc()).all()
        employees_dict = {
            p.emp_id: {"emp_id": p.emp_id, "imie_nazwisko": p.imie_nazwisko, "stanowisko": p.stanowisko or "", "kolejnosc": p.kolejnosc}
            for p in pracownicy_rows
        }
        return jsonify({"ok": True, "employees": employees_dict})
    except Exception as e:
        db.session.rollback()
        return jsonify({"error": f"Błąd serwera: {str(e)}"}), 500

@app.route('/api/pracownicy/usun', methods=['POST'])
def api_pracownicy_usun():
    if 'user' not in session:
        return jsonify({"error": "Brak sesji"}), 401
    try:
        payload = request.get_json(silent=True) or {}
        emp_id = (payload.get('empId') or '').strip()
        prac = PracownikQrModel.query.get(emp_id)
        if prac:
            db.session.delete(prac)
            db.session.commit()
        pracownicy_rows = PracownikQrModel.query.order_by(PracownikQrModel.kolejnosc.asc(), PracownikQrModel.emp_id.asc()).all()
        employees_dict = {
            p.emp_id: {"emp_id": p.emp_id, "imie_nazwisko": p.imie_nazwisko, "stanowisko": p.stanowisko or "", "kolejnosc": p.kolejnosc}
            for p in pracownicy_rows
        }
        return jsonify({"ok": True, "employees": employees_dict})
    except Exception as e:
        db.session.rollback()
        return jsonify({"error": f"Błąd serwera: {str(e)}"}), 500

# --- TRASY MODUŁU KOMPLETACJI (STOŁY 1-3 / PALETYZACJA / KATALOG W / ZLECENIA / HISTORIA / EXCEL) ---

WG_RZEDY_PRZESLA = {
    "R1": list(range(1, 10)),
    "R2": list(range(1, 7)),
    "R3": list(range(1, 8)),
    "R4": list(range(1, 9)),
}
WG_POZIOMY = ["000", "001"]

def dozwolone_miejsca_wg(rzad, przeslo):
    rz = (rzad or "").strip().upper()
    try:
        pr = int(str(przeslo or "0").strip())
    except ValueError:
        pr = 0
    if rz in ("R1", "R4") and pr == 1:
        return ["A", "B"]
    return ["A", "B", "C"]

def waliduj_i_normalizuj_lokalizacje_wg(lok):
    val = re.sub(r"\s+", "", str(lok or "").strip().upper())
    if not val:
        return False, "", "Brak lokalizacji."
    if val in ("WG-BUFOR", "WG-BUFOR-000", "WG-PODLOGA-000"):
        return True, "WG-BUFOR", ""
    m = re.match(r"^WG-(R[1-4])-(\d{1,3})-(000|001)-([ABC])$", val)
    if not m:
        return False, val, "Nieprawidłowy format lokalizacji. Użyj WG-BUFOR lub WG-R[1-4]-<przęsło>-<000|001>-<A|B|C>."
    rz, pr_raw, poz, mie = m.group(1), m.group(2), m.group(3), m.group(4)
    pr_int = int(pr_raw)
    if pr_int < 1 or pr_int > max(WG_RZEDY_PRZESLA.get(rz, [9])):
        return False, val, f"Przęsło {pr_int:03d} nie istnieje w rzędzie {rz}."
    dozw = dozwolone_miejsca_wg(rz, pr_int)
    if mie not in dozw:
        return False, val, f"Lokalizacja WG-{rz}-{pr_int:03d} dopuszcza tylko miejsca: {', '.join(dozw)}."
    norm = f"WG-{rz}-{pr_int:03d}-{poz}-{mie}"
    return True, norm, ""

def _pobierz_dozwolone_luzy_dla_w(indeks_w):
    idx_w = (indeks_w or "").strip()
    if not idx_w:
        return set()
    rows = KompletacjaKatalogWLuzyModel.query.filter_by(indeks_w=idx_w).all()
    res = {str(r.indeks_luzu or "").strip().upper() for r in rows if (r.indeks_luzu or "").strip()}
    if not res:
        kw = KompletacjaKatalogWModel.query.get(idx_w)
        if kw and (kw.indeks_luzu or "").strip():
            res.add(str(kw.indeks_luzu).strip().upper())
    return res

def _parsuj_qr_nosnika(raw_qr):
    txt = (raw_qr or "").strip()
    out = {"kod_nosnika": "", "indeks_luzu": "", "ilosc": 0, "mhd": "", "partia": "", "wpis_id": None}
    if not txt:
        return out
    if txt.startswith("{"):
        try:
            d = json.loads(txt)
            out["kod_nosnika"] = str(d.get("ID") or d.get("kod_nosnika") or "").strip()
            out["indeks_luzu"] = str(d.get("L") or d.get("indeks_luzu") or "").strip()
            out["ilosc"] = int(float(d.get("Q") or d.get("ilosc") or 0))
            out["mhd"] = str(d.get("MHD") or d.get("data_przyd") or "").strip()
            out["partia"] = str(d.get("P") or d.get("partia") or "").strip()
            return out
        except Exception:
            pass
    if "|" in txt:
        for part in txt.split("|"):
            if "=" not in part:
                continue
            k, v = part.split("=", 1)
            k = k.strip().upper()
            v = v.strip()
            if k in ("ID", "NOSNIK", "KOD"):
                out["kod_nosnika"] = v
            elif k in ("L", "LUZ"):
                out["indeks_luzu"] = v
            elif k in ("Q", "ILOSC"):
                try:
                    out["ilosc"] = int(float(v))
                except ValueError:
                    pass
            elif k in ("MHD", "DATA"):
                out["mhd"] = v
            elif k in ("P", "PARTIA"):
                out["partia"] = v
            elif k == "WPIS":
                if v.isdigit():
                    out["wpis_id"] = int(v)
        return out
    out["kod_nosnika"] = txt
    return out

def _oblicz_miejsca_paletowe_w(kw, ilosc_w, jm):
    if not kw:
        return None, 0, "brak_paletyzacji"
    k_war = int(kw.kartony_na_warstwie or 0)
    war = int(kw.ilosc_warstw or 0)
    max_kart = k_war * war
    szt_w_kart = max(1, int(kw.ilosc_luzu_w_kartonie or 1))
    jm_low = (jm or "").strip().lower()
    if jm_low in ["kt", "kart", "karton", "kartony"]:
        kartony_zlec = int(ilosc_w or 0)
    else:
        kartony_zlec = math.ceil(int(ilosc_w or 0) / szt_w_kart) if szt_w_kart > 1 else int(ilosc_w or 0)

    if max_kart <= 0:
        return None, kartony_zlec, "brak_paletyzacji"

    tryb = (kw.tryb_palety or "TYLKO_JEDNORODNA").strip()
    if tryb != "TYLKO_JEDNORODNA":
        return None, kartony_zlec, "mix_paletowy"

    miejsca = math.ceil(kartony_zlec / max_kart) if kartony_zlec > 0 else 0
    return miejsca, kartony_zlec, "jednorodna"


MAX_WYSOKOSC_PALETY_CM = 185.0
WYSOKOSC_NOSNIKA_CM = {"EUR": 14.4, "CHEP": 14.4, "Inna": 14.4}

def _oblicz_palety_mix_dla_zlecenia(zamowienia_w_zleceniu, katalog_w_map):
    """
    Oblicza miejsca paletowe MIX w obrębie jednego zlecenia klienta:
    - Każda pozycja/blok oddzielony własnym nośnikiem (EUR/CHEP = 14.4 cm):
      wysokość bloku = liczba_warstw * wysokosc_warstwy_cm + wysokosc_nosnika_cm
    - Indeksy o ilości < 50% nominalnej warstwy (i tej samej wysokości warstwy) mogą być łączone na 1 wspólnej warstwie.
    - Max wysokość miejsca paletowego: 185.0 cm.
    Zwraca listę miejsc paletowych (słowników) z opisem bloków, łączną wysokością oraz kartonami przypadającymi na daną paletę.
    """
    male_do_laczenia = []
    bloki = []

    for z in zamowienia_w_zleceniu:
        kw = katalog_w_map.get(z.indeks_w)
        if not kw or (kw.tryb_palety or "TYLKO_JEDNORODNA") != "MOZNA_LACZYC":
            continue
        k_war = int(kw.kartony_na_warstwie or 0)
        h_war = float(kw.wysokosc_warstwy_cm or 0.0)
        if k_war <= 0 or h_war <= 0.0:
            continue
        szt_w_kart = max(1, int(kw.ilosc_luzu_w_kartonie or 1))
        jm_low = (z.jm or "").strip().lower()
        kartony = int(z.ilosc_w or 0) if jm_low in ["kt", "kart", "karton", "kartony"] else math.ceil(int(z.ilosc_w or 0) / szt_w_kart)
        if kartony <= 0:
            continue
        typ_pal = (kw.typ_palety or "EUR").strip()
        h_pal = WYSOKOSC_NOSNIKA_CM.get(typ_pal, 14.4)

        if kartony < (k_war * 0.5):
            male_do_laczenia.append({
                "indeks_w": z.indeks_w,
                "nazwa_w": z.nazwa_w,
                "kartony": kartony,
                "k_war": k_war,
                "h_war": h_war,
                "h_pal": h_pal,
                "typ_pal": typ_pal
            })
        else:
            warstwy = math.ceil(kartony / k_war)
            h_bloku = round(warstwy * h_war + h_pal, 1)
            nazwa_blk = (z.nazwa_w or (kw.nazwa_w if kw else '') or '').strip()
            opis_blk = f"{z.indeks_w} — {nazwa_blk} ({kartony} kt / {warstwy} war.)" if nazwa_blk else f"{z.indeks_w} ({kartony} kt / {warstwy} war.)"
            bloki.append({
                "opis": opis_blk,
                "wysokosc_cm": h_bloku,
                "pozycje_kt": {z.indeks_w: kartony}
            })

    if male_do_laczenia:
        grupy_malych = {}
        for m in male_do_laczenia:
            grupy_malych.setdefault((m["typ_pal"], round(m["h_war"], 1), m["k_war"]), []).append(m)
        for (typ_pal, h_war, k_war), lista_m in grupy_malych.items():
            h_pal = WYSOKOSC_NOSNIKA_CM.get(typ_pal, 14.4)
            biezaca_warstwa = []
            biezace_kt = 0
            for m in lista_m:
                if biezaca_warstwa and (biezace_kt + m["kartony"] > k_war):
                    opis_w = " + ".join([f"{x['indeks_w']} — {x['nazwa_w']} ({x['kartony']} kt)" if x.get('nazwa_w') else f"{x['indeks_w']} ({x['kartony']} kt)" for x in biezaca_warstwa])
                    kt_map = {}
                    for x in biezaca_warstwa:
                        kt_map[x["indeks_w"]] = kt_map.get(x["indeks_w"], 0) + x["kartony"]
                    bloki.append({
                        "opis": f"Wspólna warstwa: {opis_w}",
                        "wysokosc_cm": round(h_war + h_pal, 1),
                        "pozycje_kt": kt_map
                    })
                    biezaca_warstwa = [m]
                    biezace_kt = m["kartony"]
                else:
                    biezaca_warstwa.append(m)
                    biezace_kt += m["kartony"]
            if biezaca_warstwa:
                opis_w = " + ".join([f"{x['indeks_w']} — {x['nazwa_w']} ({x['kartony']} kt)" if x.get('nazwa_w') else f"{x['indeks_w']} ({x['kartony']} kt)" for x in biezaca_warstwa])
                kt_map = {}
                for x in biezaca_warstwa:
                    kt_map[x["indeks_w"]] = kt_map.get(x["indeks_w"], 0) + x["kartony"]
                if len(biezaca_warstwa) > 1:
                    bloki.append({
                        "opis": f"Wspólna warstwa: {opis_w}",
                        "wysokosc_cm": round(h_war + h_pal, 1),
                        "pozycje_kt": kt_map
                    })
                else:
                    m0 = biezaca_warstwa[0]
                    m0_opis = f"{m0['indeks_w']} — {m0['nazwa_w']} ({m0['kartony']} kt / 1 war.)" if m0.get('nazwa_w') else f"{m0['indeks_w']} ({m0['kartony']} kt / 1 war.)"
                    bloki.append({
                        "opis": m0_opis,
                        "wysokosc_cm": round(h_war + h_pal, 1),
                        "pozycje_kt": kt_map
                    })

    bloki.sort(key=lambda b: (sum((b.get("pozycje_kt") or {}).values()), b["wysokosc_cm"]), reverse=True)
    miejsca_mix = []
    for b in bloki:
        if b["wysokosc_cm"] > MAX_WYSOKOSC_PALETY_CM:
            h_part = round(b["wysokosc_cm"] / 2.0, 1)
            for idx_p in [1, 2]:
                part_kt = {}
                for k_w, v_kt in (b.get("pozycje_kt") or {}).items():
                    pol_kt = math.ceil(v_kt / 2) if idx_p == 1 else max(0, v_kt - math.ceil(v_kt / 2))
                    if pol_kt > 0:
                        part_kt[k_w] = pol_kt
                miejsca_mix.append({
                    "wysokosc_cm": h_part,
                    "bloki": [f"{b['opis']} [cz. {idx_p}/2]"],
                    "pozycje_kt": part_kt
                })
            continue
        umieszczono = False
        for mp in miejsca_mix:
            if round(mp["wysokosc_cm"] + b["wysokosc_cm"], 1) <= MAX_WYSOKOSC_PALETY_CM:
                mp["wysokosc_cm"] = round(mp["wysokosc_cm"] + b["wysokosc_cm"], 1)
                mp["bloki"].append(b["opis"])
                for k_w, v_kt in (b.get("pozycje_kt") or {}).items():
                    mp["pozycje_kt"][k_w] = mp["pozycje_kt"].get(k_w, 0) + v_kt
                umieszczono = True
                break
        if not umieszczono:
            miejsca_mix.append({
                "wysokosc_cm": b["wysokosc_cm"],
                "bloki": [b["opis"]],
                "pozycje_kt": dict(b.get("pozycje_kt") or {})
            })
    return miejsca_mix


@app.route('/kompletacja')
def kompletacja_view():
    try:
        if 'user' not in session:
            return redirect(url_for('login'))
        dostep_lista = session.get('dostep', [])
        rola = session.get('rola')
        if not czy_ma_dostep_do_modulu(dostep_lista, rola, 'kompletacja'):
            return "Brak uprawnień do Modułu Kompletacji!", 403
        session['modul'] = 'kompletacja'
        t, lang = get_lang_dict()

        wybrana_data = request.args.get('data', teraz_pl().strftime('%Y-%m-%d'))
        aktywna_karta = request.args.get('tab', 'stoly')
        wybierz_z_q = (request.args.get('wybierz_zlec') or '').strip()
        if wybierz_z_q.isdigit():
            z_sel = KompletacjaZamowienieModel.query.get(int(wybierz_z_q))
            if z_sel and z_sel.stol_nr in ['1', '2', '3']:
                session[f'aktywne_zlec_st_{z_sel.stol_nr}'] = str(z_sel.id)
                session.modified = True
                return redirect(url_for('kompletacja_view', tab='stoly', data=wybrana_data))
        if aktywna_karta not in ['stoly', 'zlecenia', 'katalog', 'wozek']:
            aktywna_karta = 'stoly'
        edit_w_id = (request.args.get('edit_w') or '').strip()
        wozkowy_kiosk = (rola == 'wozkowy') or ('wozek_only' in dostep_lista) or bool(session.get('wozkowy_kiosk'))
        if wozkowy_kiosk:
            aktywna_karta = 'wozek'
        komunikat = request.args.get('komunikat')
        blad = request.args.get('blad')

        katalog_w = KompletacjaKatalogWModel.query.order_by(KompletacjaKatalogWModel.indeks_w.asc()).all()
        katalog_w_map = {kw.indeks_w: kw for kw in katalog_w}

        wszystkie_luzy_w = KompletacjaKatalogWLuzyModel.query.order_by(
            KompletacjaKatalogWLuzyModel.indeks_w.asc(),
            KompletacjaKatalogWLuzyModel.kolejnosc.asc(),
            KompletacjaKatalogWLuzyModel.id.asc()
        ).all()
        luzy_dla_w_map = {}
        for lw in wszystkie_luzy_w:
            luzy_dla_w_map.setdefault(lw.indeks_w, []).append(lw)

        for kw in katalog_w:
            if kw.indeks_w not in luzy_dla_w_map and kw.indeks_luzu:
                luzy_dla_w_map[kw.indeks_w] = [KompletacjaKatalogWLuzyModel(
                    indeks_w=kw.indeks_w, indeks_luzu=kw.indeks_luzu, nazwa_luzu="", ilosc_na_w=1, jm=kw.jm or "szt."
                )]

        edytowany_w = katalog_w_map.get(edit_w_id) if edit_w_id else None
        edytowane_luzy_w = luzy_dla_w_map.get(edit_w_id, []) if edytowany_w else []

        zamowienia_dnia = KompletacjaZamowienieModel.query.filter_by(data_zlecenia=wybrana_data).order_by(KompletacjaZamowienieModel.id.asc()).all()
        miejsca_po_zam_id = {}
        podsumowanie_wysylek_map = {}
        zamowienia_mix_po_kluczu_zlecenia = {}

        for z in zamowienia_dnia:
            kw_z = katalog_w_map.get(z.indeks_w)
            miejsca_z, kartony_z, kat_miejsca = _oblicz_miejsca_paletowe_w(kw_z, z.ilosc_w, z.jm)
            miejsca_po_zam_id[z.id] = {
                "miejsca": miejsca_z,
                "kartony": kartony_z,
                "kategoria": kat_miejsca,
                "tryb_palety": (kw_z.tryb_palety if kw_z else "TYLKO_JEDNORODNA")
            }
            klucz_w = (z.data_zlecenia or wybrana_data, (z.firma_transportowa or "").strip() or "Brak przewoźnika")
            if klucz_w not in podsumowanie_wysylek_map:
                podsumowanie_wysylek_map[klucz_w] = {
                    "data_wysylki": klucz_w[0],
                    "przewoznik": klucz_w[1],
                    "miejsca_jednorodne": 0,
                    "miejsca_mix": 0,
                    "miejsca_razem": 0,
                    "pozycje_brak_danych": 0,
                    "kartony_razem": 0,
                    "liczba_zlecen": 0,
                    "wyroby": {},
                    "palety_mix_szczegoly": []
                }
            grp_w = podsumowanie_wysylek_map[klucz_w]
            grp_w["liczba_zlecen"] += 1
            grp_w["kartony_razem"] += kartony_z
            if kat_miejsca == "jednorodna" and miejsca_z is not None:
                grp_w["miejsca_jednorodne"] += miejsca_z
            elif kat_miejsca == "mix_paletowy":
                ma_h_i_k = bool(kw_z and int(kw_z.kartony_na_warstwie or 0) > 0 and float(kw_z.wysokosc_warstwy_cm or 0.0) > 0.0)
                if ma_h_i_k:
                    nr_z_klucz = (z.nr_zlecenia or f"ID-{z.id}").strip()
                    zamowienia_mix_po_kluczu_zlecenia.setdefault((klucz_w, nr_z_klucz), []).append(z)
                else:
                    grp_w["pozycje_brak_danych"] += 1
            else:
                grp_w["pozycje_brak_danych"] += 1

            w_key = z.indeks_w
            if w_key not in grp_w["wyroby"]:
                grp_w["wyroby"][w_key] = {
                    "indeks_w": w_key,
                    "nazwa_w": z.nazwa_w,
                    "kartony": 0,
                    "miejsca": 0,
                    "tryb_palety": (kw_z.tryb_palety if kw_z else "TYLKO_JEDNORODNA"),
                    "ma_paletyzacje": bool(kw_z and (kw_z.kartony_na_warstwie or 0) * (kw_z.ilosc_warstw or 0) > 0),
                    "ma_wysokosc_mix": bool(kw_z and int(kw_z.kartony_na_warstwie or 0) > 0 and float(kw_z.wysokosc_warstwy_cm or 0.0) > 0.0)
                }
            grp_w["wyroby"][w_key]["kartony"] += kartony_z
            if kat_miejsca == "jednorodna" and miejsca_z is not None:
                grp_w["wyroby"][w_key]["miejsca"] += miejsca_z

        # Wylicz palety MIX osobno w obrębie każdego zlecenia klienta (nr_zlecenia)
        for (klucz_w, nr_z_klucz), lista_z_mix in zamowienia_mix_po_kluczu_zlecenia.items():
            wynik_mix = _oblicz_palety_mix_dla_zlecenia(lista_z_mix, katalog_w_map)
            grp_w = podsumowanie_wysylek_map[klucz_w]
            grp_w["miejsca_mix"] += len(wynik_mix)
            for idx_mp, mp in enumerate(wynik_mix, 1):
                grp_w["palety_mix_szczegoly"].append({
                    "nr_zlecenia": nr_z_klucz,
                    "nr_palety": idx_mp,
                    "wysokosc_cm": mp["wysokosc_cm"],
                    "bloki": mp["bloki"]
                })

        podsumowanie_wysylek = []
        for k_w in sorted(podsumowanie_wysylek_map.keys()):
            item_w = podsumowanie_wysylek_map[k_w]
            item_w["miejsca_razem"] = item_w["miejsca_jednorodne"] + item_w["miejsca_mix"]
            item_w["wyroby_lista"] = sorted(item_w["wyroby"].values(), key=lambda x: x["indeks_w"])
            podsumowanie_wysylek.append(item_w)

        zlecenia_na_stolach = {'1': [], '2': [], '3': []}
        for z in zamowienia_dnia:
            if z.stol_nr in zlecenia_na_stolach:
                zlecenia_na_stolach[z.stol_nr].append(z)

        historia_dnia = KompletacjaHistoriaModel.query.filter_by(data_kompletacji=wybrana_data).order_by(KompletacjaHistoriaModel.id.desc()).all()

        suma_zamowiona = sum(int(z.ilosc_w or 0) for z in zamowienia_dnia)
        suma_spakowana = sum(int(z.ilosc_spakowana or 0) for z in zamowienia_dnia)
        procent_kompletacji = round((suma_spakowana / suma_zamowiona) * 100, 1) if suma_zamowiona > 0 else 0

        produkty_baza, _ = pobierz_posortowane_produkty()
        magazyn_luzy, _ = pobierz_liste_luzow_i_stany(produkty_baza)
        stany_luzow_by_idx = {}
        for st in LuzStanModel.query.filter(LuzStanModel.ilosc > 0).order_by(LuzStanModel.data_przyjecia.asc(), LuzStanModel.id.asc()).all():
            stany_luzow_by_idx.setdefault(st.indeks_luzu, []).append(st)

        sugerowane_kartony = sorted(list({
            kw.karton_okar for kw in katalog_w if kw.karton_okar
        } | {
            art.oban_okan for art in ArtykulModel.query.all() if art.oban_okan
        }))
        sugerowane_wieczka = sorted(list({
            kw.wieczko_okaw for kw in katalog_w if kw.wieczko_okaw
        }))

        kiosk_zablokowany = bool(session.get('kiosk_stol_zablokowany')) and (session.get('aktywny_stol') in ['1', '2', '3'])
        if kiosk_zablokowany:
            aktywna_karta = 'stoly'

        # Sortowanie zleceń na stołach wg priorytetu (wyższy priorytet wyżej) i statusu (niezakończone przed zakończonymi)
        aktywne_zlecenie_na_stole = {}
        for snr_k in ['1', '2', '3']:
            zlecenia_na_stolach[snr_k].sort(key=lambda item_z: (
                1 if item_z.status == 'ZAKONCZONE' else 0,
                -(int(getattr(item_z, 'priorytet', 0) or 0)),
                item_z.id
            ))
            aktywne_zlecenie_na_stole[snr_k] = next(
                (item_z for item_z in zlecenia_na_stolach[snr_k] if (item_z.status or '').upper() != 'ZAKONCZONE'),
                None
            )

        # Zbuduj karty palet MIX dla Stołu 3 pogrupowane po numerze zlecenia klienta
        palety_mix_stol3 = []
        zam_mix_s3_by_nr = {}
        for z3 in zlecenia_na_stolach.get('3', []):
            kw3 = katalog_w_map.get(z3.indeks_w)
            if kw3 and (kw3.tryb_palety or 'TYLKO_JEDNORODNA') == 'MOZNA_LACZYC' and int(kw3.kartony_na_warstwie or 0) > 0 and float(kw3.wysokosc_warstwy_cm or 0.0) > 0.0:
                nr_k3 = (z3.nr_zlecenia or f"ID-{z3.id}").strip()
                zam_mix_s3_by_nr.setdefault(nr_k3, []).append(z3)

        zam_by_w_in_nr = {}
        for nr_k3, grp_z3 in zam_mix_s3_by_nr.items():
            calc_mix_list = _oblicz_palety_mix_dla_zlecenia(grp_z3, katalog_w_map)
            prio_max3 = max(int((x.priorytet or 0)) for x in grp_z3)
            pierwsze3 = grp_z3[0]
            w_map_local = {}
            for z_x in grp_z3:
                w_map_local.setdefault(z_x.indeks_w, []).append(z_x)

            for idx_p3, mp3 in enumerate(calc_mix_list, 1):
                kt_na_palecie = mp3.get("pozycje_kt") or {}
                pozycje_na_tej_palecie = []
                for w_code_p, kt_p in kt_na_palecie.items():
                    for z_cand in w_map_local.get(w_code_p, []):
                        kw_c = katalog_w_map.get(w_code_p)
                        szt_w_k = max(1, int(kw_c.ilosc_luzu_w_kartonie or 1)) if kw_c else 1
                        jm_l = (z_cand.jm or "").strip().lower()
                        qty_on_pal = int(kt_p) if jm_l in ["kt", "kart", "karton", "kartony"] else int(kt_p) * szt_w_k
                        pozycje_na_tej_palecie.append({
                            "zam": z_cand,
                            "ilosc_na_palecie": qty_on_pal,
                            "kartony_na_palecie": int(kt_p)
                        })
                if not pozycje_na_tej_palecie:
                    for z_cand in grp_z3:
                        pozycje_na_tej_palecie.append({
                            "zam": z_cand,
                            "ilosc_na_palecie": z_cand.ilosc_w,
                            "kartony_na_palecie": z_cand.ilosc_w
                        })

                palety_mix_stol3.append({
                    "klucz": f"{nr_k3}_P{idx_p3}",
                    "nr_zlecenia": nr_k3,
                    "nr_palety": idx_p3,
                    "liczba_palet_mix": len(calc_mix_list),
                    "wysokosc_cm": mp3.get("wysokosc_cm", 0.0),
                    "bloki": mp3.get("bloki") or [],
                    "klient": pierwsze3.klient,
                    "oddzial_klienta": pierwsze3.oddzial_klienta,
                    "data_wysylki": pierwsze3.data_zlecenia,
                    "firma_transportowa": pierwsze3.firma_transportowa or "",
                    "priorytet": prio_max3,
                    "pozycje_palety": pozycje_na_tej_palecie
                })

        # Podgląd na żywo co dzieje się aktualnie na Stołach 1, 2 i 3
        podglad_stolow_live = []
        for snr_l in ['1', '2', '3']:
            lz_l = zlecenia_na_stolach.get(snr_l, [])
            aktywne_z_l = next((x for x in lz_l if x.status != 'ZAKONCZONE'), None)
            zakonczone_cnt = sum(1 for x in lz_l if x.status == 'ZAKONCZONE')
            ostatnie_h = next((h for h in historia_dnia if str(h.stol_nr) == snr_l), None)
            podglad_stolow_live.append({
                "stol_nr": snr_l,
                "razem_zlecen": len(lz_l),
                "zakonczone": zakonczone_cnt,
                "aktywne_zlecenie": aktywne_z_l,
                "ostatni_wpis": ostatnie_h
            })

        nosniki_aktywne = KompletacjaNosnikModel.query.filter_by(status='AKTYWNY').filter(KompletacjaNosnikModel.ilosc_biezaca > 0).order_by(KompletacjaNosnikModel.lokalizacja.asc(), KompletacjaNosnikModel.id.desc()).all()
        ruchy_magazynowe = KompletacjaRuchMagazynowyModel.query.filter_by(data_ruchu=wybrana_data).order_by(KompletacjaRuchMagazynowyModel.id.desc()).limit(50).all()
        return render_template_string(
            KOMPLETACJA_TEMPLATE,
            t=t, lang=lang, pelna_nazwa=session.get('pelna_nazwa'), role=rola,
            wypr_zmiana=session.get('wybrana_zmiana', '1'),
            aktywny_stol=session.get('aktywny_stol'),
            kiosk_zablokowany=(kiosk_zablokowany or (rola == 'wozkowy') or ('wozek_only' in dostep_lista)),
            podglad_stolow_live=podglad_stolow_live,
            palety_mix_stol3=palety_mix_stol3,
            wybrana_data=wybrana_data, aktywna_karta=aktywna_karta,
            katalog_w=katalog_w, katalog_w_map=katalog_w_map,
            luzy_dla_w_map=luzy_dla_w_map,
            edytowany_w=edytowany_w, edytowane_luzy_w=edytowane_luzy_w,
            zamowienia_dnia=zamowienia_dnia, zlecenia_na_stolach=zlecenia_na_stolach,
            aktywne_zlecenie_na_stole=aktywne_zlecenie_na_stole,
            historia_dnia=historia_dnia,
            suma_zamowiona=suma_zamowiona, suma_spakowana=suma_spakowana,
            procent_kompletacji=procent_kompletacji,
            magazyn_luzy=magazyn_luzy, stany_luzow_by_idx=stany_luzow_by_idx,
            sugerowane_kartony=sugerowane_kartony, sugerowane_wieczka=sugerowane_wieczka,
            can_access_koncowki=czy_ma_dostep_do_modulu(dostep_lista, rola, 'koncowki'),
            can_access_produkcja=czy_ma_dostep_do_modulu(dostep_lista, rola, 'produkcja'),
            sticky_nr_zlecenia=session.pop('komp_sticky_nr', ''),
            sticky_klient=session.pop('komp_sticky_klient', ''),
            sticky_oddzial=session.pop('komp_sticky_oddzial', ''),
            sticky_mhd=session.pop('komp_sticky_mhd', ''),
            sticky_stol=session.pop('komp_sticky_stol', ''),
            sticky_zachowaj=session.pop('komp_sticky_zachowaj', False),
            miejsca_po_zam_id=miejsca_po_zam_id,
            podsumowanie_wysylek=podsumowanie_wysylek,
            nosniki_aktywne=nosniki_aktywne, ruchy_magazynowe=ruchy_magazynowe,
            komunikat=komunikat, blad=blad
        )
    except Exception as exc:
        import traceback
        db.session.rollback()
        print('[KOMPLETACJA 500 ERROR]', repr(exc))
        traceback.print_exc()
        return f'<h3>Błąd widoku kompletacji</h3><pre>{exc}</pre>', 500

@app.route('/kompletacja/wybierz-stol', methods=['POST'])
def kompletacja_wybierz_stol():
    if 'user' not in session:
        return redirect(url_for('login'))
    stol_nr = (request.form.get('stol_nr') or '').strip()
    data_powrotu = request.form.get('data_powrotu', teraz_pl().strftime('%Y-%m-%d'))
    if stol_nr in ['1', '2', '3', 'ALL']:
        session['aktywny_stol'] = stol_nr
    return redirect(url_for('kompletacja_view', tab='stoly', data=data_powrotu))

@app.route('/kompletacja/zapisz-w', methods=['POST'])
def kompletacja_zapisz_w():
    if 'user' not in session:
        return redirect(url_for('login'))
    indeks_w = (request.form.get('indeks_w') or '').strip()
    nazwa_w = (request.form.get('nazwa_w') or '').strip()
    jm = (request.form.get('jm') or 'szt.').strip()
    indeks_luzu = (request.form.get('indeks_luzu') or '').strip()
    data_powrotu = request.form.get('data_powrotu', teraz_pl().strftime('%Y-%m-%d'))

    if indeks_w and nazwa_w:
        kw = KompletacjaKatalogWModel.query.get(indeks_w)
        if kw:
            kw.nazwa_w = nazwa_w
            kw.jm = jm
            if indeks_luzu:
                kw.indeks_luzu = indeks_luzu
            kw.updated_at = teraz_pl().isoformat()
        else:
            db.session.add(KompletacjaKatalogWModel(
                indeks_w=indeks_w, nazwa_w=nazwa_w, jm=jm,
                indeks_luzu=indeks_luzu, updated_at=teraz_pl().isoformat()
            ))
        if indeks_luzu:
            _zapewnij_luz_w_katalogu_w(indeks_w, indeks_luzu, "", jm)
        db.session.commit()
    return redirect(url_for('kompletacja_view', tab='katalog', data=data_powrotu, edit_w=indeks_w, komunikat=f"Zapisano wyrób {indeks_w} w katalogu W."))

@app.route('/kompletacja/zapisz-edycje-w', methods=['POST'])
def kompletacja_zapisz_edycje_w():
    if 'user' not in session:
        return redirect(url_for('login'))
    indeks_w = (request.form.get('indeks_w') or '').strip()
    nazwa_w = (request.form.get('nazwa_w') or '').strip()
    jm = (request.form.get('jm') or 'szt.').strip()
    data_powrotu = request.form.get('data_powrotu', teraz_pl().strftime('%Y-%m-%d'))

    kartony_na_warstwie = max(0, int(request.form.get('kartony_na_warstwie') or 0))
    ilosc_warstw = max(0, int(request.form.get('ilosc_warstw') or 0))
    ilosc_luzu_w_kartonie = max(1, int(request.form.get('ilosc_luzu_w_kartonie') or 1))
    karton_okar = (request.form.get('karton_okar') or '').strip()
    wieczko_okaw = (request.form.get('wieczko_okaw') or '').strip()
    typ_palety = (request.form.get('typ_palety') or 'EUR').strip()

    kw = KompletacjaKatalogWModel.query.get(indeks_w)
    if not kw:
        return redirect(url_for('kompletacja_view', tab='katalog', data=data_powrotu, blad="Nie znaleziono wyrobu W."))

    kw.nazwa_w = nazwa_w or kw.nazwa_w
    kw.jm = jm or kw.jm
    kw.kartony_na_warstwie = kartony_na_warstwie
    kw.ilosc_warstw = ilosc_warstw
    kw.ilosc_luzu_w_kartonie = ilosc_luzu_w_kartonie
    kw.karton_okar = karton_okar
    kw.wieczko_okaw = wieczko_okaw
    kw.typ_palety = typ_palety
    l_indeksy = request.form.getlist('l_indeks[]')
    try:
        wys_w_raw = (request.form.get("wysokosc_warstwy_cm") or "0").replace(",", ".").strip()
        kw.wysokosc_warstwy_cm = max(0.0, float(wys_w_raw))
    except ValueError:
        kw.wysokosc_warstwy_cm = 0.0
    kw.rodzaj_kompletacji = (request.form.get("rodzaj_kompletacji") or ("MIX_LUZOW" if len([x for x in l_indeksy if (x or "").strip()]) > 1 else "JEDNORODNE")).strip()
    kw.tryb_palety = (request.form.get("tryb_palety") or "TYLKO_JEDNORODNA").strip()
    kw.updated_at = teraz_pl().isoformat()

    l_indeksy = request.form.getlist('l_indeks[]')
    l_nazwy = request.form.getlist('l_nazwa[]')
    l_ilosci = request.form.getlist('l_ilosc_na_w[]')
    l_jmy = request.form.getlist('l_jm[]')

    KompletacjaKatalogWLuzyModel.query.filter_by(indeks_w=indeks_w).delete()
    pierwszy_l = ""
    for idx_i, raw_l in enumerate(l_indeksy):
        code_l = (raw_l or '').strip()
        if not code_l:
            continue
        if not pierwszy_l:
            pierwszy_l = code_l
        name_l = (l_nazwy[idx_i] if idx_i < len(l_nazwy) else '').strip()
        try:
            qty_l = max(1, int(l_ilosci[idx_i]))
        except (ValueError, IndexError):
            qty_l = 1
        jm_l = (l_jmy[idx_i] if idx_i < len(l_jmy) else 'szt.').strip() or 'szt.'
        db.session.add(KompletacjaKatalogWLuzyModel(
            indeks_w=indeks_w, indeks_luzu=code_l, nazwa_luzu=name_l,
            ilosc_na_w=qty_l, jm=jm_l, kolejnosc=idx_i + 1
        ))

    kw.indeks_luzu = pierwszy_l
    db.session.commit()
    return redirect(url_for('kompletacja_view', tab='katalog', data=data_powrotu, edit_w=indeks_w, komunikat=f"Zapisano paletyzację oraz skład L dla {indeks_w}."))

def _czysc_komorke_wklej(val):
    s = str(val or '').replace('\xa0', ' ')
    s = re.sub(r'\s+', ' ', s).strip()
    if len(s) >= 2 and ((s.startswith('"') and s.endswith('"')) or (s.startswith("'") and s.endswith("'"))):
        s = s[1:-1].strip()
    return s.strip('"').strip()

def _normalizuj_date_wklej(val, fallback_iso):
    s = _czysc_komorke_wklej(val)
    if not s:
        return fallback_iso
    for fmt in ("%Y-%m-%d", "%d.%m.%Y", "%d/%m/%Y", "%Y/%m/%d", "%d-%m-%Y"):
        try:
            return datetime.strptime(s[:10], fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return s

def _wyodrebnij_wiersze_wklej(surowe_txt):
    """Rozbija wklejony tekst z Excela na wiersze (również gdy tekst jest wklejony w jednym ciągu bez twardych nowych linii lub z rozłącznymi kolumnami)."""
    txt = surowe_txt.replace('\r\n', '\n').replace('\r', '\n').replace('\xa0', ' ')
    raw_lines = [ln.strip() for ln in txt.split('\n') if ln.strip()]

    # Jeśli użytkownik wkleił wszystko w jednej linii (np. sklejone wiersze ID + data), rozbijamy przed 6-cyfrowym ID zlecenia
    if len(raw_lines) == 1:
        one_line = raw_lines[0]
        matches = list(re.finditer(r'(?:^|\s)(?=\d{5,8}(?:\t|\s{2,}|\s+20\d{2}-\d{2}-\d{2}|\s+\d{2}\.\d{2}\.\d{4}))', one_line))
        if len(matches) > 1:
            split_lines = []
            for idx_m, m in enumerate(matches):
                start_p = m.start()
                end_p = matches[idx_m + 1].start() if idx_m + 1 < len(matches) else len(one_line)
                chunk = one_line[start_p:end_p].strip()
                if chunk:
                    split_lines.append(chunk)
            if len(split_lines) > 1:
                raw_lines = split_lines

    return raw_lines

def _podziel_wiersz_na_kolumny(linia_clean):
    """Rozbija pojedynczy wiersz zlecenia na kolumny (obsługuje tabulatory, średniki, wielokrotne spacje oraz pojedyncze spacje)."""
    if '\t' in linia_clean:
        parts = [_czysc_komorke_wklej(c) for c in linia_clean.split('\t')]
        parts = [p for p in parts if p != '']
        if len(parts) >= 6:
            return parts

    if ';' in linia_clean:
        parts = [_czysc_komorke_wklej(c) for c in linia_clean.split(';')]
        parts = [p for p in parts if p != '']
        if len(parts) >= 6:
            return parts

    parts_multi = [_czysc_komorke_wklej(c) for c in re.split(r'\s{2,}', linia_clean) if _czysc_komorke_wklej(c)]
    if len(parts_multi) >= 6:
        return parts_multi

    # Awaryjny parser dla wierszy rozdzielonych pojedynczą spacją:
    # format: <nr_zlecenia> <data_wysylki> <klient...> <indeks_W> <opis_W...> <ilosc> <jm> <mhd>
    m_date = re.search(r'\b(20\d{2}-\d{2}-\d{2}|\d{2}\.\d{2}\.\d{4})\b', linia_clean)
    m_w = re.search(r'\b([A-Z]{2,6}-\d{3,6}-\d{2,6})\b', linia_clean)
    m_mhd = re.search(r'\b(20\d{2}-\d{2}-\d{2}|\d{2}\.\d{2}\.\d{4})\b', linia_clean[m_date.end():]) if m_date else None
    if m_date and m_w:
        nr_z = _czysc_komorke_wklej(linia_clean[:m_date.start()])
        dt_w = _czysc_komorke_wklej(m_date.group(1))
        mid_txt = _czysc_komorke_wklej(linia_clean[m_date.end():m_w.start()])
        w_code = _czysc_komorke_wklej(m_w.group(1))
        tail_txt = _czysc_komorke_wklej(linia_clean[m_w.end():])

        # W tail_txt szukamy ilości oraz jednostki (np. "98 kt 2026-12-28")
        m_qty = re.search(r'(?:^|\s)(\d+(?:[.,]\d+)?)\s+(kt|szt|pal|op|kg)(?=\s|$)', tail_txt, re.IGNORECASE)
        if m_qty:
            opis_w = _czysc_komorke_wklej(tail_txt[:m_qty.start()])
            ilosc_s = _czysc_komorke_wklej(m_qty.group(1))
            jm_s = _czysc_komorke_wklej(m_qty.group(2))
            after_qty = _czysc_komorke_wklej(tail_txt[m_qty.end():])
            mhd_s = after_qty.split()[0] if after_qty else ''
            # W mid_txt często występuje np. "ALDI PL ALDI Sp. z o.o. FRESH LOGISTICS CHEP"
            klient_s = mid_txt
            oddzial_s = ''
            transport_s = ''
            m_sp = re.search(r'\bSp\.\s*z\s*o\.\s*o\.?', mid_txt, re.IGNORECASE)
            if m_sp:
                klient_s = _czysc_komorke_wklej(mid_txt[:m_sp.start()])
                oddzial_s = _czysc_komorke_wklej(mid_txt[:m_sp.end()])
                transport_s = _czysc_komorke_wklej(mid_txt[m_sp.end():])
            return [nr_z, dt_w, klient_s, oddzial_s, transport_s, w_code, opis_w, ilosc_s, jm_s, mhd_s]

    return parts_multi

@app.route('/kompletacja/wklej-zlecenia', methods=['POST'])
def kompletacja_wklej_zlecenia():
    if 'user' not in session:
        return redirect(url_for('login'))
    data_domyslna = (request.form.get('data_zlecenia') or teraz_pl().strftime('%Y-%m-%d')).strip()
    try:
        dom_stol = (request.form.get('domyslny_stol_nr') or '').strip()
        surowe = request.form.get('surowe_zlecenia') or ''

        if not surowe.strip():
            return redirect(url_for('kompletacja_view', tab='zlecenia', data=data_domyslna, blad="Brak wklejonych wierszy zleceń."))

        dodano = 0
        pominieto_duplikaty = []
        pierwsza_data = None
        daty_dodane = []
        operator_login = session.get('pelna_nazwa') or session.get('user')
        now_iso = teraz_pl().isoformat()

        # Zbiór par (nr_zlecenia, indeks_w) już istniejących w bazie oraz dodawanych w tej paczce
        istniejace_pary = {
            (str(z.nr_zlecenia or '').strip(), str(z.indeks_w or '').strip())
            for z in KompletacjaZamowienieModel.query.all()
            if str(z.nr_zlecenia or '').strip() and str(z.indeks_w or '').strip()
        }

        for linia_clean in _wyodrebnij_wiersze_wklej(surowe):
            czesci = _podziel_wiersz_na_kolumny(linia_clean)
            if not czesci:
                continue

            col0_low = (czesci[0] if len(czesci) >= 1 else '').lower()
            col1_low = (czesci[1] if len(czesci) >= 2 else '').lower()
            if col0_low in ['id zamówienia', 'id zamowienia', 'nr zlecenia', 'zamówienie', 'zamowienie', 'zlecenie'] or 'data wysyłki' in col1_low or 'data wysylki' in col1_low:
                continue

            if len(czesci) < 6:
                continue

            nr_zlecenia = czesci[0]
            data_wysylki = _normalizuj_date_wklej(czesci[1] if len(czesci) >= 2 else '', data_domyslna)
            klient_w = czesci[2] if len(czesci) >= 3 else ''
            oddzial_w = czesci[3] if len(czesci) >= 4 else ''
            transport_w = czesci[4] if len(czesci) >= 5 else ''
            ind_w = czesci[5] if len(czesci) >= 6 else ''
            opis_w = czesci[6] if len(czesci) >= 7 else ''

            ilosc_raw_cell = (czesci[7] if len(czesci) >= 8 else '').replace(' ', '').replace(',', '.')
            ilosc_num_str = re.sub(r'[^0-9.-]', '', ilosc_raw_cell)
            try:
                ilosc_w = int(float(ilosc_num_str))
            except ValueError:
                continue
            if not ind_w or ilosc_w <= 0:
                continue

            para_klucz = (nr_zlecenia.strip(), ind_w.strip())
            if nr_zlecenia.strip() and para_klucz in istniejace_pary:
                pominieto_duplikaty.append(f"{nr_zlecenia} / {ind_w}")
                if not pierwsza_data:
                    pierwsza_data = data_wysylki
                continue

            jm_w = (czesci[8] if len(czesci) >= 9 and czesci[8] else 'szt.')
            mhd_w = _normalizuj_date_wklej(czesci[9] if len(czesci) >= 10 else '', '')

            if not pierwsza_data:
                pierwsza_data = data_wysylki
            if data_wysylki not in daty_dodane:
                daty_dodane.append(data_wysylki)

            kw = KompletacjaKatalogWModel.query.get(ind_w)
            if not kw:
                art = ArtykulModel.query.filter_by(indeks_wg=ind_w).first() or ArtykulModel.query.get(ind_w)
                nazwa_auto = opis_w or ((art.nazwa_wg or art.nazwa) if art else ind_w)
                luz_auto = (art.indeks_luzu or '') if art else ''
                kw = KompletacjaKatalogWModel(
                    indeks_w=ind_w, nazwa_w=nazwa_auto, jm=jm_w,
                    indeks_luzu=luz_auto, updated_at=now_iso
                )
                db.session.add(kw)
                if luz_auto:
                    _zapewnij_luz_w_katalogu_w(ind_w, luz_auto, art.nazwa if art else "", jm_w)
                db.session.flush()
            else:
                if opis_w and not kw.nazwa_w:
                    kw.nazwa_w = opis_w

            stol_docelowy = dom_stol
            if not stol_docelowy and (kw.tryb_palety or "TYLKO_JEDNORODNA") == "MOZNA_LACZYC":
                stol_docelowy = "3"
            db.session.add(KompletacjaZamowienieModel(
                data_zlecenia=data_wysylki,
                nr_zlecenia=nr_zlecenia,
                klient=klient_w,
                oddzial_klienta=oddzial_w,
                firma_transportowa=transport_w,
                indeks_w=kw.indeks_w,
                nazwa_w=opis_w or kw.nazwa_w,
                ilosc_w=ilosc_w,
                jm=jm_w,
                data_minimalna=mhd_w,
                stol_nr=stol_docelowy,
                priorytet=1 if (kw.tryb_palety or "TYLKO_JEDNORODNA") == "MOZNA_LACZYC" else 0,
                status="PRZYPISANE" if stol_docelowy else "NOWE",
                created_by=operator_login,
                created_at=now_iso
            ))
            if nr_zlecenia.strip():
                istniejace_pary.add(para_klucz)
            dodano += 1

        data_powrotu = pierwsza_data or data_domyslna
        if dodano > 0:
            db.session.commit()
            info_daty = ", ".join(daty_dodane)
            msg = f"Zaimportowano {dodano} zleceń (daty wysyłki: {info_daty})."
            if pominieto_duplikaty:
                msg += f" Pominięto duplikaty ({len(pominieto_duplikaty)}): {', '.join(pominieto_duplikaty[:8])}."
            return redirect(url_for('kompletacja_view', tab='zlecenia', data=data_powrotu, komunikat=msg))
        if pominieto_duplikaty:
            return redirect(url_for('kompletacja_view', tab='zlecenia', data=data_powrotu, blad=f"Zablokowano duplikaty — te pary (nr zlecenia + indeks W) już istnieją w systemie: {', '.join(pominieto_duplikaty[:10])}."))
        return redirect(url_for('kompletacja_view', tab='zlecenia', data=data_powrotu, blad="Nie rozpoznano poprawnych wierszy zleceń."))
    except Exception as exc:
        db.session.rollback()
        return redirect(url_for('kompletacja_view', tab='zlecenia', data=data_domyslna, blad=f"Błąd importu zleceń: {str(exc)}"))

@app.route('/kompletacja/dodaj-zlecenie', methods=['POST'])
def kompletacja_dodaj_zlecenie():
    if 'user' not in session:
        return redirect(url_for('login'))
    data_zlecenia = request.form.get('data_zlecenia') or teraz_pl().strftime('%Y-%m-%d')
    nr_zlecenia = (request.form.get('nr_zlecenia') or '').strip()
    klient = (request.form.get('klient') or '').strip()
    oddzial_klienta = (request.form.get('oddzial_klienta') or '').strip()
    indeks_w = (request.form.get('indeks_w') or '').strip()
    ilosc_w = max(1, int(request.form.get('ilosc_w') or 0))
    data_minimalna = (request.form.get('data_minimalna') or '').strip()
    stol_nr = (request.form.get('stol_nr') or '').strip()
    zachowaj = bool(request.form.get('zachowaj_naglowek'))

    if zachowaj:
        session['komp_sticky_nr'] = nr_zlecenia
        session['komp_sticky_klient'] = klient
        session['komp_sticky_oddzial'] = oddzial_klienta
        session['komp_sticky_mhd'] = data_minimalna
        session['komp_sticky_stol'] = stol_nr
        session['komp_sticky_zachowaj'] = True

    if nr_zlecenia and indeks_w:
        duplikat = KompletacjaZamowienieModel.query.filter_by(nr_zlecenia=nr_zlecenia, indeks_w=indeks_w).first()
        if duplikat:
            return redirect(url_for(
                'kompletacja_view', tab='zlecenia', data=data_zlecenia,
                blad=f"Zablokowano duplikat: zlecenie nr {nr_zlecenia} na indeks {indeks_w} zostało już wcześniej dodane (data wysyłki: {duplikat.data_zlecenia})."
            ))

    kw = KompletacjaKatalogWModel.query.get(indeks_w)
    if kw and ilosc_w > 0:
        stol_doc = stol_nr or ("3" if (kw.tryb_palety or "TYLKO_JEDNORODNA") == "MOZNA_LACZYC" else "")
        try:
            prio_val = int(request.form.get("priorytet") or 0)
        except ValueError:
            prio_val = 0
        db.session.add(KompletacjaZamowienieModel(
            data_zlecenia=data_zlecenia,
            nr_zlecenia=nr_zlecenia,
            klient=klient,
            oddzial_klienta=oddzial_klienta,
            indeks_w=kw.indeks_w,
            nazwa_w=kw.nazwa_w,
            ilosc_w=ilosc_w,
            jm=kw.jm or "szt.",
            data_minimalna=data_minimalna,
            stol_nr=stol_doc,
            priorytet=prio_val,
            status="PRZYPISANE" if stol_doc else "NOWE",
            created_by=session.get('pelna_nazwa') or session.get('user'),
            created_at=teraz_pl().isoformat()
        ))
        db.session.commit()
    return redirect(url_for('kompletacja_view', tab='zlecenia', data=data_zlecenia, komunikat=f"Dodano zlecenie {nr_zlecenia} ({indeks_w})."))


@app.route('/kompletacja/ustaw-priorytet', methods=['POST'])
def kompletacja_ustaw_priorytet():
    if 'user' not in session:
        return redirect(url_for('login'))
    zam_id = int(request.form.get('zamowienie_id') or 0)
    data_powrotu = request.form.get('data_powrotu', teraz_pl().strftime('%Y-%m-%d'))
    try:
        prio = int(request.form.get('priorytet') or 0)
    except ValueError:
        prio = 0
    zam = KompletacjaZamowienieModel.query.get(zam_id)
    if zam:
        zam.priorytet = prio
        db.session.commit()
    return redirect(url_for('kompletacja_view', tab='zlecenia', data=data_powrotu, komunikat=f"Zaktualizowano priorytet ({prio}) dla zlecenia {zam.nr_zlecenia or zam.id}."))

@app.route('/kompletacja/usun-zlecenia-grupowo', methods=['POST'])
def kompletacja_usun_zlecenia_grupowo():
    if 'user' not in session:
        return redirect(url_for('login'))
    data_powrotu = request.form.get('data_powrotu', teraz_pl().strftime('%Y-%m-%d'))
    ids_raw = [x.strip() for x in (request.form.get('zam_ids') or '').split(',') if x.strip().isdigit()]
    if not ids_raw:
        return redirect(url_for('kompletacja_view', tab='zlecenia', data=data_powrotu, blad="Nie zaznaczono żadnych zleceń do usunięcia."))
    usunieto = 0
    for sid in ids_raw:
        zam = KompletacjaZamowienieModel.query.get(int(sid))
        if zam:
            db.session.delete(zam)
            usunieto += 1
    db.session.commit()
    return redirect(url_for('kompletacja_view', tab='zlecenia', data=data_powrotu, komunikat=f"Usunięto {usunieto} zaznaczonych zleceń."))

@app.route('/kompletacja/przypisz-grupowo', methods=['POST'])
def kompletacja_przypisz_grupowo():
    if 'user' not in session:
        return redirect(url_for('login'))
    data_powrotu = request.form.get('data_powrotu', teraz_pl().strftime('%Y-%m-%d'))
    ids_raw = [x.strip() for x in (request.form.get('zam_ids') or '').split(',') if x.strip().isdigit()]
    stol_nr = (request.form.get('grupowy_stol_nr') or '').strip()
    prio_raw = (request.form.get('grupowy_priorytet') or '').strip()
    zmien_prio = prio_raw != ''
    try:
        grupowy_prio = int(prio_raw) if zmien_prio else 0
    except ValueError:
        grupowy_prio = 0
        zmien_prio = False

    if not ids_raw:
        return redirect(url_for('kompletacja_view', tab='zlecenia', data=data_powrotu, blad="Nie zaznaczono żadnych zleceń do przypisania."))

    zaktualizowane = 0
    for sid in ids_raw:
        zam = KompletacjaZamowienieModel.query.get(int(sid))
        if zam:
            zam.stol_nr = stol_nr
            if zam.status != 'ZAKONCZONE':
                zam.status = 'PRZYPISANE' if stol_nr else 'NOWE'
            if zmien_prio:
                zam.priorytet = grupowy_prio
            zaktualizowane += 1
    db.session.commit()
    info_stol = f"Stół {stol_nr}" if stol_nr in ['1', '2', '3'] else "Brak stołu"
    return redirect(url_for('kompletacja_view', tab='zlecenia', data=data_powrotu, komunikat=f"Zaktualizowano {zaktualizowane} zaznaczonych zleceń ({info_stol})."))

@app.route('/kompletacja/przypnij-urzadzenie', methods=['POST'])
def kompletacja_przypnij_urzadzenie():
    if 'user' not in session:
        return redirect(url_for('login'))
    stol_nr = (request.form.get('stol_kiosk_nr') or '').strip()
    data_powrotu = request.form.get('data_powrotu', teraz_pl().strftime('%Y-%m-%d'))
    if stol_nr in ['1', '2', '3']:
        session['aktywny_stol'] = stol_nr
        session['kiosk_stol_zablokowany'] = True
        return redirect(url_for('kompletacja_view', tab='stoly', data=data_powrotu, komunikat=f"Urządzenie zostało przypisane do Stołu {stol_nr} w trybie stanowiska."))
    return redirect(url_for('kompletacja_view', tab='stoly', data=data_powrotu, blad="Wybierz prawidłowy numer stołu (1–3)."))

@app.route('/kompletacja/odblokuj-urzadzenie', methods=['POST'])
def kompletacja_odblokuj_urzadzenie():
    if 'user' not in session:
        return redirect(url_for('login'))
    data_powrotu = request.form.get('data_powrotu', teraz_pl().strftime('%Y-%m-%d'))
    session.pop('kiosk_stol_zablokowany', None)
    return redirect(url_for('kompletacja_view', tab='stoly', data=data_powrotu, komunikat="Zdjęto blokadę stanowiska na urządzeniu."))

@app.route('/kompletacja/przypisz-stol', methods=['POST'])
def kompletacja_przypisz_stol():
    if 'user' not in session:
        return redirect(url_for('login'))
    zam_id = int(request.form.get('zamowienie_id') or 0)
    stol_nr = (request.form.get('stol_nr') or '').strip()
    data_powrotu = request.form.get('data_powrotu', teraz_pl().strftime('%Y-%m-%d'))
    zam = KompletacjaZamowienieModel.query.get(zam_id)
    if zam:
        zam.stol_nr = stol_nr
        if zam.status != 'ZAKONCZONE':
            zam.status = 'PRZYPISANE' if stol_nr else 'NOWE'
        db.session.commit()
    return redirect(url_for('kompletacja_view', tab='zlecenia', data=data_powrotu, komunikat="Zaktualizowano przypisanie stołu."))

@app.route('/kompletacja/aktywuj-zlecenie/<int:zam_id>')
def kompletacja_aktywuj_zlecenie(zam_id):
    if 'user' not in session:
        return redirect(url_for('login'))
    data_powrotu = request.args.get('data', teraz_pl().strftime('%Y-%m-%d'))
    zam = KompletacjaZamowienieModel.query.get(zam_id)
    if zam and zam.stol_nr in ['1', '2', '3']:
        session[f'aktywne_zlec_st_{zam.stol_nr}'] = str(zam.id)
        session.modified = True
    return redirect(url_for('kompletacja_view', tab='stoly', data=data_powrotu))

@app.route('/kompletacja/usun-zlecenie/<int:zam_id>')
def kompletacja_usun_zlecenie(zam_id):
    if 'user' not in session:
        return redirect(url_for('login'))
    data_powrotu = request.args.get('data', teraz_pl().strftime('%Y-%m-%d'))
    zam = KompletacjaZamowienieModel.query.get(zam_id)
    if zam:
        db.session.delete(zam)
        db.session.commit()
    return redirect(url_for('kompletacja_view', tab='zlecenia', data=data_powrotu, komunikat="Usunięto zlecenie."))

@app.route('/kompletacja/wozek/ruch', methods=['POST'])
def kompletacja_wozek_ruch():
    if 'user' not in session:
        return redirect(url_for('login'))
    data_powrotu = (request.form.get('data_powrotu') or teraz_pl().strftime('%Y-%m-%d')).strip()
    typ_ruchu = (request.form.get('typ_ruchu') or 'ODLOZENIE').strip()
    raw_qr = (request.form.get('kod_nosnika') or '').strip()
    parsed = _parsuj_qr_nosnika(raw_qr)
    kod_nosnika = (parsed.get('kod_nosnika') or raw_qr).strip()
    indeks_luzu = (request.form.get('indeks_luzu') or parsed.get('indeks_luzu') or '').strip().upper()
    lok_do_raw = (request.form.get('lokalizacja_do') or '').strip()
    ok_lok, lok_do, err_lok = waliduj_i_normalizuj_lokalizacje_wg(lok_do_raw)
    if not ok_lok:
        return redirect(url_for('kompletacja_view', tab='wozek', data=data_powrotu, blad=err_lok))

    try:
        ilosc = max(0, int(request.form.get('ilosc') or parsed.get('ilosc') or 0))
    except ValueError:
        ilosc = 0
    mhd = (request.form.get('data_przydatnosci') or parsed.get('mhd') or '').strip()
    partia = (request.form.get('numer_partii') or parsed.get('partia') or '').strip()
    now_dt = teraz_pl()
    operator = session.get('pelna_nazwa') or session.get('user')

    nosnik = KompletacjaNosnikModel.query.filter_by(kod_nosnika=kod_nosnika).first() if kod_nosnika else None
    lok_z = nosnik.lokalizacja if nosnik else ''

    if not nosnik:
        if not kod_nosnika:
            kod_nosnika = f"NOS-{now_dt.strftime('%Y%m%d%H%M%S')}"
        nosnik = KompletacjaNosnikModel(
            kod_nosnika=kod_nosnika,
            indeks_luzu=indeks_luzu,
            ilosc_poczatkowa=ilosc,
            ilosc_biezaca=ilosc,
            data_przydatnosci=mhd,
            numer_partii=partia,
            lokalizacja=lok_do,
            status='AKTYWNY',
            created_by=operator,
            created_at=now_dt.isoformat(),
            updated_at=now_dt.isoformat()
        )
        db.session.add(nosnik)
    else:
        if indeks_luzu:
            nosnik.indeks_luzu = indeks_luzu
        if ilosc > 0:
            nosnik.ilosc_biezaca = ilosc
        if mhd:
            nosnik.data_przydatnosci = mhd
        if partia:
            nosnik.numer_partii = partia
        nosnik.lokalizacja = lok_do
        nosnik.status = 'AKTYWNY'
        nosnik.updated_at = now_dt.isoformat()

    db.session.add(KompletacjaRuchMagazynowyModel(
        data_ruchu=now_dt.strftime('%Y-%m-%d'),
        godzina=now_dt.strftime('%H:%M'),
        typ_ruchu=typ_ruchu,
        kod_nosnika=kod_nosnika,
        indeks_luzu=nosnik.indeks_luzu or indeks_luzu,
        ilosc=ilosc or nosnik.ilosc_biezaca,
        data_przydatnosci=nosnik.data_przydatnosci or mhd,
        numer_partii=nosnik.numer_partii or partia,
        lokalizacja_z=lok_z,
        lokalizacja_do=lok_do,
        operator=operator
    ))
    db.session.commit()
    return redirect(url_for('kompletacja_view', tab='wozek', data=data_powrotu, komunikat=f"Zapisano ruch {kod_nosnika} → {lok_do}."))

@app.route('/kompletacja/wozek/na-stol', methods=['POST'])
def kompletacja_wozek_na_stol():
    if 'user' not in session:
        return redirect(url_for('login'))
    data_powrotu = (request.form.get('data_powrotu') or teraz_pl().strftime('%Y-%m-%d')).strip()
    kod_nosnika = (request.form.get('kod_nosnika') or '').strip()
    indeks_luzu_form = (request.form.get('indeks_luzu') or '').strip().upper()
    stol_nr = (request.form.get('stol_nr') or '1').strip()
    akcja_lidera = (request.form.get('akcja_lidera') or '0').strip() == '1'
    powod_wymuszenia = (request.form.get('powod_wymuszenia') or '').strip()
    try:
        ilosc_pobrana = max(1, int(request.form.get('ilosc_pobrana') or 1))
    except ValueError:
        ilosc_pobrana = 1

    nosnik = KompletacjaNosnikModel.query.filter_by(kod_nosnika=kod_nosnika).first() if kod_nosnika else None
    indeks_luzu = (nosnik.indeks_luzu if nosnik else indeks_luzu_form or '').strip().upper()

    # Sprawdź aktywne zlecenie na stole (zgodność L z listą dozwolonych L dla W)
    zlec_stol = KompletacjaZamowienieModel.query.filter_by(data_zlecenia=data_powrotu, stol_nr=stol_nr).filter(KompletacjaZamowienieModel.status != 'ZAKONCZONE').order_by(KompletacjaZamowienieModel.priorytet.desc(), KompletacjaZamowienieModel.id.asc()).first()
    indeks_w_doc = zlec_stol.indeks_w if zlec_stol else ''
    if zlec_stol and indeks_luzu:
        dozwolone_l = _pobierz_dozwolone_luzy_dla_w(zlec_stol.indeks_w)
        if dozwolone_l and indeks_luzu not in dozwolone_l:
            if not akcja_lidera:
                return redirect(url_for('kompletacja_view', tab='wozek', data=data_powrotu, blad=f"NIEZGODNOŚĆ: Luz {indeks_luzu} nie należy do wyrobu {zlec_stol.indeks_w} na Stole {stol_nr}!"))
            if not powod_wymuszenia:
                return redirect(url_for('kompletacja_view', tab='wozek', data=data_powrotu, blad="Wymuszenie lidera wymaga wpisania powodu niezgodności."))

    now_dt = teraz_pl()
    operator = session.get('pelna_nazwa') or session.get('user')
    lok_z = nosnik.lokalizacja if nosnik else ''
    info_msg = ""

    if nosnik:
        nowa_il = max(0, int(nosnik.ilosc_biezaca or 0) - ilosc_pobrana)
        nosnik.ilosc_biezaca = nowa_il
        nosnik.updated_at = now_dt.isoformat()
        if nowa_il == 0:
            nosnik.status = 'ZUZYTY'
            info_msg = f" Zużyto nośnik {nosnik.kod_nosnika} — usunięto z aktywnych."
        else:
            info_msg = f" Pomniejszono stan nośnika {nosnik.kod_nosnika} do {nowa_il} szt."
    else:
        info_msg = " Uwaga: brak kodu/stanu nośnika w bazie — kompletacja nie jest blokowana, na stole uzupełnij partię i MHD."

    db.session.add(KompletacjaRuchMagazynowyModel(
        data_ruchu=now_dt.strftime('%Y-%m-%d'),
        godzina=now_dt.strftime('%H:%M'),
        typ_ruchu='POBRANIE_NA_STOL',
        kod_nosnika=kod_nosnika,
        indeks_luzu=indeks_luzu,
        ilosc=ilosc_pobrana,
        data_przydatnosci=nosnik.data_przydatnosci if nosnik else '',
        numer_partii=nosnik.numer_partii if nosnik else '',
        lokalizacja_z=lok_z,
        lokalizacja_do=f"STOL-{stol_nr}",
        stol_docelowy=stol_nr,
        indeks_w_docelowy=indeks_w_doc,
        wymuszono_lider=akcja_lidera,
        powod_wymuszenia=powod_wymuszenia,
        operator=operator
    ))
    db.session.commit()
    return redirect(url_for('kompletacja_view', tab='wozek', data=data_powrotu, komunikat=f"Pobrano {ilosc_pobrana} szt. na Stół {stol_nr}.{info_msg}"))

@app.route('/kompletacja/zatwierdz-mix-zbiorczo', methods=['POST'])
def kompletacja_zatwierdz_mix_zbiorczo():
    if 'user' not in session:
        return redirect(url_for('login'))
    data_powrotu = request.form.get('data_powrotu', teraz_pl().strftime('%Y-%m-%d'))
    paleta_mix = (request.form.get('paleta_mix') or '').strip()
    zmiana = (request.form.get('zmiana') or '1').strip()
    uwagi = (request.form.get('uwagi') or '').strip()
    kotwica = (request.form.get('kotwica') or '').strip()
    operator_login = session.get('pelna_nazwa') or session.get('user')
    now_dt = teraz_pl()
    godzina = now_dt.strftime('%H:%M')

    entry_keys = request.form.getlist('entry_keys[]')
    zapisano_w = 0
    niekompletne_w = []

    for ek in entry_keys:
        zam_id_raw = (request.form.get(f'zam_id_{ek}') or '').strip()
        if not zam_id_raw.isdigit():
            continue
        zam = KompletacjaZamowienieModel.query.get(int(zam_id_raw))
        if not zam or zam.status == 'ZAKONCZONE':
            continue

        try:
            ilosc_pak = int(request.form.get(f'ilosc_{ek}') or 0)
        except ValueError:
            ilosc_pak = 0

        l_indeksy = request.form.getlist(f'l_indeks_{ek}[]')
        l_nazwy = request.form.getlist(f'l_nazwa_{ek}[]')
        l_przeliczniki = request.form.getlist(f'l_przelicznik_{ek}[]')
        l_mhd = request.form.getlist(f'l_mhd_{ek}[]')
        l_partie = request.form.getlist(f'l_partia_{ek}[]')

        # Kryterium zapisu: ilosc > 0 oraz WSZYSTKIE L przypisane do tego W muszą mieć niepuste MHD i niepustą partię
        if ilosc_pak <= 0:
            niekompletne_w.append(zam.indeks_w)
            continue

        if l_indeksy:
            kompletne = True
            for i_l in range(len(l_indeksy)):
                m_val = (l_mhd[i_l] if i_l < len(l_mhd) else '').strip()
                p_val = (l_partie[i_l] if i_l < len(l_partie) else '').strip()
                if not m_val or not p_val:
                    kompletne = False
                    break
            if not kompletne:
                niekompletne_w.append(zam.indeks_w)
                continue

        kw = KompletacjaKatalogWModel.query.get(zam.indeks_w)
        grupa_id = f"MIX_{zam.id}_{now_dt.strftime('%Y%m%d%H%M%S')}"

        if l_indeksy:
            for i_l, idx_l in enumerate(l_indeksy):
                try:
                    przel = max(1, int(l_przeliczniki[i_l]))
                except (ValueError, IndexError):
                    przel = 1
                db.session.add(KompletacjaHistoriaModel(
                    zamowienie_id=zam.id,
                    grupa_pakowania_id=grupa_id,
                    data_kompletacji=data_powrotu,
                    godzina=godzina,
                    zmiana=zmiana,
                    stol_nr='3',
                    nr_zlecenia=zam.nr_zlecenia or '',
                    klient=zam.klient or '',
                    oddzial_klienta=zam.oddzial_klienta or '',
                    firma_transportowa=zam.firma_transportowa or '',
                    rodzaj_kompletacji='MIX_LUZOW',
                    indeks_w=zam.indeks_w,
                    nazwa_w=zam.nazwa_w,
                    indeks_luzu=idx_l,
                    nazwa_luzu=(l_nazwy[i_l] if i_l < len(l_nazwy) else '').strip(),
                    ilosc_luzu_spakowana=ilosc_pak * przel,
                    ilosc_zamowiona=zam.ilosc_w,
                    ilosc_spakowana=ilosc_pak,
                    jm=zam.jm or 'szt.',
                    data_minimalna=zam.data_minimalna or '',
                    data_przydatnosci_spakowana=(l_mhd[i_l] if i_l < len(l_mhd) else '').strip(),
                    numer_partii=(l_partie[i_l] if i_l < len(l_partie) else '').strip(),
                    paleta_mix=paleta_mix,
                    karton_okar=kw.karton_okar if kw else '',
                    wieczko_okaw=kw.wieczko_okaw if kw else '',
                    typ_palety=kw.typ_palety if kw else '',
                    operator=operator_login,
                    uwagi=uwagi
                ))
        else:
            db.session.add(KompletacjaHistoriaModel(
                zamowienie_id=zam.id,
                grupa_pakowania_id=grupa_id,
                data_kompletacji=data_powrotu,
                godzina=godzina,
                zmiana=zmiana,
                stol_nr='3',
                nr_zlecenia=zam.nr_zlecenia or '',
                klient=zam.klient or '',
                oddzial_klienta=zam.oddzial_klienta or '',
                firma_transportowa=zam.firma_transportowa or '',
                rodzaj_kompletacji='MIX_LUZOW',
                indeks_w=zam.indeks_w,
                nazwa_w=zam.nazwa_w,
                indeks_luzu='',
                nazwa_luzu='',
                ilosc_luzu_spakowana=ilosc_pak,
                ilosc_zamowiona=zam.ilosc_w,
                ilosc_spakowana=ilosc_pak,
                jm=zam.jm or 'szt.',
                data_minimalna=zam.data_minimalna or '',
                data_przydatnosci_spakowana='',
                numer_partii='',
                paleta_mix=paleta_mix,
                karton_okar=kw.karton_okar if kw else '',
                wieczko_okaw=kw.wieczko_okaw if kw else '',
                typ_palety=kw.typ_palety if kw else '',
                operator=operator_login,
                uwagi=uwagi
            ))

        zam.ilosc_spakowana = int(zam.ilosc_spakowana or 0) + ilosc_pak
        if zam.ilosc_spakowana >= int(zam.ilosc_w or 0):
            zam.status = 'ZAKONCZONE'
        else:
            zam.status = 'W_TRAKCIE'
        zapisano_w += 1

    if zapisano_w > 0:
        db.session.commit()
        msg = f"Zapisano {zapisano_w} z {len(entry_keys)} pozycji na {paleta_mix or 'palecie MIX'}."
        if niekompletne_w:
            msg += f" Pozostawiono do uzupełnienia (brak MHD lub partii L): {', '.join(niekompletne_w)}."
        target = url_for('kompletacja_view', tab='stoly', data=data_powrotu, komunikat=msg)
    else:
        target = url_for('kompletacja_view', tab='stoly', data=data_powrotu, blad="Nie zapisano żadnej pozycji — uzupełnij Data MHD oraz Partia L dla przynajmniej jednego wyrobu W.")

    if kotwica:
        target += f"#{kotwica}"
    return redirect(target)

@app.route('/kompletacja/zatwierdz-pakowanie', methods=['POST'])
def kompletacja_zatwierdz_pakowanie():
    if 'user' not in session:
        return redirect(url_for('login'))
    data_powrotu = request.form.get('data_powrotu', teraz_pl().strftime('%Y-%m-%d'))
    try:
        zam_id = int(request.form.get('zamowienie_id') or 0)
        stol_nr = (request.form.get('stol_nr') or '1').strip()
        ilosc_pakowana = max(1, int(request.form.get('ilosc_pakowana') or 0))
        zmiana = (request.form.get('zmiana') or '1').strip()
        paleta_mix = (request.form.get('paleta_mix') or '').strip()
        rodzaj_komp = (request.form.get('rodzaj_kompletacji') or 'JEDNORODNE').strip()
        uwagi = (request.form.get('uwagi') or '').strip()

        zam = KompletacjaZamowienieModel.query.get(zam_id)
        if not zam:
            return redirect(url_for('kompletacja_view', tab='stoly', data=data_powrotu, blad="Nie znaleziono zlecenia."))

        kw = KompletacjaKatalogWModel.query.get(zam.indeks_w)
        zam.rodzaj_kompletacji = rodzaj_komp
        l_indeksy = request.form.getlist('l_indeks[]')
        l_nazwy = request.form.getlist('l_nazwa[]')
        l_przeliczniki = request.form.getlist('l_przelicznik[]')
        l_mhds = request.form.getlist('l_mhd[]')
        l_partie = request.form.getlist('l_partia[]')
        l_ilosci_reczne = request.form.getlist('l_ilosc_reczna[]')

        now_dt = teraz_pl()
        grupa_id = f"PKG-{zam.id}-{now_dt.strftime('%Y%m%d%H%M%S')}"
        godz_str = now_dt.strftime('%H:%M')
        operator_name = session.get('pelna_nazwa') or session.get('user')

        pozycje_l = []
        if l_indeksy:
            for i, code_l in enumerate(l_indeksy):
                c_l = (code_l or '').strip()
                if not c_l:
                    continue
                n_l = (l_nazwy[i] if i < len(l_nazwy) else '').strip()
                try:
                    przel = max(1, int(l_przeliczniki[i]))
                except (ValueError, IndexError):
                    przel = 1
                reczna_raw = (l_ilosci_reczne[i] if i < len(l_ilosci_reczne) else '').strip()
                ilosc_l = int(reczna_raw) if reczna_raw.isdigit() and int(reczna_raw) > 0 else (ilosc_pakowana * przel)
                mhd_l = (l_mhds[i] if i < len(l_mhds) else '').strip()
                partia_l = (l_partie[i] if i < len(l_partie) else '').strip()
                pozycje_l.append((c_l, n_l, ilosc_l, mhd_l, partia_l))
        else:
            pozycje_l.append((kw.indeks_luzu if kw else '', '', ilosc_pakowana, zam.data_minimalna, ''))

        for c_l, n_l, ilosc_l, mhd_l, partia_l in pozycje_l:
            db.session.add(KompletacjaHistoriaModel(
                zamowienie_id=zam.id,
                grupa_pakowania_id=grupa_id,
                data_kompletacji=data_powrotu,
                godzina=godz_str,
                zmiana=zmiana,
                stol_nr=stol_nr,
                nr_zlecenia=zam.nr_zlecenia,
                klient=zam.klient,
                oddzial_klienta=zam.oddzial_klienta,
                firma_transportowa=zam.firma_transportowa or '',
                rodzaj_kompletacji=rodzaj_komp,
                indeks_w=zam.indeks_w,
                nazwa_w=zam.nazwa_w,
                indeks_luzu=c_l,
                nazwa_luzu=n_l,
                ilosc_luzu_spakowana=ilosc_l,
                ilosc_zamowiona=zam.ilosc_w,
                ilosc_spakowana=ilosc_pakowana,
                jm=zam.jm or 'szt.',
                data_minimalna=zam.data_minimalna,
                data_przydatnosci_spakowana=mhd_l,
                numer_partii=partia_l,
                paleta_mix=paleta_mix,
                karton_okar=kw.karton_okar if kw else '',
                wieczko_okaw=kw.wieczko_okaw if kw else '',
                typ_palety=kw.typ_palety if kw else '',
                operator=operator_name,
                uwagi=uwagi
            ))

        zam.ilosc_spakowana = int(zam.ilosc_spakowana or 0) + ilosc_pakowana
        if zam.ilosc_spakowana >= zam.ilosc_w:
            zam.status = 'ZAKONCZONE'
        else:
            zam.status = 'PRZYPISANE'

        db.session.commit()
        return redirect(url_for('kompletacja_view', tab='stoly', data=data_powrotu, komunikat=f"Zatwierdzono spakowanie {ilosc_pakowana} {zam.jm} wyrobu {zam.indeks_w} na Stole {stol_nr}."))
    except Exception as exc:
        db.session.rollback()
        return redirect(url_for('kompletacja_view', tab='stoly', data=data_powrotu, blad=f"Błąd zapisu kompletacji: {str(exc)}"))

@app.route('/kompletacja/raport-palety/<data_raportu>')
def kompletacja_raport_palety_excel(data_raportu):
    if 'user' not in session:
        return redirect(url_for('login'))
    przewoznik_filtr = (request.args.get('przewoznik') or '').strip()

    katalog_w = KompletacjaKatalogWModel.query.all()
    katalog_w_map = {kw.indeks_w: kw for kw in katalog_w}
    zamowienia_dnia = KompletacjaZamowienieModel.query.filter_by(data_zlecenia=data_raportu).order_by(
        KompletacjaZamowienieModel.firma_transportowa.asc(),
        KompletacjaZamowienieModel.nr_zlecenia.asc(),
        KompletacjaZamowienieModel.id.asc()
    ).all()

    if przewoznik_filtr and przewoznik_filtr.upper() != 'WSZYSCY':
        zamowienia_dnia = [
            z for z in zamowienia_dnia
            if ((z.firma_transportowa or '').strip() or 'Brak przewoźnika').lower() == przewoznik_filtr.lower()
        ]

    # Grupowanie per operator logistyczny oraz per (operator, nr_zlecenia)
    ops_summary = {}
    orders_map = {}

    for z in zamowienia_dnia:
        op_name = (z.firma_transportowa or '').strip() or 'Brak przewoźnika'
        nr_z = (z.nr_zlecenia or f'ID-{z.id}').strip()
        kw_z = katalog_w_map.get(z.indeks_w)
        miejsca_z, kartony_z, kat_miejsca = _oblicz_miejsca_paletowe_w(kw_z, z.ilosc_w, z.jm)

        if op_name not in ops_summary:
            ops_summary[op_name] = {
                'operator': op_name,
                'zlecenia_set': set(),
                'jednorodne': 0,
                'mix': 0,
                'przekladki_mix': 0,
                'kartony': 0,
                'brak_danych': 0
            }
        op_rec = ops_summary[op_name]
        op_rec['zlecenia_set'].add(nr_z)
        op_rec['kartony'] += kartony_z

        ord_key = (op_name, nr_z)
        if ord_key not in orders_map:
            orders_map[ord_key] = {
                'data_wysylki': data_raportu,
                'operator': op_name,
                'nr_zlecenia': nr_z,
                'klient': z.klient or '',
                'oddzial': z.oddzial_klienta or '',
                'jednorodne': 0,
                'mix': 0,
                'przekladki_mix': 0,
                'kartony': 0,
                'brak_danych': 0,
                'szczegoly_jedn': [],
                'zam_mix': []
            }
        ord_rec = orders_map[ord_key]
        ord_rec['kartony'] += kartony_z

        if kat_miejsca == 'jednorodna' and miejsca_z is not None:
            ord_rec['jednorodne'] += miejsca_z
            op_rec['jednorodne'] += miejsca_z
            typ_pal = (kw_z.typ_palety if kw_z and kw_z.typ_palety else 'EUR')
            ord_rec['szczegoly_jedn'].append(f"{z.indeks_w}: {kartony_z} kt / {miejsca_z} pal. {typ_pal}")
        elif kat_miejsca == 'mix_paletowy':
            ma_h_i_k = bool(kw_z and int(kw_z.kartony_na_warstwie or 0) > 0 and float(kw_z.wysokosc_warstwy_cm or 0.0) > 0.0)
            if ma_h_i_k:
                ord_rec['zam_mix'].append(z)
            else:
                ord_rec['brak_danych'] += 1
                op_rec['brak_danych'] += 1
                ord_rec['szczegoly_jedn'].append(f"{z.indeks_w}: {kartony_z} kt (brak wys. warstwy MIX)")
        else:
            ord_rec['brak_danych'] += 1
            op_rec['brak_danych'] += 1
            ord_rec['szczegoly_jedn'].append(f"{z.indeks_w}: {kartony_z} kt (brak paletyzacji)")

    # Oblicz palety MIX w obrębie każdego zlecenia (wraz z liczbą przekładek/palet pośrednich)
    for ord_key, ord_rec in orders_map.items():
        if ord_rec['zam_mix']:
            wynik_mix = _oblicz_palety_mix_dla_zlecenia(ord_rec['zam_mix'], katalog_w_map)
            ord_rec['mix'] = len(wynik_mix)
            przekl_cnt = sum(max(0, len(mp['bloki']) - 1) for mp in wynik_mix)
            ord_rec['przekladki_mix'] = przekl_cnt
            ops_summary[ord_rec['operator']]['mix'] += len(wynik_mix)
            ops_summary[ord_rec['operator']]['przekladki_mix'] += przekl_cnt
            mix_lines = []
            for idx_mp, mp in enumerate(wynik_mix, 1):
                mix_lines.append(f"MIX #{idx_mp} ({mp['wysokosc_cm']} cm):")
                for blk_txt in mp['bloki']:
                    mix_lines.append(f"{blk_txt}")
            ord_rec['szczegoly_mix'] = mix_lines
        else:
            ord_rec['szczegoly_mix'] = []

    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "Podsumowanie_Operator"

    fill_hdr = PatternFill(start_color="4C1D95", end_color="4C1D95", fill_type="solid")
    fill_tot = PatternFill(start_color="EDE9FE", end_color="EDE9FE", fill_type="solid")
    font_hdr = Font(color="FFFFFF", bold=True)
    font_bold = Font(bold=True)
    thin = Side(border_style="thin", color="CBD5E1")
    border_cell = Border(left=thin, right=thin, top=thin, bottom=thin)

    headers_1 = [
        "Data wysyłki", "Operator logistyczny", "Liczba zleceń",
        "Palety jednorodne", "Palety MIX", "Razem miejsc paletowych",
        "Kartony łącznie", "Brak danych (poz.)"
    ]
    ws1.append(headers_1)
    for c in ws1[1]:
        c.fill = fill_hdr
        c.font = font_hdr
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border_cell

    r_idx = 2
    tot_mix_1 = 0
    tot_przekl_1 = 0
    for op_name in sorted(ops_summary.keys()):
        rec = ops_summary[op_name]
        razem_pal = rec['jednorodne'] + rec['mix']
        tot_mix_1 += rec['mix']
        tot_przekl_1 += rec['przekladki_mix']
        mix_col_val = f"{rec['mix']}+{rec['przekladki_mix']}" if rec['mix'] > 0 else "0"
        ws1.append([
            data_raportu, op_name, len(rec['zlecenia_set']),
            rec['jednorodne'], mix_col_val, razem_pal,
            rec['kartony'], rec['brak_danych']
        ])
        for col_i in range(1, 9):
            cell = ws1.cell(row=r_idx, column=col_i)
            cell.border = border_cell
            if col_i >= 3:
                cell.alignment = Alignment(horizontal="center")
        r_idx += 1

    # Wiersz sumy
    ws1.append([
        f"RAZEM ({data_raportu})", "Wszyscy operatorzy" if not przewoznik_filtr else przewoznik_filtr,
        f"=SUM(C2:C{r_idx-1})" if r_idx > 2 else 0,
        f"=SUM(D2:D{r_idx-1})" if r_idx > 2 else 0,
        f"{tot_mix_1}+{tot_przekl_1}" if tot_mix_1 > 0 else "0",
        f"=SUM(F2:F{r_idx-1})" if r_idx > 2 else 0,
        f"=SUM(G2:G{r_idx-1})" if r_idx > 2 else 0,
        f"=SUM(H2:H{r_idx-1})" if r_idx > 2 else 0,
    ])
    for col_i in range(1, 9):
        cell = ws1.cell(row=r_idx, column=col_i)
        cell.fill = fill_tot
        cell.font = font_bold
        cell.border = border_cell
        if col_i >= 3:
            cell.alignment = Alignment(horizontal="center")

    for col_l, w in [("A", 14), ("B", 28), ("C", 15), ("D", 18), ("E", 14), ("F", 22), ("G", 16), ("H", 18)]:
        ws1.column_dimensions[col_l].width = w

    # Arkusz 2: Zlecenia i Palety (Szczegóły)
    ws2 = wb.create_sheet(title="Zlecenia_i_Palety")
    headers_2 = [
        "Data wysyłki", "Operator logistyczny", "Nr zlecenia", "Klient / Oddział",
        "Rodzaj palet", "Palety jednorodne", "Palety MIX", "Palet na zlecenie (razem)",
        "Kartony", "Szczegóły palet na zleceniu"
    ]
    ws2.append(headers_2)
    for c in ws2[1]:
        c.fill = fill_hdr
        c.font = font_hdr
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border_cell

    r2 = 2
    tot_mix_2 = 0
    tot_przekl_2 = 0
    for ord_key in sorted(orders_map.keys()):
        o = orders_map[ord_key]
        razem_o = o['jednorodne'] + o['mix']
        tot_mix_2 += o['mix']
        tot_przekl_2 += o['przekladki_mix']
        if o['jednorodne'] > 0 and o['mix'] > 0:
            rodzaj = "Jednorodna + MIX"
        elif o['mix'] > 0:
            rodzaj = "MIX"
        elif o['jednorodne'] > 0:
            rodzaj = "Jednorodna"
        else:
            rodzaj = "Brak danych"
        kli_txt = f"{o['klient']} ({o['oddzial']})" if o['oddzial'] else o['klient']
        szczegoly = "\n".join(o['szczegoly_mix'] + o['szczegoly_jedn'])
        mix_g_val = f"{o['mix']}+{o['przekladki_mix']}" if o['mix'] > 0 else "0"
        ws2.append([
            o['data_wysylki'], o['operator'], o['nr_zlecenia'], kli_txt,
            rodzaj, o['jednorodne'], mix_g_val, razem_o,
            o['kartony'], szczegoly
        ])
        n_lines = szczegoly.count("\n") + 1 if szczegoly else 1
        ws2.row_dimensions[r2].height = max(20, n_lines * 15.5)
        for col_i in range(1, 11):
            cell = ws2.cell(row=r2, column=col_i)
            cell.border = border_cell
            if col_i in [5, 6, 7, 8, 9]:
                cell.alignment = Alignment(horizontal="center", vertical="top")
            elif col_i == 10:
                cell.alignment = Alignment(wrap_text=True, vertical="top")
            else:
                cell.alignment = Alignment(vertical="top")
        r2 += 1

    ws2.append([
        f"RAZEM ({data_raportu})", "", "", "", "",
        f"=SUM(F2:F{r2-1})" if r2 > 2 else 0,
        f"{tot_mix_2}+{tot_przekl_2}" if tot_mix_2 > 0 else "0",
        f"=SUM(H2:H{r2-1})" if r2 > 2 else 0,
        f"=SUM(I2:I{r2-1})" if r2 > 2 else 0,
        ""
    ])
    for col_i in range(1, 11):
        cell = ws2.cell(row=r2, column=col_i)
        cell.fill = fill_tot
        cell.font = font_bold
        cell.border = border_cell
        if col_i in [6, 7, 8, 9]:
            cell.alignment = Alignment(horizontal="center")

    for col_l, w in [("A", 14), ("B", 24), ("C", 14), ("D", 32), ("E", 16), ("F", 16), ("G", 13), ("H", 22), ("I", 12), ("J", 78)]:
        ws2.column_dimensions[col_l].width = w

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    suf = f"_{re.sub(r'[^A-Za-z0-9_-]+', '_', przewoznik_filtr)}" if przewoznik_filtr and przewoznik_filtr.upper() != 'WSZYSCY' else ""
    return send_file(
        out,
        as_attachment=True,
        download_name=f"Raport_Miejsc_Paletowych_{data_raportu}{suf}.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

@app.route('/kompletacja/raport/<data_raportu>')
def kompletacja_raport_excel(data_raportu):
    if 'user' not in session:
        return redirect(url_for('login'))
    wpisy = KompletacjaHistoriaModel.query.filter_by(data_kompletacji=data_raportu).order_by(KompletacjaHistoriaModel.id.asc()).all()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"Kompletacja_{data_raportu}"
    headers = [
        "LP", "Data", "Godzina", "Zmiana", "Stół", "Nr Zlecenia", "Klient", "Oddział", "Firma Transportowa", "Rodzaj W/Kartonu",
        "Indeks W", "Nazwa W", "Ilość Spakowana W", "j.m.",
        "Indeks Luzu (L)", "Nazwa Luzu (L)", "Ilość Luzu (L)",
        "Min. MHD Klienta", "Spakowana Data MHD (L)", "Numer Partii (L)",
        "Typ Palety", "Karton (OKAR)", "Wieczko (OKAW)", "Paleta MIX", "Operator", "Uwagi"
    ]
    ws.append(headers)
    fill_h = PatternFill(start_color="4C1D95", end_color="4C1D95", fill_type="solid")
    font_h = Font(color="FFFFFF", bold=True)
    for cell in ws[1]:
        cell.fill = fill_h
        cell.font = font_h
        cell.alignment = Alignment(horizontal="center")
    for idx, h in enumerate(wpisy, 1):
        ws.append([
            idx, h.data_kompletacji, h.godzina, h.zmiana, h.stol_nr, h.nr_zlecenia, h.klient, h.oddzial_klienta, h.firma_transportowa, h.rodzaj_kompletacji,
            h.indeks_w, h.nazwa_w, h.ilosc_spakowana, h.jm,
            h.indeks_luzu, h.nazwa_luzu, h.ilosc_luzu_spakowana,
            h.data_minimalna, h.data_przydatnosci_spakowana, h.numer_partii,
            h.typ_palety, h.karton_okar, h.wieczko_okaw, h.paleta_mix, h.operator, h.uwagi
        ])
    for col in ws.columns:
        ws.column_dimensions[openpyxl.utils.get_column_letter(col[0].column)].width = max(max(len(str(cell.value or '')) for cell in col) + 4, 14)
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name=f"Raport_Kompletacji_{data_raportu}.xlsx", mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

@app.route('/')
def index():
    if 'user' not in session:
        return redirect(url_for('login'))
    dostep = session.get('dostep', [])
    role = session.get('rola')
    if not czy_ma_dostep_do_modulu(dostep, role, 'koncowki'):
        if czy_ma_dostep_do_modulu(dostep, role, 'produkcja'):
            return redirect(url_for('produkcja_view'))
        if czy_ma_dostep_do_modulu(dostep, role, 'kompletacja'):
            return redirect(url_for('kompletacja_view'))
    session['modul'] = 'koncowki'
    t, lang = get_lang_dict()
    user = session.get('user')
    pelna_nazwa = session.get('pelna_nazwa')
    wypr_zmiana = session.get('wybrana_zmiana')
    can_access_produkcja = czy_ma_dostep_do_modulu(dostep, role, 'produkcja')
    can_access_kompletacja = czy_ma_dostep_do_modulu(dostep, role, 'kompletacja')
    if not wypr_zmiana:
        return render_template_string(
            KONCOWKI_TEMPLATE, t=t, lang=lang, nosniki_aktywne=[], ruchy_magazynowe=[], wypr_zmiana=None, user=user, role=role,
            pelna_nazwa=pelna_nazwa, dostep=dostep,
            can_access_produkcja=can_access_produkcja, can_access_kompletacja=can_access_kompletacja,
            produkty_json="{}", posortowane_kody=[], plan_json="{}", plan_wybrany_podglad={},
            plan_meta_wybrany={}, plan_mhd_daty={}, wykonane_dla_wybranej_daty_planu={},
            wykonane_plan_z1={}, wykonane_plan_z2={}, wykonane_prog_z1={}, wykonane_prog_z2={},
            filtr_linia_plan="", linia_plan_aktywny={}, linie_plan_all={}, zrealizowane_json="{}",
            zapotrzebowanie_opakowan=[], partie_opakowan_json="{}", lista_luzow=[], stany_luzow_rows=[]
        )
    linia = request.args.get('linia', session.get('aktywna_linia', '1'))
    session['aktywna_linia'] = linia
    now_pl = teraz_pl()
    dzis = now_pl.strftime('%Y-%m-%d')
    wybrana_data = request.args.get('wybrana_data', dzis) if role == 'admin' else dzis
    min_data = (now_pl + timedelta(days=4)).strftime('%Y-%m-%d')
    dof = now_pl.timetuple().tm_yday
    domyslna_partia = f"{dof}/{wypr_zmiana}/{linia}"
    error_msg = session.pop('error_msg', None)
    produkty_baza, posortowane_kody = pobierz_posortowane_produkty()
    linie_plan_info = pobierz_linie_plan_info(dzis)
    linia_plan_aktywny = linie_plan_info.get(str(linia), {})
    # Pobieraj tylko potrzebne daty zamiast całej historii z PostgreSQL (oszczędność Egress w Supabase)
    daty_plan_rows = db.session.query(PlanModel.data).distinct().all()
    dostepne_daty_planu = sorted([r[0] for r in daty_plan_rows if r[0]], reverse=True)
    wybrana_data_planu = request.args.get('wybrana_data_planu', dostepne_daty_planu[0] if dostepne_daty_planu else dzis)
    if wybrana_data_planu not in dostepne_daty_planu and dostepne_daty_planu:
        wybrana_data_planu = dostepne_daty_planu[0]

    daty_wpisow_rows = db.session.query(WpisProdukcyjnyModel.data).distinct().all()
    dostepne_daty_wpisow = sorted(list(set([r[0] for r in daty_wpisow_rows if r[0]] + [dzis])), reverse=True)
    dostepne_daty_wpisow_lub_planu = sorted(list(set(dostepne_daty_planu + dostepne_daty_wpisow + [dzis])), reverse=True)

    wybrana_data_progress = request.args.get('wybrana_data_progress', dzis)
    if wybrana_data_progress not in dostepne_daty_wpisow_lub_planu and dostepne_daty_wpisow_lub_planu:
        wybrana_data_progress = dostepne_daty_wpisow_lub_planu[0]
    wybrana_data_wydajnosc = request.args.get('wybrana_data_wydajnosc', dzis)
    if wybrana_data_wydajnosc not in dostepne_daty_wpisow and dostepne_daty_wpisow:
        wybrana_data_wydajnosc = dostepne_daty_wpisow[0]

    potrzebne_daty_plan = {dzis, wybrana_data_planu, wybrana_data_progress}
    plan_produkcyjny = {}
    plan_meta_all = {}
    for pl in PlanModel.query.filter(PlanModel.data.in_(list(potrzebne_daty_plan))).all():
        plan_produkcyjny.setdefault(pl.data, {})[pl.kod] = pl.ilosc
        plan_meta_all.setdefault(pl.data, {})[pl.kod] = {
            "linia": pl.linia or "", "zmiana": pl.zmiana or "",
            "uwagi": pl.uwagi or "", "przyczyna_rozbieznosci": pl.przyczyna_rozbieznosci or ""
        }

    filtr_linia_plan = (request.args.get('filtr_linia_plan') or '').strip()
    plan_meta_wybrany = plan_meta_all.get(wybrana_data_planu, {})
    plan_wybrany_podglad_raw = plan_produkcyjny.get(wybrana_data_planu, {})
    if filtr_linia_plan:
        plan_wybrany_podglad_raw = {k: v for k, v in plan_wybrany_podglad_raw.items() if plan_meta_wybrany.get(k, {}).get("linia", "") == filtr_linia_plan}
    plan_wybrany_podglad = {k: plan_wybrany_podglad_raw[k] for k in sorted(plan_wybrany_podglad_raw.keys(), key=klucz_sortowania_kodu)}
    zapotrzebowanie_opakowan, partie_opakowan_dict = oblicz_zapotrzebowanie_opakowan(wybrana_data_planu, produkty_baza, plan_produkcyjny.get(wybrana_data_planu, {}))
    lista_luzow, stany_luzow_rows = pobierz_liste_luzow_i_stany(produkty_baza, plan_produkcyjny.get(wybrana_data_planu, {}))
    plan_mhd_daty = {}
    try:
        dt_plan_base = datetime.strptime(wybrana_data_planu, '%Y-%m-%d')
    except Exception:
        dt_plan_base = datetime.strptime(dzis, '%Y-%m-%d')
    for kod_p in plan_wybrany_podglad.keys():
        mhd_dni = int(produkty_baza.get(kod_p, {}).get("mhd_max") or 0)
        plan_mhd_daty[kod_p] = (dt_plan_base + timedelta(days=mhd_dni)).strftime('%Y-%m-%d') if mhd_dni > 0 else "-"

    potrzebne_daty_wpisow = {dzis, wybrana_data, wybrana_data_planu, wybrana_data_progress, wybrana_data_wydajnosc}
    wpisy_baza_wszystkie = [{
        "id": w.id, "data": w.data, "linia": w.linia, "zmiana": w.zmiana, "kod": w.kod,
        "nazwa": w.nazwa, "odbiorca": w.odbiorca, "ilosc": w.ilosc, "data_przyd": w.data_przyd,
        "partia_prod": w.partia_prod, "etykieta_gora": w.etykieta_gora, "etykieta_dol": w.etykieta_dol,
        "czas_start": w.czas_start, "czas_koniec": w.czas_koniec, "operator": w.operator
    } for w in WpisProdukcyjnyModel.query.filter(WpisProdukcyjnyModel.data.in_(list(potrzebne_daty_wpisow))).all()]

    wykonane_dla_wybranej_daty_planu, wykonane_plan_z1, wykonane_plan_z2 = {}, {}, {}
    for w in wpisy_baza_wszystkie:
        if w['data'] == wybrana_data_planu:
            il = int(w['ilosc'])
            wykonane_dla_wybranej_daty_planu[w['kod']] = wykonane_dla_wybranej_daty_planu.get(w['kod'], 0) + il
            if str(w['zmiana']) == '1': wykonane_plan_z1[w['kod']] = wykonane_plan_z1.get(w['kod'], 0) + il
            elif str(w['zmiana']) == '2': wykonane_plan_z2[w['kod']] = wykonane_plan_z2.get(w['kod'], 0) + il

    zrealizowane_z_datami = {}
    for w in wpisy_baza_wszystkie:
        zrealizowane_z_datami.setdefault(w['data'], {})[w['kod']] = zrealizowane_z_datami.get(w['data'], {}).get(w['kod'], 0) + int(w['ilosc'])
    plan_wybrany_prog_raw = plan_produkcyjny.get(wybrana_data_progress, {})
    plan_wybrany_prog = {k: plan_wybrany_prog_raw[k] for k in sorted(plan_wybrany_prog_raw.keys(), key=klucz_sortowania_kodu)}
    suma_planu_calkowita_prog = sum(int(v) for v in plan_wybrany_prog.values())
    wykonane_dla_wybranej_daty_prog, wykonane_prog_z1, wykonane_prog_z2 = {}, {}, {}
    for w in wpisy_baza_wszystkie:
        if w['data'] == wybrana_data_progress:
            il = int(w['ilosc'])
            wykonane_dla_wybranej_daty_prog[w['kod']] = wykonane_dla_wybranej_daty_prog.get(w['kod'], 0) + il
            if str(w['zmiana']) == '1': wykonane_prog_z1[w['kod']] = wykonane_prog_z1.get(w['kod'], 0) + il
            elif str(w['zmiana']) == '2': wykonane_prog_z2[w['kod']] = wykonane_prog_z2.get(w['kod'], 0) + il
    suma_wykonana_calkowita_prog = sum(int(v) for v in wykonane_dla_wybranej_daty_prog.values())
    suma_wkladu_plan_prog = sum(min(int(wykonane_dla_wybranej_daty_prog.get(k, 0)), int(p_val)) for k, p_val in plan_wybrany_prog.items())
    nadwyzka_calkowita_prog = sum(max(int(wykonane_dla_wybranej_daty_prog.get(k, 0)) - int(p_val), 0) for k, p_val in plan_wybrany_prog.items())
    pozostalo_calkowite_prog = max(suma_planu_calkowita_prog - suma_wkladu_plan_prog, 0)
    procent_podstawowy_prog = round(suma_wkladu_plan_prog / suma_planu_calkowita_prog * 100) if suma_planu_calkowita_prog > 0 else 0
    procent_calkowity_prog = round(suma_wykonana_calkowita_prog / suma_planu_calkowita_prog * 100) if suma_planu_calkowita_prog > 0 else 0
    wpisy_dla_linii = [w for w in wpisy_baza_wszystkie if w['data'] == wybrana_data and w['linia'] == linia and w['zmiana'] == wypr_zmiana]
    suma_sztuk = sum(int(w['ilosc']) for w in wpisy_dla_linii)
    grupy_wyd = {}
    for item in wpisy_baza_wszystkie:
        if item['data'] == wybrana_data_wydajnosc:
            key = f"L{str(item['linia'])}_Z{str(item['zmiana'])}"
            if key not in grupy_wyd: grupy_wyd[key] = {"suma_sztuk": 0, "przedzialy": []}
            grupy_wyd[key]["suma_sztuk"] += int(item['ilosc'])
            try:
                t1 = datetime.strptime(item['czas_start'], '%H:%M')
                t2 = datetime.strptime(item['czas_koniec'], '%H:%M')
                m1, m2 = t1.hour * 60 + t1.minute, t2.hour * 60 + t2.minute
                if m2 > m1: grupy_wyd[key]["przedzialy"].append((m1, m2))
            except Exception: pass
    statystyki_wydajnosci_lista = []
    for l_nr in ['1', '2', '3', '4']:
        for z_nr in ['1', '2']:
            dane_g = grupy_wyd.get(f"L{l_nr}_Z{z_nr}", {"suma_sztuk": 0, "przedzialy": []})
            godziny = oblicz_czas_bez_nakladania(dane_g["przedzialy"]) / 60.0
            statystyki_wydajnosci_lista.append({
                "linia": l_nr, "zmiana": z_nr, "suma_sztuk": dane_g["suma_sztuk"],
                "czas_godz": round(godziny, 2),
                "sztuk_na_godzine": round(dane_g["suma_sztuk"] / godziny, 1) if godziny > 0 else 0
            })
    uzytkownicy_baza_dict = {
        u.username: {"pelna_nazwa": u.pelna_nazwa, "rola": u.rola, "dostep": json.loads(u.dostep)}
        for u in UzytkownikModel.query.all()
    }
    
    nosniki_wg_all = KompletacjaNosnikModel.query.filter_by(status='AKTYWNY').filter(KompletacjaNosnikModel.ilosc_biezaca > 0).order_by(KompletacjaNosnikModel.lokalizacja.asc(), KompletacjaNosnikModel.kod_nosnika.asc()).all()
    nosniki_by_luz = {}
    regaly_counts = {"R1": 0, "R2": 0, "R3": 0, "R4": 0, "WG-BUFOR": 0}
    regaly_szt = {"R1": 0, "R2": 0, "R3": 0, "R4": 0, "WG-BUFOR": 0}
    for n_obj in nosniki_wg_all:
        idx_n = (n_obj.indeks_luzu or "").strip()
        lok_n = (n_obj.lokalizacja or "WG-BUFOR").strip().upper()
        if idx_n:
            nosniki_by_luz.setdefault(idx_n, [])
            if lok_n not in nosniki_by_luz[idx_n]:
                nosniki_by_luz[idx_n].append(lok_n)
        if lok_n == "WG-BUFOR":
            regaly_counts["WG-BUFOR"] += 1
            regaly_szt["WG-BUFOR"] += int(n_obj.ilosc_biezaca or 0)
        else:
            m_r = re.match(r"^WG-(R[1-4])-", lok_n)
            if m_r:
                rk = m_r.group(1)
                regaly_counts[rk] += 1
                regaly_szt[rk] += int(n_obj.ilosc_biezaca or 0)
    nosniki_by_slot = {}
    nosniki_bufor_list = []
    for n_obj in nosniki_wg_all:
        lok_u = (n_obj.lokalizacja or "WG-BUFOR").strip().upper()
        n_dict = {
            "id": n_obj.id,
            "kod_nosnika": n_obj.kod_nosnika,
            "indeks_luzu": n_obj.indeks_luzu or "",
            "nazwa_luzu": n_obj.nazwa_luzu or "",
            "ilosc": int(n_obj.ilosc_biezaca or 0),
            "mhd": n_obj.data_przydatnosci or "",
            "partia": n_obj.numer_partii or "",
            "lokalizacja": lok_u
        }
        if lok_u == "WG-BUFOR":
            nosniki_bufor_list.append(n_dict)
        else:
            nosniki_by_slot.setdefault(lok_u, []).append(n_dict)

    regaly_cap = {"R1": 52, "R2": 36, "R3": 42, "R4": 46, "WG-BUFOR": 0}
    regaly_occ = {"R1": 0, "R2": 0, "R3": 0, "R4": 0, "WG-BUFOR": len(nosniki_bufor_list)}
    for lk in nosniki_by_slot.keys():
        m_rk = re.match(r"^WG-(R[1-4])-", lk)
        if m_rk:
            regaly_occ[m_rk.group(1)] += 1

    regaly_wg_summary = [
        {
            "kod": k,
            "nazwa": ("Bufor / podłoga" if k == "WG-BUFOR" else f"Regał {k}"),
            "nosniki": regaly_counts[k],
            "szt": regaly_szt[k],
            "zajete": regaly_occ[k],
            "pojemnosc": regaly_cap[k],
            "procent": (round(regaly_occ[k] / regaly_cap[k] * 100) if regaly_cap[k] > 0 else 0)
        }
        for k in ["R1", "R2", "R3", "R4", "WG-BUFOR"]
    ]
    return render_template_string(
        KONCOWKI_TEMPLATE, t=t, lang=lang, linia=linia, wypr_zmiana=wypr_zmiana, dzis=dzis,
        wybrana_data=wybrana_data, wybrana_data_planu=wybrana_data_planu,
        wybrana_data_progress=wybrana_data_progress, wybrana_data_wydajnosc=wybrana_data_wydajnosc,
        dostepne_daty_planu=dostepne_daty_planu, dostepne_daty_wpisow=dostepne_daty_wpisow,
        dostepne_daty_wpisow_lub_planu=dostepne_daty_wpisow_lub_planu, min_data=min_data,
        domyslna_partia=domyslna_partia, produkty_baza=produkty_baza, posortowane_kody=posortowane_kody,
        produkty_json=json.dumps(produkty_baza), plan_json=json.dumps(plan_produkcyjny),
        plan_produkcyjny=plan_produkcyjny, plan_wybrany_podglad=plan_wybrany_podglad,
        plan_meta_wybrany=plan_meta_wybrany, plan_mhd_daty=plan_mhd_daty,
        wykonane_dla_wybranej_daty_planu=wykonane_dla_wybranej_daty_planu,
        wykonane_plan_z1=wykonane_plan_z1, wykonane_plan_z2=wykonane_plan_z2,
        filtr_linia_plan=filtr_linia_plan, linia_plan_aktywny=linia_plan_aktywny,
        linie_plan_all=linie_plan_info, zrealizowane_json=json.dumps(zrealizowane_z_datami),
        zapotrzebowanie_opakowan=zapotrzebowanie_opakowan, partie_opakowan_json=json.dumps(partie_opakowan_dict),
        lista_luzow=lista_luzow, stany_luzow_rows=stany_luzow_rows,
        regaly_wg_summary=regaly_wg_summary,
        nosniki_by_luz=nosniki_by_luz,
        nosniki_by_slot_json=json.dumps(nosniki_by_slot),
        nosniki_bufor_list=nosniki_bufor_list,
        plan_wybrany_prog=plan_wybrany_prog, wykonane_dla_wybranej_daty_prog=wykonane_dla_wybranej_daty_prog,
        wykonane_prog_z1=wykonane_prog_z1, wykonane_prog_z2=wykonane_prog_z2,
        suma_planu_calkowita_prog=suma_planu_calkowita_prog, suma_wykonana_calkowita_prog=suma_wykonana_calkowita_prog,
        suma_wkladu_plan_prog=suma_wkladu_plan_prog, nadwyzka_calkowita_prog=nadwyzka_calkowita_prog,
        pozostalo_calkowite_prog=pozostalo_calkowite_prog, procent_podstawowy_prog=procent_podstawowy_prog,
        procent_calkowity_prog=procent_calkowity_prog, wpisy_dla_linii=wpisy_dla_linii,
        suma_sztuk=suma_sztuk, statystyki_wydajnosci_lista=statystyki_wydajnosci_lista,
        user=user, role=role, pelna_nazwa=pelna_nazwa, dostep=dostep,
        can_access_produkcja=can_access_produkcja, can_access_kompletacja=can_access_kompletacja,
        uzytkownicy_baza=uzytkownicy_baza_dict, error_msg=error_msg,
        nowa_etykieta_dane=_pobierz_dane_etykiety_palety(session.pop('nowa_etykieta_id', None))
    )

@app.route('/zapisz-partie-opakowania', methods=['POST'])
def zapisz_partie_opakowania():
    if 'user' not in session: return redirect(url_for('login'))
    ind = (request.form.get('indeks') or '').strip()
    typ = (request.form.get('typ') or 'INNE').strip()
    nr_partii = (request.form.get('numer_partii') or '').strip()
    dp = (request.form.get('data_planu') or '').strip()
    if ind:
        rec = OpakowaniePartiaModel.query.get(ind)
        if not rec:
            rec = OpakowaniePartiaModel(indeks=ind, typ=typ)
            db.session.add(rec)
        rec.typ = typ or rec.typ
        rec.numer_partii = nr_partii
        rec.updated_by = session.get('user') or '-'
        rec.updated_at = teraz_pl().isoformat()
        db.session.commit()
    return redirect(url_for('index', linia='magazyn_opak', wybrana_data_planu=dp))

@app.route('/dodaj-stan-luzu', methods=['POST'])
def dodaj_stan_luzu():
    if 'user' not in session: return redirect(url_for('login'))
    ind_l = (request.form.get('indeks_luzu') or '').strip()
    partia = (request.form.get('partia') or '').strip()
    data_p = (request.form.get('data_przyjecia') or teraz_pl().strftime('%Y-%m-%d')).strip()
    uwagi = (request.form.get('uwagi') or '').strip()
    lok_raw = (request.form.get('lokalizacja_wg') or '').strip()
    dp = (request.form.get('data_planu') or '').strip()
    try: ilosc = int((request.form.get('ilosc') or '0').strip())
    except ValueError: ilosc = 0
    if ind_l and ilosc > 0:
        art = ArtykulModel.query.filter_by(indeks_luzu=ind_l).first()
        nazwa_l = (art.nazwa if art else "") or ""
        now_dt = teraz_pl()
        db.session.add(LuzStanModel(
            indeks_luzu=ind_l, nazwa_luzu=nazwa_l, ilosc=ilosc,
            data_przyjecia=data_p, partia=partia, uwagi=uwagi,
            updated_by=session.get('user') or '-', updated_at=now_dt.isoformat()
        ))
        if lok_raw:
            ok_l, lok_norm, _ = waliduj_i_normalizuj_lokalizacje_wg(lok_raw)
            if ok_l:
                kod_n = f"LUZ-{now_dt.strftime('%Y%m%d%H%M%S')}-{ind_l[-4:]}"
                db.session.add(KompletacjaNosnikModel(
                    kod_nosnika=kod_n,
                    indeks_luzu=ind_l,
                    nazwa_luzu=nazwa_l,
                    ilosc_poczatkowa=ilosc,
                    ilosc_biezaca=ilosc,
                    data_przydatnosci=data_p,
                    numer_partii=partia,
                    lokalizacja=lok_norm,
                    status='AKTYWNY',
                    created_by=session.get('user') or '-',
                    created_at=now_dt.isoformat(),
                    updated_at=now_dt.isoformat()
                ))
                db.session.add(KompletacjaRuchMagazynowyModel(
                    data_ruchu=now_dt.strftime('%Y-%m-%d'),
                    godzina=now_dt.strftime('%H:%M'),
                    typ_ruchu='PRZYJECIE_RECZNIE',
                    kod_nosnika=kod_n,
                    indeks_luzu=ind_l,
                    ilosc=ilosc,
                    data_przydatnosci=data_p,
                    numer_partii=partia,
                    lokalizacja_z='',
                    lokalizacja_do=lok_norm,
                    uwagi=uwagi,
                    operator=session.get('pelna_nazwa') or session.get('user') or '-'
                ))
        db.session.commit()
    return redirect(url_for('index', linia='magazyn_luz', wybrana_data_planu=dp))


@app.route('/magazyn-luz/nosnik-akcja', methods=['POST'])
def magazyn_luz_nosnik_akcja():
    if 'user' not in session: return redirect(url_for('login'))
    dp = (request.form.get('data_planu') or '').strip()
    try:
        nosnik_id = int(request.form.get('nosnik_id') or 0)
    except ValueError:
        nosnik_id = 0
    akcja = (request.form.get('akcja') or '').strip()
    now_dt = teraz_pl()
    nosnik = KompletacjaNosnikModel.query.get(nosnik_id)
    if nosnik:
        lok_z = nosnik.lokalizacja or ''
        if akcja == 'przenies':
            nowa_lok_raw = (request.form.get('nowa_lokalizacja') or '').strip()
            ok_l, lok_norm, err_l = waliduj_i_normalizuj_lokalizacje_wg(nowa_lok_raw)
            if ok_l:
                nosnik.lokalizacja = lok_norm
                nosnik.updated_at = now_dt.isoformat()
                db.session.add(KompletacjaRuchMagazynowyModel(
                    data_ruchu=now_dt.strftime('%Y-%m-%d'),
                    godzina=now_dt.strftime('%H:%M'),
                    typ_ruchu='PRZESUNIECIE',
                    kod_nosnika=nosnik.kod_nosnika,
                    indeks_luzu=nosnik.indeks_luzu,
                    ilosc=int(nosnik.ilosc_biezaca or 0),
                    data_przydatnosci=nosnik.data_przydatnosci or '',
                    numer_partii=nosnik.numer_partii or '',
                    lokalizacja_z=lok_z,
                    lokalizacja_do=lok_norm,
                    operator=session.get('pelna_nazwa') or session.get('user') or '-'
                ))
                db.session.commit()
            else:
                session['error_msg'] = err_l
        elif akcja == 'zuzyj':
            nosnik.status = 'ZUZYTY'
            nosnik.ilosc_biezaca = 0
            nosnik.updated_at = now_dt.isoformat()
            db.session.add(KompletacjaRuchMagazynowyModel(
                data_ruchu=now_dt.strftime('%Y-%m-%d'),
                godzina=now_dt.strftime('%H:%M'),
                typ_ruchu='ZUZYCIE_RECZNIE',
                kod_nosnika=nosnik.kod_nosnika,
                indeks_luzu=nosnik.indeks_luzu,
                ilosc=0,
                data_przydatnosci=nosnik.data_przydatnosci or '',
                numer_partii=nosnik.numer_partii or '',
                lokalizacja_z=lok_z,
                lokalizacja_do='',
                operator=session.get('pelna_nazwa') or session.get('user') or '-'
            ))
            db.session.commit()
    return redirect(url_for('index', linia='magazyn_luz', wybrana_data_planu=dp))

@app.route('/usun-stan-luzu/<int:stan_id>')
def usun_stan_luzu(stan_id):
    if 'user' not in session: return redirect(url_for('login'))
    rec = LuzStanModel.query.get(stan_id)
    if rec:
        db.session.delete(rec)
        db.session.commit()
    return redirect(url_for('index', linia='magazyn_luz', wybrana_data_planu=(request.args.get('wybrana_data_planu') or '').strip()))

@app.route('/wybierz-zmiane', methods=['POST'])
def wybierz_zmiane():
    zm = (request.form.get('zmiana') or '1').strip()
    if zm not in ['1', '2']:
        zm = '1'
    if session.get('modul') == 'produkcja':
        session['wybrana_zmiana_prod'] = zm
        return redirect(url_for('produkcja_view'))
    session['wybrana_zmiana'] = zm
    return redirect(url_for('index'))

@app.route('/reset-zmiana')
def reset_zmiana():
    if session.get('modul') == 'produkcja':
        zakoncz_wszystkie_linie_i_pracownikow(now_dt=teraz_pl(), login_uzytkownika=session.get('user') or '-')
        session.pop('wybrana_zmiana_prod', None)
        return redirect(url_for('produkcja_view'))
    session.pop('wybrana_zmiana', None)
    return redirect(url_for('index'))


def _wyodrebnij_kraj_z_nazwy(nazwa_prod, odbiorca):
    txt = f"{nazwa_prod or ''} {odbiorca or ''}".strip()
    m = re.search(r'\b([A-Z]{2})\b', str(nazwa_prod or '').strip())
    if m and m.group(1) in ['PL', 'NL', 'DE', 'HU', 'CZ', 'SK', 'AT', 'FR', 'IT', 'ES', 'GB', 'UK', 'BE', 'DK', 'SE', 'NO', 'FI', 'LT', 'LV', 'EE', 'RO', 'BG', 'HR', 'SI']:
        return f"{m.group(1)} — {odbiorca}" if odbiorca else m.group(1)
    return odbiorca or "-"

def _pobierz_dane_etykiety_palety(wpis_id):
    if not wpis_id:
        return None
    wpis = WpisProdukcyjnyModel.query.get(wpis_id)
    if not wpis:
        return None
    art = ArtykulModel.query.get(wpis.kod)
    indeks_luzu = (art.indeks_luzu or "").strip() if art else ""
    if not indeks_luzu:
        indeks_luzu = wpis.kod or ""
    kraj_odbiorca = _wyodrebnij_kraj_z_nazwy(wpis.nazwa, wpis.odbiorca)
    nosnik = KompletacjaNosnikModel.query.filter_by(zrodlo_wpis_id=wpis.id).first()
    kod_nosnika = (nosnik.kod_nosnika if nosnik else f"PAL-{wpis.id}").strip()
    return {
        "id": wpis.id,
        "kod": wpis.kod or "",
        "kod_nosnika": kod_nosnika,
        "indeks_luzu": indeks_luzu,
        "nazwa": wpis.nazwa or "",
        "odbiorca": wpis.odbiorca or "-",
        "kraj_odbiorca": kraj_odbiorca,
        "ilosc": int(wpis.ilosc or 0),
        "data_przyd": wpis.data_przyd or "-",
        "partia_prod": wpis.partia_prod or "-",
        "operator": wpis.operator or "-",
        "data": wpis.data or "-",
        "linia": wpis.linia or "-",
        "zmiana": wpis.zmiana or "-"
    }

ETYKIETA_PALETY_PRINT_TEMPLATE = """
<!DOCTYPE html>
<html lang="pl">
<head>
    <meta charset="UTF-8">
    <title>Etykieta Paletowa 90x100 mm — {{ d.indeks_luzu }}</title>
    <script src="https://cdnjs.cloudflare.com/ajax/libs/qrcodejs/1.0.0/qrcode.min.js"></script>
    <style>
        @page {
            size: 90mm 100mm;
            margin: 0;
        }
        * {
            box-sizing: border-box;
            font-family: 'Segoe UI', Arial, sans-serif;
            -webkit-print-color-adjust: exact !important;
            print-color-adjust: exact !important;
        }
        html, body {
            margin: 0;
            padding: 0;
            background: #e2e8f0;
        }
        body {
            padding: 14px;
            display: flex;
            flex-direction: column;
            align-items: center;
            gap: 12px;
        }
        .toolbar {
            display: flex;
            gap: 10px;
            flex-wrap: wrap;
            justify-content: center;
            background: #ffffff;
            padding: 10px 14px;
            border-radius: 8px;
            box-shadow: 0 2px 8px rgba(0,0,0,0.12);
        }
        .btn {
            border: none;
            border-radius: 6px;
            padding: 9px 15px;
            font-weight: bold;
            font-size: 13px;
            cursor: pointer;
            text-decoration: none;
            display: inline-flex;
            align-items: center;
            gap: 6px;
        }
        .btn-print { background: #0f172a; color: #ffffff; }
        .btn-pdf { background: #dc2626; color: #ffffff; }
        .btn-close { background: #cbd5e1; color: #0f172a; }

        .label-90x100 {
            width: 90mm;
            min-width: 90mm;
            max-width: 90mm;
            height: 100mm;
            min-height: 100mm;
            max-height: 100mm;
            background: #ffffff;
            border: 0.6mm solid #0f172a;
            padding: 2mm;
            display: flex;
            flex-direction: column;
            justify-content: space-between;
            box-shadow: 0 6px 20px rgba(0,0,0,0.18);
            overflow: hidden;
        }
        .lbl-header {
            background: #0f172a;
            color: #ffffff;
            padding: 1.6mm 2.4mm;
            display: flex;
            justify-content: space-between;
            align-items: center;
            font-size: 8.5pt;
            font-weight: 800;
            letter-spacing: 0.4px;
        }
        .lbl-box {
            border: 0.35mm solid #0f172a;
            padding: 1.4mm 2.2mm;
            background: #f8fafc;
        }
        .lbl-box-strong {
            border: 0.5mm solid #0f172a;
            background: #ffffff;
        }
        .lbl-caption {
            font-size: 6.2pt;
            font-weight: 700;
            text-transform: uppercase;
            color: #475569;
            margin-bottom: 0.5mm;
        }
        .lbl-l-code {
            font-size: 14.5pt;
            font-weight: 900;
            color: #0f172a;
            font-family: Consolas, monospace;
            letter-spacing: 0.5px;
            line-height: 1.15;
            word-break: break-all;
        }
        .lbl-name {
            font-size: 9.2pt;
            font-weight: 800;
            color: #0f172a;
            line-height: 1.2;
            max-height: 11mm;
            overflow: hidden;
        }
        .lbl-grid-2 {
            display: grid;
            grid-template-columns: 1.15fr 0.85fr;
            gap: 1.5mm;
        }
        .lbl-val-lg {
            font-size: 12pt;
            font-weight: 900;
            color: #0f172a;
            line-height: 1.15;
        }
        .lbl-val-md {
            font-size: 10.2pt;
            font-weight: 800;
            color: #0f172a;
            line-height: 1.15;
            font-family: Consolas, monospace;
        }
        .lbl-qr-row {
            display: flex;
            align-items: center;
            gap: 2.5mm;
            border: 0.45mm solid #0f172a;
            background: #ffffff;
            padding: 1.6mm 2.2mm;
        }
        .lbl-qr-box {
            width: 22mm;
            height: 22mm;
            min-width: 22mm;
            display: flex;
            align-items: center;
            justify-content: center;
        }
        .lbl-qr-box img, .lbl-qr-box canvas {
            width: 22mm !important;
            height: 22mm !important;
        }
        .lbl-qr-meta {
            font-size: 6.7pt;
            color: #334155;
            line-height: 1.3;
            word-break: break-all;
        }
        .lbl-footer {
            border-top: 0.35mm solid #0f172a;
            padding-top: 1.2mm;
            display: flex;
            justify-content: space-between;
            align-items: flex-end;
            font-size: 7.2pt;
            color: #0f172a;
        }
        @media print {
            html, body {
                width: 90mm;
                height: 100mm;
                padding: 0 !important;
                margin: 0 !important;
                background: #ffffff !important;
            }
            .toolbar { display: none !important; }
            .label-90x100 {
                box-shadow: none !important;
                page-break-after: avoid;
                break-after: avoid;
            }
        }
    </style>
</head>
<body>
    <div class="toolbar">
        <button type="button" class="btn btn-print" onclick="window.print()">🖨️ Drukuj (90×100 mm)</button>
        <a class="btn btn-pdf" href="/etykieta-palety/{{ d.id }}/pdf" target="_blank">📄 Pobierz PDF (90×100 mm)</a>
        <button type="button" class="btn btn-close" onclick="window.close()">Zamknij</button>
    </div>

    <div class="label-90x100">
        <div class="lbl-header">
            <span>ETYKIETA PALETOWA / LUZ</span>
            <span>90×100 mm</span>
        </div>

        <div class="lbl-box lbl-box-strong">
            <div class="lbl-caption">INDEKS LUZU (NUMER L):</div>
            <div class="lbl-l-code">{{ d.indeks_luzu }}</div>
        </div>

        <div class="lbl-box">
            <div class="lbl-caption">NAZWA PRODUKTU:</div>
            <div class="lbl-name">{{ d.nazwa }}</div>
        </div>

        <div class="lbl-grid-2">
            <div class="lbl-box">
                <div class="lbl-caption">KRAJ / ODBIORCA:</div>
                <div class="lbl-val-md" style="font-family:'Segoe UI',Arial,sans-serif;">{{ d.odbiorca }}</div>
            </div>
            <div class="lbl-box lbl-box-strong">
                <div class="lbl-caption">ILOŚĆ NA PALECIE:</div>
                <div class="lbl-val-lg">{{ d.ilosc }} szt.</div>
            </div>
        </div>

        <div class="lbl-grid-2">
            <div class="lbl-box lbl-box-strong">
                <div class="lbl-caption">DATA PRZYDATNOŚCI:</div>
                <div class="lbl-val-md">{{ d.data_przyd }}</div>
            </div>
            <div class="lbl-box">
                <div class="lbl-caption">NR PARTII:</div>
                <div class="lbl-val-md">{{ d.partia_prod }}</div>
            </div>
        </div>

        <div class="lbl-qr-row">
            <div class="lbl-qr-box" id="qrCanvas"></div>
            <div class="lbl-qr-meta">
                <div><b>KOD QR NOŚNIKA (WG):</b></div>
                <div id="qrPayloadText">ID={{ d.kod_nosnika }}|L={{ d.indeks_luzu }}|Q={{ d.ilosc }}|MHD={{ d.data_przyd }}|P={{ d.partia_prod }}</div>
                <div style="margin-top:2px;color:#64748b;">EAN: {{ d.kod }}</div>
            </div>
        </div>

        <div class="lbl-footer">
            <div>
                <div class="lbl-caption" style="margin:0;">WYPRODUKOWAŁ (OPERATOR):</div>
                <b>{{ d.operator }}</b>
            </div>
            <div style="text-align:right;">
                <b>{{ d.data }}</b> | L{{ d.linia }} Z{{ d.zmiana }}
            </div>
        </div>
    </div>

    <script>
        (function() {
            const payload = document.getElementById('qrPayloadText')?.textContent?.trim() || '';
            const box = document.getElementById('qrCanvas');
            if (box && payload && typeof QRCode !== 'undefined') {
                box.innerHTML = '';
                new QRCode(box, {
                    text: payload,
                    width: 180,
                    height: 180,
                    correctLevel: QRCode.CorrectLevel.M
                });
            }
            {% if auto_print %}
            window.addEventListener('load', function() {
                setTimeout(function() {
                    window.print();
                }, 450);
            });
            {% endif %}
        })();
    </script>
</body>
</html>
"""

@app.route('/etykieta-palety/<int:wpis_id>')
def etykieta_palety_podglad(wpis_id):
    try:
        produkty_baza, _ = pobierz_posortowane_produkty()
    except Exception:
        produkty_baza = {}
    stany_luzow_rows = []
    try:
        nosniki_wg_all = KompletacjaNosnikModel.query.filter_by(status='AKTYWNY').all()
    except Exception:
        nosniki_wg_all = []
    stany_luzow_rows = []
    if 'user' not in session:
        return redirect(url_for('login'))
    dane = _pobierz_dane_etykiety_palety(wpis_id)
    if not dane:
        return "Nie znaleziono wpisu palety!", 404
    auto_print = request.args.get('autoprint') == '1'
    nosnik_luz_sum = {}
    nosnik_luz_partie = {}
    existing_keys = {
        (
            str(r.get("indeks_luzu") or "").strip(),
            str(r.get("partia") or "").strip(),
            str(r.get("data_przyjecia") or "").strip(),
            int(r.get("ilosc") or 0),
        )
        for r in stany_luzow_rows
    }
    nosnik_stany_rows = []
    for n_obj in nosniki_wg_all:
        idx_n = (n_obj.indeks_luzu or "").strip()
        if not idx_n:
            continue
        il_n = int(n_obj.ilosc_biezaca or 0)
        mhd_n = n_obj.data_przydatnosci or "-"
        par_n = n_obj.numer_partii or ""
        lok_n = n_obj.lokalizacja or "WG-BUFOR"
        nosnik_luz_sum[idx_n] = nosnik_luz_sum.get(idx_n, 0) + il_n
        if par_n:
            nosnik_luz_partie.setdefault(idx_n, [])
            if par_n not in nosnik_luz_partie[idx_n]:
                nosnik_luz_partie[idx_n].append(par_n)
        key_n = (idx_n, par_n, mhd_n, il_n)
        if key_n not in existing_keys:
            nosnik_stany_rows.append({
                "id": None,
                "nosnik_id": n_obj.id,
                "kod_nosnika": n_obj.kod_nosnika,
                "indeks_luzu": idx_n,
                "nazwa_luzu": n_obj.nazwa_luzu or produkty_baza.get(idx_n, {}).get("nazwa", ""),
                "odbiorca": produkty_baza.get(idx_n, {}).get("odbiorca", "-"),
                "ilosc": il_n,
                "data_przyjecia": mhd_n,
                "partia": par_n,
                "lokalizacja": lok_n,
                "uwagi": f"Nośnik WG: {n_obj.kod_nosnika} @ {lok_n}",
                "updated_by": n_obj.created_by or "-",
                "updated_at": n_obj.updated_at or "",
                "z_nosnika": True,
            })
    if nosnik_stany_rows:
        stany_luzow_rows = nosnik_stany_rows + stany_luzow_rows
    for lz_item in lista_luzow:
        idx_l = lz_item["indeks_luzu"]
        if nosnik_luz_sum.get(idx_l, 0) > 0:
            lz_item["stan_magazyn"] = int(lz_item.get("stan_magazyn") or 0) + nosnik_luz_sum[idx_l]
            for p_add in nosnik_luz_partie.get(idx_l, []):
                if p_add not in lz_item["partie"]:
                    lz_item["partie"].append(p_add)

    return render_template_string(ETYKIETA_PALETY_PRINT_TEMPLATE, d=dane, auto_print=auto_print)
@app.route('/etykieta-palety/<int:wpis_id>/pdf')
def etykieta_palety_pdf(wpis_id):
    if 'user' not in session:
        return redirect(url_for('login'))
    dane = _pobierz_dane_etykiety_palety(wpis_id)
    if not dane:
        return "Nie znaleziono wpisu palety!", 404

    from reportlab.pdfgen import canvas
    from reportlab.lib.units import mm
    from reportlab.lib import colors
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont

    font_reg = "Helvetica"
    font_bold = "Helvetica-Bold"
    for reg_path, bold_path in [
        ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
        ("/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf", "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf")
    ]:
        if os.path.exists(reg_path) and os.path.exists(bold_path):
            try:
                pdfmetrics.registerFont(TTFont("CustomSans", reg_path))
                pdfmetrics.registerFont(TTFont("CustomSans-Bold", bold_path))
                font_reg = "CustomSans"
                font_bold = "CustomSans-Bold"
                break
            except Exception:
                pass

    def _ascii_fallback(txt):
        if font_reg != "Helvetica":
            return str(txt or "")
        pl_map = str.maketrans("ąćęłńóśźżĄĆĘŁŃÓŚŹŻ—", "acelnoszzACELNOSZZ-")
        return str(txt or "").translate(pl_map)

    buf = io.BytesIO()
    W, H = 90 * mm, 100 * mm
    c = canvas.Canvas(buf, pagesize=(W, H))

    # Zewnętrzna ramka 90x100 mm
    c.setStrokeColor(colors.HexColor("#0f172a"))
    c.setLineWidth(1.5)
    c.roundRect(2 * mm, 2 * mm, 86 * mm, 96 * mm, 2 * mm, stroke=1, fill=0)

    # Nagłówek
    c.setFillColor(colors.HexColor("#0f172a"))
    c.rect(2 * mm, 88 * mm, 86 * mm, 10 * mm, stroke=0, fill=1)
    c.setFillColor(colors.white)
    c.setFont(font_bold, 9)
    c.drawString(5 * mm, 91.8 * mm, "ETYKIETA PALETOWA / LUZ")
    c.setFillColor(colors.HexColor("#cbd5e1"))
    c.setFont(font_bold, 7)
    c.drawRightString(85 * mm, 92 * mm, "90x100 mm")

    # 1. Indeks luzu (L)
    c.setFillColor(colors.HexColor("#f8fafc"))
    c.setStrokeColor(colors.HexColor("#0f172a"))
    c.setLineWidth(1.2)
    c.rect(4 * mm, 72 * mm, 82 * mm, 14 * mm, stroke=1, fill=1)
    c.setFillColor(colors.HexColor("#475569"))
    c.setFont(font_bold, 6.5)
    c.drawString(6 * mm, 83 * mm, "INDEKS LUZU (NUMER L):")
    c.setFillColor(colors.HexColor("#0f172a"))
    c.setFont(font_bold, 16)
    c.drawCentredString(45 * mm, 75.5 * mm, _ascii_fallback(dane["indeks_luzu"]))

    # 2. Nazwa produktu
    c.setFillColor(colors.white)
    c.setStrokeColor(colors.HexColor("#94a3b8"))
    c.setLineWidth(0.8)
    c.rect(4 * mm, 55 * mm, 82 * mm, 15 * mm, stroke=1, fill=1)
    c.setFillColor(colors.HexColor("#475569"))
    c.setFont(font_bold, 6.5)
    c.drawString(6 * mm, 67 * mm, "NAZWA PRODUKTU:")
    c.setFillColor(colors.HexColor("#0f172a"))
    c.setFont(font_bold, 8.8)
    nazwa_txt = _ascii_fallback(dane["nazwa"])
    if len(nazwa_txt) <= 38:
        c.drawString(6 * mm, 61 * mm, nazwa_txt)
    else:
        split_at = nazwa_txt.rfind(" ", 0, 38)
        if split_at == -1:
            split_at = 38
        c.drawString(6 * mm, 62.5 * mm, nazwa_txt[:split_at].strip())
        c.drawString(6 * mm, 58 * mm, nazwa_txt[split_at:].strip()[:42])

    # 3. Kraj / Odbiorca + Ilość
    c.setFillColor(colors.white)
    c.setStrokeColor(colors.HexColor("#94a3b8"))
    c.setLineWidth(0.8)
    c.rect(4 * mm, 38 * mm, 45 * mm, 15 * mm, stroke=1, fill=1)
    c.setFillColor(colors.HexColor("#475569"))
    c.setFont(font_bold, 6.5)
    c.drawString(6 * mm, 50 * mm, "KRAJ / ODBIORCA:")
    c.setFillColor(colors.HexColor("#0f172a"))
    c.setFont(font_bold, 8.5)
    kraj_txt = _ascii_fallback(dane["kraj_odbiorca"])
    c.drawString(6 * mm, 43 * mm, kraj_txt[:26])

    c.setFillColor(colors.HexColor("#f8fafc"))
    c.setStrokeColor(colors.HexColor("#0f172a"))
    c.setLineWidth(1.2)
    c.rect(51 * mm, 38 * mm, 35 * mm, 15 * mm, stroke=1, fill=1)
    c.setFillColor(colors.HexColor("#475569"))
    c.setFont(font_bold, 6.5)
    c.drawString(53 * mm, 50 * mm, "ILOSC NA PALECIE:")
    c.setFillColor(colors.HexColor("#0f172a"))
    c.setFont(font_bold, 13.5)
    c.drawCentredString(68.5 * mm, 42.5 * mm, f"{dane['ilosc']} szt.")

    # 4. Data przydatności + Nr partii
    c.setFillColor(colors.HexColor("#f8fafc"))
    c.setStrokeColor(colors.HexColor("#0f172a"))
    c.setLineWidth(1.2)
    c.rect(4 * mm, 21 * mm, 42 * mm, 15 * mm, stroke=1, fill=1)
    c.setFillColor(colors.HexColor("#475569"))
    c.setFont(font_bold, 6.5)
    c.drawString(6 * mm, 33 * mm, "DATA PRZYDATNOSCI:")
    c.setFillColor(colors.HexColor("#0f172a"))
    c.setFont(font_bold, 11.5)
    c.drawCentredString(25 * mm, 25.5 * mm, _ascii_fallback(dane["data_przyd"]))

    c.setFillColor(colors.white)
    c.setStrokeColor(colors.HexColor("#94a3b8"))
    c.setLineWidth(0.8)
    c.rect(48 * mm, 21 * mm, 38 * mm, 15 * mm, stroke=1, fill=1)
    c.setFillColor(colors.HexColor("#475569"))
    c.setFont(font_bold, 6.5)
    c.drawString(50 * mm, 33 * mm, "NR PARTII:")
    c.setFillColor(colors.HexColor("#0f172a"))
    c.setFont(font_bold, 11.5)
    c.drawCentredString(67 * mm, 25.5 * mm, _ascii_fallback(dane["partia_prod"]))

    # 5. Wyprodukował
    c.setFillColor(colors.HexColor("#f8fafc"))
    c.setStrokeColor(colors.HexColor("#94a3b8"))
    c.setLineWidth(0.8)
    c.rect(4 * mm, 4 * mm, 82 * mm, 15 * mm, stroke=1, fill=1)
    c.setFillColor(colors.HexColor("#475569"))
    c.setFont(font_bold, 6.5)
    c.drawString(6 * mm, 16 * mm, "WYPRODUKOWAL (OPERATOR):")
    c.setFillColor(colors.HexColor("#0f172a"))
    c.setFont(font_bold, 8.8)
    c.drawString(6 * mm, 9 * mm, _ascii_fallback(dane["operator"])[:28])
    c.setFillColor(colors.HexColor("#475569"))
    c.setFont(font_bold, 7)
    c.drawRightString(84 * mm, 9 * mm, f"{dane['data']} | L{dane['linia']} Z{dane['zmiana']}")

    c.showPage()
    try:
        import qrcode
        from reportlab.lib.utils import ImageReader
        qr_payload = f"ID={dane.get('kod_nosnika','')}|L={dane.get('indeks_luzu','')}|Q={dane.get('ilosc',0)}|MHD={dane.get('data_przyd','')}|P={dane.get('partia_prod','')}"
        qr_img = qrcode.make(qr_payload)
        qr_buf = io.BytesIO()
        qr_img.save(qr_buf, format="PNG")
        qr_buf.seek(0)
        c.drawImage(ImageReader(qr_buf), 64 * mm, 13 * mm, width=21 * mm, height=21 * mm)
        c.setFont(font_reg, 5.5)
        c.setFillColor(colors.HexColor("#475569"))
        c.drawString(5 * mm, 24 * mm, _ascii_fallback(f"QR: {dane.get('kod_nosnika','')}"))
        c.drawString(5 * mm, 19 * mm, _ascii_fallback(f"EAN: {dane.get('kod','')}"))
    except Exception:
        pass
    c.save()
    buf.seek(0)
    safe_l = re.sub(r'[^A-Za-z0-9_-]+', '_', dane["indeks_luzu"] or "paleta")
    return send_file(
        buf,
        as_attachment=False,
        download_name=f"Etykieta_90x100_{safe_l}_{dane['id']}.pdf",
        mimetype="application/pdf"
    )

@app.route('/dodaj', methods=['POST'])
def dodaj():
    if 'user' not in session: return redirect(url_for('login'))
    dzis = teraz_pl().strftime('%Y-%m-%d')
    role = session.get('rola')
    data_prod = request.form.get('data', dzis) if role == 'admin' else dzis
    linia = request.args.get('linia', '1')
    czas_start = request.form.get('czas_start')
    czas_koniec = request.form.get('czas_koniec')
    if czas_start and czas_koniec and czas_koniec <= czas_start:
        session['error_msg'] = "Czas zakończenia palety nie może być wcześniejszy lub równy czasowi rozpoczęcia!"
        return redirect(url_for('index', linia=linia, wybrana_data=data_prod))
    kod = request.form.get('kod')
    artykul = ArtykulModel.query.get(kod)
    nowy_wpis = WpisProdukcyjnyModel(
        data=data_prod, linia=linia, zmiana=session.get('wybrana_zmiana'),
        kod=kod, nazwa=artykul.nazwa if artykul else "", odbiorca=artykul.odbiorca if artykul else "",
        ilosc=int(request.form.get('ilosc')), data_przyd=request.form.get('data_przyd'),
        partia_prod=request.form.get('partia_prod'), etykieta_gora=request.form.get('etykieta_gora'),
        etykieta_dol=request.form.get('etykieta_dol'), czas_start=czas_start, czas_koniec=czas_koniec,
        potwierdzenie_kontroli=request.form.get('potwierdzenie_kontroli'),
        potwierdzenie_oczyszczenia=request.form.get('potwierdzenie_oczyszczenia'),
        operator=session.get('pelna_nazwa')
    )
    db.session.add(nowy_wpis)
    db.session.commit()
    session['nowa_etykieta_id'] = nowy_wpis.id
    return redirect(url_for('index', linia=linia, wybrana_data=data_prod))

@app.route('/usun/<int:wpis_id>')
def usun(wpis_id):
    if 'user' not in session: return redirect(url_for('login'))
    dzis = teraz_pl().strftime('%Y-%m-%d')
    role = session.get('rola')
    data_p = request.args.get('data', dzis)
    if role != 'admin' and data_p != dzis: return "Brak uprawnień!"
    wpis = WpisProdukcyjnyModel.query.get(wpis_id)
    if wpis:
        db.session.delete(wpis)
        db.session.commit()
    return redirect(url_for('index', linia=session.get('aktywna_linia', '1'), wybrana_data=data_p))

@app.route('/import-artykuly-excel', methods=['POST'])
def import_artykuly_excel():
    if session.get('rola') != 'admin': return "Brak uprawnień!"
    _, msg = importuj_baze_z_excela("zestawienie do planu.xlsx")
    session['error_msg'] = msg
    return redirect(url_for('index', linia='db_art'))

@app.route('/dodaj-artykul', methods=['POST'])
def dodaj_artykul():
    if session.get('rola') != 'admin': return "Brak uprawnień!"
    kod = request.form.get('kod', '').strip()
    nazwa = request.form.get('nazwa', '').strip()
    odbiorca = request.form.get('odbiorca', '').strip()
    indeks_luzu = (request.form.get('indeks_luzu') or '').strip()
    indeks_wg = (request.form.get('indeks_wg') or '').strip()
    nazwa_wg = (request.form.get('nazwa_wg') or '').strip()
    oety_1 = (request.form.get('oety_1') or '').strip()
    oety_2 = (request.form.get('oety_2') or '').strip()
    okub = (request.form.get('okub') or '').strip()
    oban_okan = (request.form.get('oban_okan') or '').strip()
    ofol_1 = (request.form.get('ofol_1') or '').strip()
    ofol_2 = (request.form.get('ofol_2') or '').strip()
    partia_gora_zrodlo = (request.form.get('partia_gora_zrodlo') or 'oety_1').strip()
    partia_dol_zrodlo = (request.form.get('partia_dol_zrodlo') or 'oety_2').strip()
    try: mhd_val = int((request.form.get('mhd_max') or '0').strip())
    except ValueError: mhd_val = 0
    if kod and nazwa:
        istniejacy = ArtykulModel.query.get(kod)
        if istniejacy:
            istniejacy.nazwa, istniejacy.odbiorca = nazwa, odbiorca
            istniejacy.indeks_luzu, istniejacy.indeks_wg, istniejacy.nazwa_wg = indeks_luzu, indeks_wg, nazwa_wg
            istniejacy.oety_1, istniejacy.oety_2, istniejacy.okub = oety_1, oety_2, okub
            istniejacy.oban_okan, istniejacy.ofol_1, istniejacy.ofol_2 = oban_okan, ofol_1, ofol_2
            istniejacy.mhd_max, istniejacy.partia_gora_zrodlo, istniejacy.partia_dol_zrodlo = mhd_val, partia_gora_zrodlo, partia_dol_zrodlo
        else:
            db.session.add(ArtykulModel(
                kod=kod, nazwa=nazwa, odbiorca=odbiorca, indeks_luzu=indeks_luzu,
                indeks_wg=indeks_wg, nazwa_wg=nazwa_wg, oety_1=oety_1, oety_2=oety_2,
                okub=okub, oban_okan=oban_okan, ofol_1=ofol_1, ofol_2=ofol_2,
                mhd_max=mhd_val, partia_gora_zrodlo=partia_gora_zrodlo, partia_dol_zrodlo=partia_dol_zrodlo
            ))
        if indeks_wg:
            kw = KompletacjaKatalogWModel.query.get(indeks_wg)
            if not kw:
                db.session.add(KompletacjaKatalogWModel(
                    indeks_w=indeks_wg, nazwa_w=nazwa_wg or nazwa, jm="szt.",
                    indeks_luzu=indeks_luzu, karton_okar=oban_okan, updated_at=teraz_pl().isoformat()
                ))
            if indeks_luzu:
                _zapewnij_luz_w_katalogu_w(indeks_wg, indeks_luzu, nazwa, "szt.")
        db.session.commit()
    return redirect(url_for('index', linia='db_art'))

@app.route('/usun-artykul/<kod>')
def usun_artykul(kod):
    if session.get('rola') != 'admin': return "Brak uprawnień!"
    art = ArtykulModel.query.get(kod)
    if art:
        db.session.delete(art)
        db.session.commit()
    return redirect(url_for('index', linia='db_art'))

@app.route('/zapisz-plan', methods=['POST'])
def zapisz_plan():
    if session.get('rola') != 'admin': return "Brak uprawnień!"
    data_planu = request.form.get('data_planu')
    linia_planu = (request.form.get('linia_planu') or '').strip()
    zmiana_planu = (request.form.get('zmiana_planu') or '').strip()
    uwagi_planu = (request.form.get('uwagi_planu') or '').strip()
    surowy = request.form.get('surowy_plan')
    if data_planu and surowy:
        for w in surowy.split('\n'):
            czesci = w.split('\t')
            if len(czesci) >= 2:
                kod = re.sub(r"\s+", " ", czesci[0].replace("\xa0", " ")).strip()
                try:
                    ilosc = int(czesci[1].strip().replace(' ', ''))
                    istniejacy = PlanModel.query.filter_by(data=data_planu, kod=kod).first()
                    if istniejacy:
                        istniejacy.ilosc = ilosc
                        if linia_planu: istniejacy.linia = linia_planu
                        if zmiana_planu: istniejacy.zmiana = zmiana_planu
                        if uwagi_planu: istniejacy.uwagi = uwagi_planu
                    else:
                        db.session.add(PlanModel(data=data_planu, kod=kod, ilosc=ilosc, linia=linia_planu, zmiana=zmiana_planu, uwagi=uwagi_planu))
                except ValueError: pass
        db.session.commit()
    return redirect(url_for('index', linia='plan', wybrana_data_planu=data_planu))

@app.route('/edytuj-plan', methods=['POST'])
def edytuj_plan():
    if session.get('rola') != 'admin': return "Brak uprawnień!"
    data_p = (request.form.get('data_planu') or '').strip()
    kod = (request.form.get('kod') or '').strip()
    linia_p = (request.form.get('linia') or '').strip()
    zmiana_p = (request.form.get('zmiana') or '').strip()
    przyczyna_p = (request.form.get('przyczyna_rozbieznosci') or '').strip()
    uwagi_p = (request.form.get('uwagi') or '').strip()
    try: nowa_ilosc = int((request.form.get('ilosc') or '0').strip())
    except ValueError: nowa_ilosc = 0
    if data_p and kod and nowa_ilosc >= 0:
        poz = PlanModel.query.filter_by(data=data_p, kod=kod).first()
        if poz:
            poz.ilosc, poz.linia, poz.zmiana = nowa_ilosc, linia_p, zmiana_p
            poz.przyczyna_rozbieznosci, poz.uwagi = przyczyna_p, uwagi_p
            db.session.commit()
    return redirect(url_for('index', linia='plan', wybrana_data_planu=data_p))

@app.route('/usun-z-planu')
def usun_z_planu():
    if session.get('rola') != 'admin': return "Brak uprawnień!"
    poz = PlanModel.query.filter_by(data=request.args.get('data'), kod=request.args.get('kod')).first()
    if poz:
        db.session.delete(poz)
        db.session.commit()
    return redirect(url_for('index', linia='plan', wybrana_data_planu=request.args.get('data')))

@app.route('/admin/dodaj-uzytkownika', methods=['POST'])
def admin_dodaj_uzytkownika():
    if session.get('rola') != 'admin': return "Brak uprawnień!"
    username = request.form.get('username', '').strip()
    password = request.form.get('password', '').strip()
    pelna_nazwa = request.form.get('pelna_nazwa', '').strip()
    rola = request.form.get('rola')
    dostep = request.form.getlist('dostep')
    powrot_modul = request.form.get('powrot_modul')
    if username and pelna_nazwa:
        usr = UzytkownikModel.query.get(username)
        if usr:
            if password: usr.haslo = password
            usr.pelna_nazwa, usr.rola, usr.dostep = pelna_nazwa, rola, json.dumps(dostep)
        else:
            db.session.add(UzytkownikModel(username=username, haslo=password or "operator123", rola=rola, pelna_nazwa=pelna_nazwa, dostep=json.dumps(dostep)))
        db.session.commit()
    return redirect(url_for('produkcja_view') if powrot_modul == 'produkcja' else url_for('index', linia='admin'))

@app.route('/admin/usun-uzytkownika/<username>')
def admin_usun_uzytkownika(username):
    if session.get('rola') != 'admin': return "Brak uprawnień!"
    powrot_modul = request.args.get('powrot_modul')
    if username != 'admin':
        usr = UzytkownikModel.query.get(username)
        if usr:
            db.session.delete(usr)
            db.session.commit()
    return redirect(url_for('produkcja_view') if powrot_modul == 'produkcja' else url_for('index', linia='admin'))

def stworz_arkusz_linii(wb, sheet_title, wpisy_linii, wybrana_data, zmiana_label, l_nr, first_sheet_ref):
    if first_sheet_ref[0]:
        ws_linia = wb.active
        ws_linia.title = sheet_title
        first_sheet_ref[0] = False
    else:
        ws_linia = wb.create_sheet(title=sheet_title)
    ws_linia.views.sheetView[0].showGridLines = True
    font_bold = Font(name="Calibri", size=10, bold=True)
    font_normal = Font(name="Calibri", size=10)
    fill_header = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
    logo_path = 'logo.png'
    if os.path.exists(logo_path):
        try:
            img = Image(logo_path)
            img.width, img.height = 110, 40
            ws_linia.add_image(img, 'A1')
        except Exception: pass
    ws_linia.cell(row=1, column=6, value="Nr dok: CP4/F01").font = Font(name="Calibri", size=9, bold=True)
    ws_linia.cell(row=1, column=8, value="Nr wydania: 3").font = Font(name="Calibri", size=9, bold=True)
    ws_linia.cell(row=1, column=10, value="Data wydania: 18.11.2026").font = Font(name="Calibri", size=9, bold=True)
    ws_linia.cell(row=1, column=12, value="Sporządził: Barbara Łogin").font = Font(name="Calibri", size=9, bold=True)
    thick_black = Side(style='medium', color='000000')
    thin_black = Side(style='thin', color='000000')
    for c_idx in range(6, 13):
        ws_linia.cell(row=1, column=c_idx).border = Border(top=thick_black, bottom=thick_black, left=thick_black if c_idx == 6 else None, right=thick_black if c_idx == 12 else None)
    d_z = datetime.strptime(wybrana_data, '%Y-%m-%d')
    ws_linia.cell(row=5, column=1, value="Data produkcji:").font = font_bold
    ws_linia.cell(row=5, column=2, value=wybrana_data).font = font_normal
    ws_linia.cell(row=5, column=4, value="Dzień roku:").font = font_bold
    ws_linia.cell(row=5, column=5, value=d_z.timetuple().tm_yday).font = font_normal
    ws_linia.cell(row=5, column=6, value="Zmiana:").font = font_bold
    ws_linia.cell(row=5, column=7, value=zmiana_label).font = font_normal
    ws_linia.cell(row=5, column=8, value="Nr linii:").font = font_bold
    ws_linia.cell(row=5, column=9, value=l_nr).font = font_normal
    for c_idx in range(1, 10):
        ws_linia.cell(row=5, column=c_idx).border = Border(top=thick_black, bottom=thick_black, left=thick_black if c_idx == 1 else thin_black, right=thick_black if c_idx == 9 else thin_black)
    ws_linia.cell(row=7, column=1, value="Kontrola pracowników przed przystąpieniem do pracy (jeśli N - powód):").font = Font(name="Calibri", size=9)
    ws_linia.cell(row=7, column=12, value="+").font = font_bold
    ws_linia.cell(row=8, column=1, value="Sprawdzenie sprawności/czystości urządzeń przed rozpoczęciem pracy:").font = Font(name="Calibri", size=9)
    ws_linia.cell(row=8, column=12, value="+").font = font_bold
    for r_idx in [7, 8]:
        for c_idx in range(1, 13):
            ws_linia.cell(row=r_idx, column=c_idx).border = Border(top=thick_black if r_idx == 7 else None, bottom=thick_black if r_idx == 8 else None, left=thick_black if c_idx == 1 else None, right=thick_black if c_idx == 12 else None)
    ws_linia['A3'] = f"ROZCHÓD WEWNĘTRZNY - OCENA PRODUKTU - WYRÓB GOTOWY (ZMIANA {zmiana_label})"
    ws_linia['A3'].font = Font(name="Calibri", size=13, bold=True, color="1F497D")
    ws_linia.merge_cells('F10:H10')
    ws_linia.cell(row=10, column=6, value="Ocena i zwolnienie partii produktu*\nCP4 Wygląd produktu, prawidłowa, czytelna etykieta***")
    for r in range(10, 12):
        for c in range(1, 15):
            cell_curr = ws_linia.cell(row=r, column=c)
            cell_curr.fill = fill_header
            cell_curr.border = Border(top=thick_black if r == 10 else thin_black, bottom=thick_black if r == 11 else thin_black, left=thick_black if c == 1 else thin_black, right=thick_black if c == 14 else thin_black)
            cell_curr.font = Font(name="Calibri", size=9, bold=True, color="FFFFFF")
            cell_curr.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for c_i, h_t in enumerate(["Kod", "Nazwa produktu", "Odbiorca", "Data przydatności / Nr partii", "Ilość"], start=1):
        ws_linia.cell(row=10, column=c_i, value=h_t)
    for c_i, s_t in enumerate(["P", "S", "K"], start=6):
        ws_linia.cell(row=11, column=c_i, value=s_t)
    for c_i, h_t in [(9, "Nr partii etykiety GÓRNEJ/OKUB"), (10, "Nr partii etykiety DOLNEJ"), (11, "Godz. rozpoczęcia"), (12, "Godz. zakończenia"), (13, "Prawidłowe oczyszczenie linii z pozostałych etykiet, banderol, kartonów przed rozpoczęciem produkcji kolejnego produktu*"), (14, "Operator")]:
        ws_linia.cell(row=10, column=c_i, value=h_t)
    ws_linia.row_dimensions[10].height, ws_linia.row_dimensions[11].height = 45, 20
    curr_r = 12
    for item in wpisy_linii:
        w_dane = [str(item['kod']), item['nazwa'], item['odbiorca'], f"{item['data_przyd']} / {item['partia_prod']}", int(item['ilosc']), "+", "+", "+", item['etykieta_gora'], item['etykieta_dol'], item['czas_start'], item['czas_koniec'], " + ", item['operator']]
        for col_idx, val in enumerate(w_dane, start=1):
            cell = ws_linia.cell(row=curr_r, column=col_idx, value=val)
            cell.font = font_normal
            cell.border = Border(top=thin_black, bottom=thick_black if len(wpisy_linii) == (curr_r - 11) else thin_black, left=thick_black if col_idx == 1 else thin_black, right=thick_black if col_idx == 14 else thin_black)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws_linia.row_dimensions[curr_r].height = 24
        curr_r += 1
    foot_r = curr_r + 2
    ws_linia.cell(row=foot_r, column=1, value="***kontrola na początku P, w środku S i na końcu K produkcji danego produktu").font = Font(name="Calibri", size=8, italic=True)
    ws_linia.cell(row=foot_r+1, column=1, value="dodatkowo (3 pomiary) przy zmianie rolki etykiet/kartonu, po awarii sprzętu").font = Font(name="Calibri", size=8, italic=True)
    ws_linia.cell(row=foot_r+3, column=1, value="Weryfikacja brygadzisty / kierownika (podpis): ........................................................................").font = font_bold
    for let, szer in {'A': 12, 'B': 26, 'C': 16, 'D': 24, 'E': 10, 'F': 6, 'G': 6, 'H': 6, 'I': 18, 'J': 18, 'K': 14, 'L': 14, 'M': 24, 'N': 20}.items():
        ws_linia.column_dimensions[let].width = szer

@app.route('/generate', methods=['GET', 'POST'])
def generate():
    if 'user' not in session: return redirect(url_for('login'))
    dzis = teraz_pl().strftime('%Y-%m-%d')
    wybrana_data = request.args.get('data', dzis)
    typ_raportu = request.args.get('typ_raportu', 'rozchod_osobne_arkusze')
    if typ_raportu == 'kompletacja_dzien':
        return redirect(url_for('kompletacja_raport_excel', data_raportu=wybrana_data))
    if typ_raportu == 'miejsca_paletowe_przewoznik':
        return redirect(url_for('kompletacja_raport_palety_excel', data_raportu=wybrana_data))
    wpisy_dla_dnia = [{
        "linia": w.linia, "zmiana": w.zmiana, "kod": w.kod, "nazwa": w.nazwa, "odbiorca": w.odbiorca,
        "ilosc": w.ilosc, "data_przyd": w.data_przyd, "partia_prod": w.partia_prod,
        "etykieta_gora": w.etykieta_gora, "etykieta_dol": w.etykieta_dol,
        "czas_start": w.czas_start, "czas_koniec": w.czas_koniec, "operator": w.operator
    } for w in WpisProdukcyjnyModel.query.filter_by(data=wybrana_data).all()]
    wb = openpyxl.Workbook()
    font_title = Font(name="Calibri", size=14, bold=True, color="1F497D")
    font_header = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_bold = Font(name="Calibri", size=10, bold=True)
    font_normal = Font(name="Calibri", size=10)
    fill_header = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
    thin_border = Border(left=Side(style='thin', color='D9D9D9'), right=Side(style='thin', color='D9D9D9'), top=Side(style='thin', color='D9D9D9'), bottom=Side(style='thin', color='D9D9D9'))

    if typ_raportu == 'postep_realizacja':
        ws_p = wb.active
        ws_p.title = "Postęp Realizacji"
        ws_p.views.sheetView[0].showGridLines = True
        ws_p['A1'] = f"RAPORT POSTĘPU I REALIZACJI PLANU - {wybrana_data}"
        ws_p['A1'].font = font_title
        plan_map = {p.kod: int(p.ilosc) for p in PlanModel.query.filter_by(data=wybrana_data).all()}
        wykonane_map, wykonane_z1_map, wykonane_z2_map = {}, {}, {}
        for item in wpisy_dla_dnia:
            il = int(item['ilosc'])
            wykonane_map[item['kod']] = wykonane_map.get(item['kod'], 0) + il
            if str(item['zmiana']) == '1': wykonane_z1_map[item['kod']] = wykonane_z1_map.get(item['kod'], 0) + il
            elif str(item['zmiana']) == '2': wykonane_z2_map[item['kod']] = wykonane_z2_map.get(item['kod'], 0) + il
        ws_p.row_dimensions[3].height = 25
        for c_idx, h_text in enumerate(["Kod artykułu", "Nazwa produktu", "Odbiorca", "Plan", "Zmiana 1", "Zmiana 2", "Wykonano", "Pozostało", "Nadwyżka", "% Realizacji"], start=1):
            c = ws_p.cell(row=3, column=c_idx, value=h_text)
            c.font, c.fill, c.alignment, c.border = font_header, fill_header, Alignment(horizontal="center", vertical="center"), thin_border
        produkty_all = {p.kod: {"nazwa": p.nazwa, "odbiorca": p.odbiorca} for p in ArtykulModel.query.all()}
        r_p = 4
        for kod, plan_val in plan_map.items():
            wyk = wykonane_map.get(kod, 0)
            wyk1, wyk2 = wykonane_z1_map.get(kod, 0), wykonane_z2_map.get(kod, 0)
            poz, nad = max(plan_val - wyk, 0), max(wyk - plan_val, 0)
            proc = round(wyk / plan_val * 100) if plan_val > 0 else 0
            p_info = produkty_all.get(kod, {})
            for c_idx, val in enumerate([str(kod), p_info.get("nazwa", "Nieznany"), p_info.get("odbiorca", "-"), int(plan_val), int(wyk1), int(wyk2), int(wyk), int(poz), int(nad), f"{proc}%"], start=1):
                cell = ws_p.cell(row=r_p, column=c_idx, value=val)
                cell.font, cell.border, cell.alignment = font_normal, thin_border, Alignment(horizontal="center" if c_idx not in [2, 3] else "left", vertical="center")
            r_p += 1
        for col in ws_p.columns:
            ws_p.column_dimensions[openpyxl.utils.get_column_letter(col[0].column)].width = max(max(len(str(cell.value or '')) for cell in col) + 4, 15)
        download_name = f"Raport_Postepu_{wybrana_data}.xlsx"

    elif typ_raportu == 'wydajnosc':
        ws_wyd = wb.active
        ws_wyd.title = "Raport Wydajności"
        ws_wyd.views.sheetView[0].showGridLines = True
        ws_wyd['A1'] = f"RAPORT WYDAJNOŚCI (SZT/H) - {wybrana_data}"
        ws_wyd['A1'].font = font_title
        stats = {}
        for item in wpisy_dla_dnia:
            key = f"L{item['linia']}_Z{item['zmiana']}"
            if key not in stats: stats[key] = {"sztuki": 0, "przedzialy": []}
            stats[key]["sztuki"] += int(item['ilosc'])
            try:
                t1, t2 = datetime.strptime(item['czas_start'], '%H:%M'), datetime.strptime(item['czas_koniec'], '%H:%M')
                m1, m2 = t1.hour * 60 + t1.minute, t2.hour * 60 + t2.minute
                if m2 > m1: stats[key]["przedzialy"].append((m1, m2))
            except Exception: pass
        ws_wyd.row_dimensions[3].height = 25
        for c_idx, h_text in enumerate(["Linia", "Zmiana", "Wyprodukowano sztuk", "Czas pracy (godziny)", "Wydajność (szt/h)"], start=1):
            c = ws_wyd.cell(row=3, column=c_idx, value=h_text)
            c.font, c.fill, c.alignment, c.border = font_header, fill_header, Alignment(horizontal="center", vertical="center"), thin_border
        r_w = 4
        for l_nr in ['1', '2', '3', '4']:
            for z_nr in ['1', '2']:
                s = stats.get(f"L{l_nr}_Z{z_nr}", {"sztuki": 0, "przedzialy": []})
                godz = round(oblicz_czas_bez_nakladania(s["przedzialy"]) / 60.0, 2)
                wyd = round(s["sztuki"] / godz, 1) if godz > 0 else 0
                for c_idx, val in enumerate([f"Linia {l_nr}", f"Zmiana {z_nr}", int(s["sztuki"]), godz, f"{wyd} szt/h"], start=1):
                    cell = ws_wyd.cell(row=r_w, column=c_idx, value=val)
                    cell.font, cell.border, cell.alignment = font_bold if c_idx in [3, 5] else font_normal, thin_border, Alignment(horizontal="center", vertical="center")
                r_w += 1
        for col in ws_wyd.columns:
            ws_wyd.column_dimensions[openpyxl.utils.get_column_letter(col[0].column)].width = max(max(len(str(cell.value or '')) for cell in col) + 4, 18)
        download_name = f"Raport_Wydajnosci_{wybrana_data}.xlsx"

    elif typ_raportu == 'wydajnosc_rbh':
        ws_rbh = wb.active
        ws_rbh.title = "Wydajność szt na rbh"
        ws_rbh.views.sheetView[0].showGridLines = True
        ws_rbh['A1'] = f"RAPORT WYDAJNOŚCI NA ROBOCZOGODZINĘ (SZT./RBH) - {wybrana_data}"
        ws_rbh['A1'].font = font_title
        sztuki_per_line_shift = {(str(i), z): 0 for i in [1, 2, 3, 4, 5, 6] for z in ['1', '2']}
        for item in wpisy_dla_dnia:
            if (str(item['linia']), str(item['zmiana'])) in sztuki_per_line_shift:
                sztuki_per_line_shift[(str(item['linia']), str(item['zmiana']))] += int(item['ilosc'] or 0)
        now_dt = teraz_pl()
        emp_sec_per_line_shift = {(i, z): 0 for i in [1, 2, 3, 4, 5, 6] for z in ['1', '2']}
        for eh in PracownikSesjaHistoriaModel.query.filter_by(iso_date=wybrana_data).all():
            zm = eh.zmiana or '1'
            if (eh.line_id, zm) in emp_sec_per_line_shift:
                emp_sec_per_line_shift[(eh.line_id, zm)] += int(eh.duration_sec or 0)
        for act in PracownikSesjaAktywnaModel.query.filter_by(iso_date=wybrana_data).all():
            zm = act.zmiana or '1'
            if (act.line_id, zm) in emp_sec_per_line_shift:
                dt_s = parse_iso_dt(act.start_time_iso)
                if dt_s: emp_sec_per_line_shift[(act.line_id, zm)] += max(0, int((now_dt - dt_s).total_seconds()))
        ws_rbh.row_dimensions[3].height = 25
        for c_idx, h_text in enumerate(["Linia", "Zmiana", "Wyprodukowano sztuk", "Suma czasów pracowników (HH:MM:SS)", "Suma czasów pracowników (rbh)", "Wydajność (szt. / rbh)"], start=1):
            c = ws_rbh.cell(row=3, column=c_idx, value=h_text)
            c.font, c.fill, c.alignment, c.border = font_header, fill_header, Alignment(horizontal="center", vertical="center"), thin_border
        r_idx = 4
        for lid in [1, 2, 3, 4, 5, 6]:
            for zm in ['1', '2']:
                szt = sztuki_per_line_shift[(str(lid), zm)]
                sec_total = emp_sec_per_line_shift[(lid, zm)]
                rbh = round(sec_total / 3600.0, 2)
                wyd_rbh = round(szt / (sec_total / 3600.0), 1) if sec_total > 0 else 0.0
                for c_idx, val in enumerate([f"Linia {lid}", f"Zmiana {zm}", szt, format_sec_hhmmss(sec_total), rbh, f"{wyd_rbh} szt./rbh"], start=1):
                    cell = ws_rbh.cell(row=r_idx, column=c_idx, value=val)
                    cell.font, cell.border, cell.alignment = font_bold if c_idx in [3, 6] else font_normal, thin_border, Alignment(horizontal="center", vertical="center")
                r_idx += 1
        for col in ws_rbh.columns:
            ws_rbh.column_dimensions[openpyxl.utils.get_column_letter(col[0].column)].width = max(max(len(str(cell.value or '')) for cell in col) + 4, 20)
        download_name = f"Raport_Wydajnosci_RBH_{wybrana_data}.xlsx"

    elif typ_raportu == 'monitoring_linie_pracownicy':
        ws_m = wb.active
        ws_m.title = "Monitoring Linii i Pracowników"
        ws_m.views.sheetView[0].showGridLines = True
        ws_m['A1'] = f"RAPORT MONITORINGU LINII 1–6 I CZASU PRACOWNIKÓW - {wybrana_data}"
        ws_m['A1'].font = font_title
        zdarzenia = LiniaMonitorZdarzenieModel.query.filter_by(iso_date=wybrana_data).order_by(LiniaMonitorZdarzenieModel.start_iso.desc()).all()
        sesje_hist = PracownikSesjaHistoriaModel.query.filter_by(iso_date=wybrana_data).order_by(PracownikSesjaHistoriaModel.start_time_iso.desc()).all()
        prac_meta = {p.emp_id: p.stanowisko for p in PracownikQrModel.query.all()}
        line_shift_times = {(lid, zm): {"work_sec": 0, "stop_sec": 0} for lid in [1, 2, 3, 4, 5, 6] for zm in ['1', '2']}
        for z in zdarzenia:
            zm_z = z.zmiana or '1'
            if (z.linia_id, zm_z) in line_shift_times:
                if z.event_type == 'PRACA': line_shift_times[(z.linia_id, zm_z)]["work_sec"] += int(z.duration_sec or 0)
                elif z.event_type == 'POSTÓJ': line_shift_times[(z.linia_id, zm_z)]["stop_sec"] += int(z.duration_sec or 0)
        now_dt = teraz_pl()
        for stan_l in LiniaMonitorStanModel.query.all():
            if stan_l.status in ['RUNNING', 'STOPPED'] and stan_l.start_time_iso:
                dt_s = parse_iso_dt(stan_l.start_time_iso)
                zm_s = stan_l.zmiana or '1'
                if dt_s and dt_s.strftime('%Y-%m-%d') == wybrana_data and (stan_l.linia_id, zm_s) in line_shift_times:
                    elapsed_s = max(0, int((now_dt - dt_s).total_seconds()))
                    if stan_l.status == 'RUNNING': line_shift_times[(stan_l.linia_id, zm_s)]["work_sec"] += elapsed_s
                    else: line_shift_times[(stan_l.linia_id, zm_s)]["stop_sec"] += elapsed_s
        ws_m.row_dimensions[3].height = 24
        for c_idx, h_text in enumerate(["Linia", "Zmiana", "Typ zdarzenia", "Rozpoczęcie", "Zakończenie", "Czas trwania", "Przyczyna postoju", "Rozpoczął / Zakończył"], start=1):
            c = ws_m.cell(row=3, column=c_idx, value=h_text)
            c.font, c.fill, c.alignment, c.border = font_header, fill_header, Alignment(horizontal="center", vertical="center"), thin_border
        for idx_s, h_s_text in enumerate(["Linia", "Zmiana", "Łączny czas pracy (HH:MM:SS)", "Łączny czas postojów (HH:MM:SS)", "Praca / Postój (godz.)"], start=10):
            cs = ws_m.cell(row=3, column=idx_s, value=h_s_text)
            cs.font, cs.fill, cs.alignment, cs.border = font_header, fill_header, Alignment(horizontal="center", vertical="center"), thin_border
        row_sum_idx = 4
        for lid in [1, 2, 3, 4, 5, 6]:
            for zm in ['1', '2']:
                w_sec, s_sec = line_shift_times[(lid, zm)]["work_sec"], line_shift_times[(lid, zm)]["stop_sec"]
                for offset_c, val_s in enumerate([f"Linia {lid}", f"Zmiana {zm}", format_sec_hhmmss(w_sec), format_sec_hhmmss(s_sec), f"{round(w_sec / 3600.0, 2)}h / {round(s_sec / 3600.0, 2)}h"]):
                    cell_s = ws_m.cell(row=row_sum_idx, column=10 + offset_c, value=val_s)
                    cell_s.font, cell_s.border, cell_s.alignment = font_bold if offset_c in [0, 2, 3] else font_normal, thin_border, Alignment(horizontal="center", vertical="center")
                row_sum_idx += 1
        rm = 4
        for z in zdarzenia:
            who_txt = f"{z.started_by_login or '-'} → {z.ended_by_login or '-'}"
            for c_idx, val in enumerate([f"Linia {z.linia_id}", f"Zmiana {z.zmiana or '1'}", z.event_type, z.start_iso, z.end_iso, format_sec_hhmmss(z.duration_sec), z.reason or '-', who_txt], start=1):
                cell = ws_m.cell(row=rm, column=c_idx, value=val)
                cell.font, cell.border, cell.alignment = font_normal, thin_border, Alignment(horizontal="center", vertical="center")
            rm += 1

        # --- ARKUSZ 2: CZASY PRACOWNIKÓW (ZDARZENIA + SUMA NA PRACOWNIKA + ŁĄCZNA SUMA NA ZMIANY Z BOKU) ---
        ws_emp = wb.create_sheet(title="Czasy Pracowników")
        ws_emp.views.sheetView[0].showGridLines = True
        ws_emp['A1'] = f"CZASY PRACY PRACOWNIKÓW NA LINIACH - {wybrana_data}"
        ws_emp['A1'].font = font_title

        ws_emp.row_dimensions[3].height = 24
        for c_idx, h_text in enumerate(["ID Pracownika", "Pracownik", "Stanowisko", "Linia", "Zmiana", "Rozpoczęcie", "Zakończenie", "Czas (HH:MM:SS)", "Czas (rbh)", "Zdarzenie / Przebieg"], start=1):
            c = ws_emp.cell(row=3, column=c_idx, value=h_text)
            c.font, c.fill, c.alignment, c.border = font_header, fill_header, Alignment(horizontal="center", vertical="center"), thin_border

        ws_emp['L2'] = "SUMA CZASU PRACY KAŻDEGO PRACOWNIKA"
        ws_emp['L2'].font = Font(name="Calibri", size=11, bold=True, color="1F497D")
        for idx_p, h_p_text in enumerate(["ID Pracownika", "Pracownik", "Stanowisko", "Zmiana 1 (HH:MM:SS)", "Zmiana 2 (HH:MM:SS)", "Łącznie (HH:MM:SS) / rbh"], start=12):
            cp = ws_emp.cell(row=3, column=idx_p, value=h_p_text)
            cp.font, cp.fill, cp.alignment, cp.border = font_header, fill_header, Alignment(horizontal="center", vertical="center"), thin_border

        ws_emp['R2'] = "ŁĄCZNA SUMA CZASU PRACOWNIKÓW WG ZMIAN"
        ws_emp['R2'].font = Font(name="Calibri", size=11, bold=True, color="1F497D")
        for idx_z, h_z_text in enumerate(["Zmiana", "Łączny czas (HH:MM:SS)", "Łączny czas (rbh)"], start=18):
            cz = ws_emp.cell(row=3, column=idx_z, value=h_z_text)
            cz.font, cz.fill, cz.alignment, cz.border = font_header, fill_header, Alignment(horizontal="center", vertical="center"), thin_border

        ws_emp['R9'] = "SUMA CZASU PRACOWNIKÓW WG LINII I ZMIAN"
        ws_emp['R9'].font = Font(name="Calibri", size=11, bold=True, color="1F497D")
        for idx_lz, h_lz_text in enumerate(["Linia", "Zmiana 1 (HH:MM:SS)", "Zmiana 1 (rbh)", "Zmiana 2 (HH:MM:SS)", "Zmiana 2 (rbh)", "Łącznie (HH:MM:SS)", "Łącznie (rbh)"], start=18):
            clz = ws_emp.cell(row=10, column=idx_lz, value=h_lz_text)
            clz.font, clz.fill, clz.alignment, clz.border = font_header, fill_header, Alignment(horizontal="center", vertical="center"), thin_border

        emp_totals = {}
        shift_totals_sec = {"1": 0, "2": 0}
        line_shift_emp_sec = {(lid, zm): 0 for lid in [1, 2, 3, 4, 5, 6] for zm in ["1", "2"]}

        # Zbierz wszystkie sesje pracownika (zamknięte + aktywne) i ułóż chronologicznie, aby rozpoznać przeniesienia na inne linie oraz przerwy
        all_emp_sessions = []
        for s in sesje_hist:
            all_emp_sessions.append({
                "emp_id": s.emp_id,
                "emp_name": s.emp_name,
                "line_id": s.line_id,
                "zmiana": str(s.zmiana or '1'),
                "start_iso": str(s.start_time_iso or ''),
                "end_iso": str(s.end_time_iso or ''),
                "duration_sec": int(s.duration_sec or 0),
                "is_active": False
            })
        for act in PracownikSesjaAktywnaModel.query.filter_by(iso_date=wybrana_data).all():
            dt_s = parse_iso_dt(act.start_time_iso)
            dur_act = max(0, int((now_dt - dt_s).total_seconds())) if dt_s else 0
            all_emp_sessions.append({
                "emp_id": act.emp_id,
                "emp_name": act.emp_name,
                "line_id": act.line_id,
                "zmiana": str(act.zmiana or '1'),
                "start_iso": str(act.start_time_iso or ''),
                "end_iso": now_dt.isoformat(),
                "duration_sec": dur_act,
                "is_active": True
            })

        sessions_by_emp = {}
        for item_s in all_emp_sessions:
            sessions_by_emp.setdefault(item_s["emp_id"], []).append(item_s)

        for emp_k, s_list in sessions_by_emp.items():
            s_list.sort(key=lambda x: x["start_iso"])
            for idx_ev, ev in enumerate(s_list):
                next_ev = s_list[idx_ev + 1] if idx_ev + 1 < len(s_list) else None
                if ev["is_active"]:
                    ev["zdarzenie"] = "Aktywna praca na linii"
                elif next_ev:
                    dt_end = parse_iso_dt(ev["end_iso"])
                    dt_next = parse_iso_dt(next_ev["start_iso"])
                    gap_sec = max(0, int((dt_next - dt_end).total_seconds())) if (dt_end and dt_next) else 0
                    if next_ev["line_id"] != ev["line_id"] and gap_sec <= 15:
                        ev["zdarzenie"] = f"Przeniesienie na Linię {next_ev['line_id']}"
                    elif next_ev["line_id"] != ev["line_id"]:
                        ev["zdarzenie"] = f"Przerwa ({format_sec_hhmmss(gap_sec)}) → przejście na Linię {next_ev['line_id']}"
                    else:
                        ev["zdarzenie"] = f"Przerwa / wymeldowanie ({format_sec_hhmmss(gap_sec)}) → ponowne wejście"
                else:
                    ev["zdarzenie"] = "Zakończenie pracy / wymeldowanie"

        re_row = 4
        for s in sorted(all_emp_sessions, key=lambda x: x["start_iso"], reverse=True):
            dur_s = int(s["duration_sec"] or 0)
            zm_s = str(s["zmiana"] or '1')
            if zm_s not in shift_totals_sec:
                shift_totals_sec[zm_s] = 0
            shift_totals_sec[zm_s] += dur_s
            if (s["line_id"], zm_s) in line_shift_emp_sec:
                line_shift_emp_sec[(s["line_id"], zm_s)] += dur_s

            if s["emp_id"] not in emp_totals:
                emp_totals[s["emp_id"]] = {
                    "emp_id": s["emp_id"],
                    "emp_name": s["emp_name"],
                    "stanowisko": prac_meta.get(s["emp_id"]) or "-",
                    "z1_sec": 0,
                    "z2_sec": 0,
                    "total_sec": 0
                }
            if zm_s == '1':
                emp_totals[s["emp_id"]]["z1_sec"] += dur_s
            elif zm_s == '2':
                emp_totals[s["emp_id"]]["z2_sec"] += dur_s
            emp_totals[s["emp_id"]]["total_sec"] += dur_s

            for c_idx, val in enumerate([
                s["emp_id"], s["emp_name"], prac_meta.get(s["emp_id"]) or "-",
                f"Linia {s['line_id']}", f"Zmiana {zm_s}", s["start_iso"], s["end_iso"],
                format_sec_hhmmss(dur_s), round(dur_s / 3600.0, 2), s.get("zdarzenie") or "-"
            ], start=1):
                cell = ws_emp.cell(row=re_row, column=c_idx, value=val)
                cell.font, cell.border, cell.alignment = font_normal, thin_border, Alignment(horizontal="center", vertical="center")
            re_row += 1

        rp_row = 4
        for emp_k in sorted(emp_totals.keys()):
            et = emp_totals[emp_k]
            tot_rbh = round(et["total_sec"] / 3600.0, 2)
            row_vals = [
                et["emp_id"],
                et["emp_name"],
                et["stanowisko"],
                format_sec_hhmmss(et["z1_sec"]),
                format_sec_hhmmss(et["z2_sec"]),
                f"{format_sec_hhmmss(et['total_sec'])} ({tot_rbh} rbh)"
            ]
            for offset_p, val_p in enumerate(row_vals):
                cell_p = ws_emp.cell(row=rp_row, column=12 + offset_p, value=val_p)
                cell_p.font, cell_p.border, cell_p.alignment = font_bold if offset_p in [0, 5] else font_normal, thin_border, Alignment(horizontal="center", vertical="center")
            rp_row += 1

        rz_row = 4
        for zm_key in ["1", "2"]:
            sec_z = shift_totals_sec.get(zm_key, 0)
            rbh_z = round(sec_z / 3600.0, 2)
            for offset_z, val_z in enumerate([f"Zmiana {zm_key}", format_sec_hhmmss(sec_z), rbh_z]):
                cell_z = ws_emp.cell(row=rz_row, column=18 + offset_z, value=val_z)
                cell_z.font, cell_z.border, cell_z.alignment = font_bold, thin_border, Alignment(horizontal="center", vertical="center")
            rz_row += 1

        razem_sec = sum(shift_totals_sec.values())
        razem_rbh = round(razem_sec / 3600.0, 2)
        for offset_z, val_z in enumerate(["RAZEM ZMIANA 1 + 2", format_sec_hhmmss(razem_sec), razem_rbh]):
            cell_z = ws_emp.cell(row=rz_row, column=18 + offset_z, value=val_z)
            cell_z.font, cell_z.border, cell_z.alignment = font_bold, thin_border, Alignment(horizontal="center", vertical="center")

        rlz_row = 11
        sum_l_z1, sum_l_z2 = 0, 0
        for lid in [1, 2, 3, 4, 5, 6]:
            s1 = line_shift_emp_sec[(lid, "1")]
            s2 = line_shift_emp_sec[(lid, "2")]
            stot = s1 + s2
            sum_l_z1 += s1
            sum_l_z2 += s2
            vals_lz = [
                f"Linia {lid}",
                format_sec_hhmmss(s1),
                round(s1 / 3600.0, 2),
                format_sec_hhmmss(s2),
                round(s2 / 3600.0, 2),
                format_sec_hhmmss(stot),
                round(stot / 3600.0, 2)
            ]
            for offset_lz, val_lz in enumerate(vals_lz):
                cell_lz = ws_emp.cell(row=rlz_row, column=18 + offset_lz, value=val_lz)
                cell_lz.font = font_bold if offset_lz in [0, 5, 6] else font_normal
                cell_lz.border = thin_border
                cell_lz.alignment = Alignment(horizontal="center", vertical="center")
            rlz_row += 1

        sum_l_tot = sum_l_z1 + sum_l_z2
        vals_lz_sum = [
            "RAZEM LINIE 1–6",
            format_sec_hhmmss(sum_l_z1),
            round(sum_l_z1 / 3600.0, 2),
            format_sec_hhmmss(sum_l_z2),
            round(sum_l_z2 / 3600.0, 2),
            format_sec_hhmmss(sum_l_tot),
            round(sum_l_tot / 3600.0, 2)
        ]
        for offset_lz, val_lz in enumerate(vals_lz_sum):
            cell_lz = ws_emp.cell(row=rlz_row, column=18 + offset_lz, value=val_lz)
            cell_lz.font, cell_lz.border, cell_lz.alignment = font_bold, thin_border, Alignment(horizontal="center", vertical="center")

        for sheet_curr in [ws_m, ws_emp]:
            for col in sheet_curr.columns:
                sheet_curr.column_dimensions[openpyxl.utils.get_column_letter(col[0].column)].width = max(max(len(str(cell.value or '')) for cell in col) + 4, 18)
        download_name = f"Raport_Monitoring_Pracownicy_{wybrana_data}.xlsx"

    else:
        if not wpisy_dla_dnia:
            return f"Brak wpisów do wygenerowania dla daty {wybrana_data}!"
        linie_numery, first_sheet_ref = ['1', '2', '3', '4'], [True]
        if typ_raportu == 'rozchod_zmiana_1':
            for l_nr in linie_numery:
                wpisy_z1 = [w for w in wpisy_dla_dnia if str(w['linia']) == l_nr and str(w['zmiana']) == '1']
                if wpisy_z1: stworz_arkusz_linii(wb, f"Linia {l_nr} - Z1", wpisy_z1, wybrana_data, "1", l_nr, first_sheet_ref)
            download_name = f"Raport_Rozchod_Z1_{wybrana_data}.xlsx"
        elif typ_raportu == 'rozchod_zmiana_2':
            for l_nr in linie_numery:
                wpisy_z2 = [w for w in wpisy_dla_dnia if str(w['linia']) == l_nr and str(w['zmiana']) == '2']
                if wpisy_z2: stworz_arkusz_linii(wb, f"Linia {l_nr} - Z2", wpisy_z2, wybrana_data, "2", l_nr, first_sheet_ref)
            download_name = f"Raport_Rozchod_Z2_{wybrana_data}.xlsx"
        else:
            for zm_nr in ['1', '2']:
                for l_nr in linie_numery:
                    wpisy_z = [w for w in wpisy_dla_dnia if str(w['linia']) == l_nr and str(w['zmiana']) == zm_nr]
                    if wpisy_z: stworz_arkusz_linii(wb, f"Linia {l_nr} - Z{zm_nr}", wpisy_z, wybrana_data, zm_nr, l_nr, first_sheet_ref)
            download_name = f"Raport_Rozchod_Z1_Z2_{wybrana_data}.xlsx"
        if first_sheet_ref[0]:
            return f"Brak wpisów dla wybranego kryterium zmiany w dniu {wybrana_data}!"

    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)
    return send_file(bio, as_attachment=True, download_name=download_name, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

if __name__ == '__main__':
    app.run(port=5000, debug=True)
