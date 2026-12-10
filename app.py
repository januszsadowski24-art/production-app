from flask import Flask, render_template_string, request, redirect, url_for, send_file, session, jsonify
import openpyxl
from openpyxl.drawing.image import Image
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from datetime import datetime, timedelta
from zoneinfo import ZoneInfo
import os
import re
import json
import io
import math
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
    indeks_w = db.Column(db.String(80), nullable=False)
    nazwa_w = db.Column(db.String(250), nullable=False, default="")
    ilosc_w = db.Column(db.Integer, nullable=False, default=0)
    jm = db.Column(db.String(20), nullable=False, default="szt.")
    data_minimalna = db.Column(db.String(20), nullable=False, default="")
    stol_nr = db.Column(db.String(10), nullable=False, default="")  # "", "1", "2", "3"
    ilosc_spakowana = db.Column(db.Integer, nullable=False, default=0)
    status = db.Column(db.String(30), nullable=False, default="NOWE")  # NOWE / PRZYPISANE / ZAKONCZONE
    created_by = db.Column(db.String(80), nullable=True)
    created_at = db.Column(db.String(50), nullable=True)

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

def _normalizuj_date_str(val):
    if val is None:
        return ""
    if isinstance(val, datetime):
        return val.strftime('%Y-%m-%d')
    s = str(val).strip()
    if not s:
        return ""
    m_iso = re.match(r'^(\d{4})[-./](\d{1,2})[-./](\d{1,2})$', s)
    if m_iso:
        return f"{int(m_iso.group(1)):04d}-{int(m_iso.group(2)):02d}-{int(m_iso.group(3)):02d}"
    m_pl = re.match(r'^(\d{1,2})[-./](\d{1,2})[-./](\d{4})$', s)
    if m_pl:
        return f"{int(m_pl.group(3)):04d}-{int(m_pl.group(2)):02d}-{int(m_pl.group(1)):02d}"
    return s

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
            _zapewnij_luz_w_katalog_w(idx_w, art.indeks_luzu, art.nazwa, "szt.")
            zmiana = True
    for kw in KompletacjaKatalogWModel.query.all():
        if kw.indeks_luzu:
            _zapewnij_luz_w_katalog_w(kw.indeks_w, kw.indeks_luzu, "", kw.jm or "szt.")
            zmiana = True
    if zmiana:
        db.session.commit()

with app.app_context():
    db.create_all()

    try:
        with db.engine.begin() as conn:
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
                "ALTER TABLE kompletacja_historia ADD COLUMN IF NOT EXISTS typ_palety VARCHAR(30) DEFAULT ''"
            ]:
                conn.execute(text(col_sql))
    except Exception:
        pass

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
        return 'mod_kompletacja' in dostep_lista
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
    zdarzenia_db = LiniaMonitorZdarzenieModel.query.all()
    aktywne_db = PracownikSesjaAktywnaModel.query.all()
    historia_emp_db = PracownikSesjaHistoriaModel.query.all()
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
        "mod_kompletacja_nazwa": "🛒 Moduł Kompletacji (Zlecenia / Stoły 1–3 / MIX)",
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
        "mod_kompletacja_nazwa": "🛒 Order Picking Module (Orders / Tables 1–3 / MIX)",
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
        "mod_kompletacja_nazwa": "🛒 Модуль Комплектації (Замовлення / Столи 1–3 / MIX)",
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
        "mod_kompletacja_nazwa": "🛒 Módulo de Preparación (Pedidos / Mesas 1–3 / MIX)",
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

# --- SZABLONY HTML ---

LOGIN_HTML = '''
<!DOCTYPE html>
<html lang="{{ lang }}">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>{{ t.logowanie_tytul }}</title>
    <style>
        body { font-family: 'Segoe UI', Tahoma, sans-serif; background: linear-gradient(135deg, #003366 0%, #0059b3 100%); display: flex; justify-content: center; align-items: center; min-height: 100vh; margin: 0; color: #333; padding: 15px; box-sizing: border-box; }
        .login-box { background: white; padding: 36px 40px; border-radius: 12px; box-shadow: 0 10px 30px rgba(0,0,0,0.3); width: 100%; max-width: 440px; text-align: center; }
        .login-box h2 { color: #003366; margin-top: 8px; margin-bottom: 20px; font-size: 22px; }
        .lang-bar { display: flex; justify-content: flex-end; gap: 6px; margin-bottom: 10px; }
        .lang-btn { text-decoration: none; padding: 4px 8px; border-radius: 6px; font-size: 12px; font-weight: bold; background: #f1f5f9; color: #334155; border: 1px solid #cbd5e1; }
        .lang-btn.active { background: #003366; color: white; border-color: #003366; }
        .form-group { text-align: left; margin-bottom: 16px; }
        .form-group label { display: block; font-weight: bold; margin-bottom: 6px; color: #555; font-size: 14px; }
        .form-group input, .form-group select { width: 100%; padding: 12px; border: 1px solid #ccc; border-radius: 6px; font-size: 15px; box-sizing: border-box; background: #fff; }
        .module-cards { display: flex; flex-direction: column; gap: 10px; }
        .mod-option { display: flex; align-items: center; gap: 10px; padding: 12px 14px; border: 2px solid #cbd5e1; border-radius: 8px; cursor: pointer; transition: 0.2s; background: #f8fafc; font-weight: bold; color: #1e293b; font-size: 14px; }
        .mod-option:hover { border-color: #0059b3; background: #eff6ff; }
        .mod-option input[type="radio"] { width: auto; accent-color: #003366; transform: scale(1.2); }
        .btn-login { width: 100%; background: #28a745; color: white; border: none; padding: 14px; font-size: 16px; font-weight: bold; border-radius: 6px; cursor: pointer; margin-top: 10px; transition: 0.2s; }
        .btn-login:hover { background: #218838; }
        .error { background: #f8d7da; color: #721c24; padding: 10px; border-radius: 6px; margin-bottom: 15px; font-size: 14px; font-weight: bold; }
    </style>
</head>
<body>
    <div class="login-box">
        <div class="lang-bar">
            <a href="/set_lang/pl" class="lang-btn {% if lang=='pl' %}active{% endif %}">🇵🇱 PL</a>
            <a href="/set_lang/en" class="lang-btn {% if lang=='en' %}active{% endif %}">🇬🇧 EN</a>
            <a href="/set_lang/uk" class="lang-btn {% if lang=='uk' %}active{% endif %}">🇺🇦 UK</a>
            <a href="/set_lang/es" class="lang-btn {% if lang=='es' %}active{% endif %}">🇪🇸 ES</a>
        </div>
        <div style="font-size: 40px;">🏭</div>
        <h2>{{ t.logowanie_tytul }}</h2>
        {% if blad %}<div class="error">{{ blad }}</div>{% endif %}
        <form method="POST" action="/login">
            <div class="form-group">
                <label>{{ t.wybierz_modul_lbl }}</label>
                <div class="module-cards">
                    <label class="mod-option">
                        <input type="radio" name="modul" value="koncowki" {% if selected_modul != 'produkcja' and selected_modul != 'kompletacja' %}checked{% endif %}>
                        <span>{{ t.mod_koncowki_nazwa }}</span>
                    </label>
                    <label class="mod-option">
                        <input type="radio" name="modul" value="produkcja" {% if selected_modul == 'produkcja' %}checked{% endif %}>
                        <span>{{ t.mod_produkcja_nazwa }}</span>
                    </label>
                    <label class="mod-option">
                        <input type="radio" name="modul" value="kompletacja" {% if selected_modul == 'kompletacja' %}checked{% endif %}>
                        <span>{{ t.mod_kompletacja_nazwa }}</span>
                    </label>
                </div>
            </div>
            <div class="form-group">
                <label>{{ t.login }}</label>
                <input type="text" name="username" required autofocus>
            </div>
            <div class="form-group">
                <label>{{ t.haslo }}</label>
                <input type="password" name="password" required>
            </div>
            <button type="submit" class="btn-login">{{ t.zaloguj }}</button>
        </form>
    </div>
</body>
</html>
'''

MAIN_HTML = """
<!DOCTYPE html>
<html lang="{{ lang }}">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>{{ t.tytul }}</title>
    <style>
        body { font-family: 'Segoe UI', Tahoma, sans-serif; background-color: #f4f6f9; margin: 0; padding: 15px; color: #333; }
        .container { max-width: 1150px; margin: auto; background: white; padding: 20px 25px; border-radius: 10px; box-shadow: 0 4px 15px rgba(0,0,0,0.08); }
        .top-bar { display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; border-bottom: 3px solid #003366; padding-bottom: 12px; margin-bottom: 20px; gap: 10px; }
        .top-bar h1 { margin: 0; color: #003366; font-size: 22px; }
        .user-info { font-size: 14px; background: #e9ecef; padding: 8px 14px; border-radius: 6px; display: flex; gap: 10px; align-items: center; flex-wrap: wrap; }
        .logout-btn { background: #dc3545; color: white; text-decoration: none; padding: 5px 10px; border-radius: 4px; font-weight: bold; font-size: 13px; }
        .switch-mod-btn { background: #0f766e; color: white; text-decoration: none; padding: 5px 10px; border-radius: 4px; font-weight: bold; font-size: 13px; }
        .lang-mini { text-decoration: none; padding: 3px 7px; border-radius: 4px; font-size: 12px; font-weight: bold; background: #fff; color: #003366; border: 1px solid #cbd5e1; }
        .lang-mini.active { background: #003366; color: #fff; }
        .shift-overlay { text-align: center; padding: 50px 20px; background: #e9f2fa; border-radius: 8px; border: 2px dashed #0059b3; }
        .shift-btn { font-size: 18px; padding: 12px 25px; margin: 10px; cursor: pointer; background: #0059b3; color: white; border: none; border-radius: 6px; font-weight: bold; }
        .tabs { display: flex; flex-wrap: wrap; gap: 6px; margin-bottom: 20px; border-bottom: 2px solid #dee2e6; padding-bottom: 10px; }
        .tab-btn { padding: 10px 14px; text-decoration: none; background: #e9ecef; color: #495057; font-weight: bold; border-radius: 6px; transition: 0.2s; font-size: 14px; }
        .tab-btn:hover { background: #dde2e6; }
        .tab-btn.active { background: #003366; color: white; }
        .tab-btn.admin-tab { background: #fff3cd; color: #856404; border: 1px solid #ffeeba; }
        .tab-btn.admin-tab.active { background: #856404; color: white; }
        .tab-btn.raport-tab { background: #e8f5e9; color: #1b5e20; border: 1px solid #c8e6c9; }
        .tab-btn.raport-tab.active { background: #1b5e20; color: white; }
        .tab-btn.magazyn-tab { background: #e0f2fe; color: #075985; border: 1px solid #bae6fd; }
        .tab-btn.magazyn-tab.active { background: #0369a1; color: white; }
        .tab-btn.luz-tab { background: #fef3c7; color: #92400e; border: 1px solid #fde68a; }
        .tab-btn.luz-tab.active { background: #b45309; color: white; }
        .form-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 15px; background: #f8f9fa; padding: 20px; border-radius: 8px; border: 1px solid #dee2e6; margin-bottom: 20px; }
        .form-group { display: flex; flex-direction: column; }
        .form-group label { font-size: 13px; font-weight: bold; margin-bottom: 5px; color: #495057; }
        .form-group input, .form-group select { padding: 10px; font-size: 15px; border: 1px solid #ced4da; border-radius: 5px; }
        .form-group input[readonly] { background-color: #e9ecef; color: #333; font-weight: bold; }
        .time-box { grid-column: 1 / -1; background: #e8f4fd; border: 2px solid #90caf9; padding: 15px; border-radius: 8px; display: flex; flex-wrap: wrap; gap: 15px; align-items: flex-end; }
        .time-btn { padding: 10px 15px; font-size: 14px; font-weight: bold; border: none; border-radius: 5px; cursor: pointer; color: white; transition: 0.2s; }
        .btn-start { background: #0277bd; }
        .btn-koniec { background: #2e7d32; }
        .bhp-box { grid-column: 1 / -1; background: #fff8e1; border: 2px solid #ffc107; padding: 15px; border-radius: 6px; margin-top: 5px; }
        .bhp-item { display: flex; align-items: flex-start; gap: 10px; margin-bottom: 10px; font-size: 14px; font-weight: bold; color: #333; cursor: pointer; }
        .bhp-item input { width: 20px; height: 20px; margin-top: 2px; cursor: pointer; }
        .btn-submit { grid-column: 1 / -1; background: #28a745; color: white; border: none; padding: 14px; font-size: 16px; font-weight: bold; border-radius: 6px; cursor: pointer; margin-top: 5px; }
        table { width: 100%; border-collapse: collapse; margin-top: 15px; font-size: 14px; }
        th, td { border: 1px solid #dee2e6; padding: 10px; text-align: left; }
        th { background-color: #003366; color: white; }
        tr:nth-child(even) { background-color: #f8f9fa; }
        .btn-excel { display: inline-block; background: #1d6f42; color: white; padding: 12px 20px; text-decoration: none; font-weight: bold; border-radius: 6px; margin-top: 15px; font-size: 15px; border: none; cursor: pointer; }
        .alert { padding: 12px; background: #d4edda; color: #155724; border: 1px solid #c3e6cb; border-radius: 6px; margin-bottom: 15px; font-weight: bold; }
        .alert-danger { background: #f8d7da; color: #721c24; border-color: #f5c6cb; }
        .summary-box { background: #e9f2fa; padding: 15px; border-radius: 6px; border-left: 5px solid #003366; margin-bottom: 20px; font-size: 15px; }
        .progress-container { width: 100%; background-color: #e9ecef; border-radius: 8px; overflow: hidden; height: 26px; margin-top: 6px; border: 1px solid #ced4da; }
        .progress-bar { height: 100%; text-align: center; line-height: 26px; color: white; font-weight: bold; font-size: 13px; transition: width 0.4s; }
        .bg-green { background-color: #28a745; }
        .bg-blue { background-color: #0059b3; }
        .bg-orange { background-color: #fd7e14; }
        .prog-card { border: 1px solid #dee2e6; padding: 15px; border-radius: 8px; margin-bottom: 12px; background: #fff; box-shadow: 0 2px 5px rgba(0,0,0,0.03); }
        .action-del { color: #dc3545; font-weight: bold; text-decoration: none; font-size: 13px; margin-left: 8px; }
        .action-edit { color: #0059b3; font-weight: bold; text-decoration: none; font-size: 13px; }
        .edit-modal { background: #fff3cd; border: 2px solid #ffc107; padding: 15px; border-radius: 8px; margin-bottom: 20px; }
        .badge-ok { background: #d4edda; color: #155724; padding: 3px 6px; border-radius: 4px; font-size: 12px; font-weight: bold; }
        .badge-typ { background: #e0f2fe; color: #0369a1; padding: 3px 7px; border-radius: 4px; font-size: 12px; font-weight: bold; }
    </style>
    <script>
        const produktyBaza = {{ produkty_json | safe }};
        const partieOpakowan = {{ partie_opakowan_json | safe }};
        const tWyborKodu = "{{ t.wybierz_kod }}";

        function aktualizujFormularz() {
            const kodSelect = document.getElementById("kod");
            const dataProdInput = document.getElementById("data_produkcji");
            if (!kodSelect || !dataProdInput) return;

            const kod = kodSelect.value;
            const dataProd = dataProdInput.value;
            const dane = produktyBaza[kod];

            if (dane) {
                document.getElementById("nazwa_display").value = dane.nazwa;
                document.getElementById("odbiorca_display").value = dane.odbiorca;
                const d = new Date(dataProd);
                if (!isNaN(d.getTime())) {
                    const mhdDni = parseInt(dane.mhd_max || 0, 10) > 0 ? parseInt(dane.mhd_max, 10) : 4;
                    d.setDate(d.getDate() + mhdDni);
                    document.getElementById("data_przydatnosci").value = d.toISOString().split('T')[0];
                    const start = new Date(d.getFullYear(), 0, 0);
                    const diff = d - start;
                    const oneDay = 1000 * 60 * 60 * 24;
                    const dayOfYear = Math.floor(diff / oneDay);
                    const rokKrotki = d.getFullYear().toString().slice(-2);
                    document.getElementById("partia_prod").value = "L" + rokKrotki + dayOfYear.toString().padStart(3, '0');
                }
                const zrodloGora = dane.partia_gora_zrodlo || "oety_1";
                const zrodloDol = dane.partia_dol_zrodlo || "oety_2";
                const indGora = (dane[zrodloGora] || "").trim();
                const indDol = (dane[zrodloDol] || "").trim();
                const partiaGora = indGora ? (partieOpakowan[indGora] || "") : "";
                const partiaDol = indDol ? (partieOpakowan[indDol] || "") : "";

                const elGora = document.getElementById("etykieta_gora");
                const elDol = document.getElementById("etykieta_dol");
                if (elGora) elGora.value = partiaGora ? (indGora + " [" + partiaGora + "]") : indGora;
                if (elDol) elDol.value = partiaDol ? (indDol + " [" + partiaDol + "]") : indDol;
            } else {
                document.getElementById("nazwa_display").value = "";
                document.getElementById("odbiorca_display").value = "";
                document.getElementById("data_przydatnosci").value = "";
                document.getElementById("partia_prod").value = "";
            }
        }

        function terazHHMM() {
            const now = new Date();
            return now.getHours().toString().padStart(2, '0') + ":" + now.getMinutes().toString().padStart(2, '0');
        }

        function ustawStart() {
            const czas = terazHHMM();
            document.getElementById("czas_start").value = czas;
            localStorage.setItem('aktywny_start_linia_{{ aktywna_karta }}_{{ wybrana_data }}', czas);
            alert("Zarejestrowano START palety o godzinie: " + czas + ". Uzupełnij ilość i kliknij Koniec Palety po zakończeniu.");
        }

        function ustawKoniec() {
            const czas = terazHHMM();
            document.getElementById("czas_koniec").value = czas;
            localStorage.removeItem('aktywny_start_linia_{{ aktywna_karta }}_{{ wybrana_data }}');
        }

        function zapiszWyborKodu() {
            const kodEl = document.getElementById("kod");
            if (kodEl) localStorage.setItem('aktywny_kod_linia_{{ aktywna_karta }}', kodEl.value);
        }

        function wyczyscPamiecPoWyslaniu() {
            localStorage.removeItem('aktywny_start_linia_{{ aktywna_karta }}_{{ wybrana_data }}');
            localStorage.removeItem('aktywny_kod_linia_{{ aktywna_karta }}');
            return true;
        }

        window.addEventListener('DOMContentLoaded', () => {
            const startInput = document.getElementById("czas_start");
            const zapisanyStart = localStorage.getItem('aktywny_start_linia_{{ aktywna_karta }}_{{ wybrana_data }}');
            if (startInput && zapisanyStart && !startInput.value) startInput.value = zapisanyStart;

            const kodSelect = document.getElementById("kod");
            const zapisanyKod = localStorage.getItem('aktywny_kod_linia_{{ aktywna_karta }}');
            if (kodSelect && zapisanyKod && produktyBaza[zapisanyKod]) {
                kodSelect.value = zapisanyKod;
                aktualizujFormularz();
            }
        });
    </script>
</head>
<body>
<div class="container">
    <div class="top-bar">
        <h1>🏭 {{ t.tytul }}</h1>
        <div class="user-info">
            <span>
                <a href="/set_lang/pl" class="lang-mini {% if lang=='pl' %}active{% endif %}">PL</a>
                <a href="/set_lang/en" class="lang-mini {% if lang=='en' %}active{% endif %}">EN</a>
                <a href="/set_lang/uk" class="lang-mini {% if lang=='uk' %}active{% endif %}">UK</a>
                <a href="/set_lang/es" class="lang-mini {% if lang=='es' %}active{% endif %}">ES</a>
            </span>
            {% if zmiana %}
            <span>👤 {{ t.zalog_op }}: <strong>{{ user.pelna_nazwa }}</strong> | 🕒 {{ t.zmiana }}: <strong>{{ zmiana }}</strong></span>
            <a href="/zmien_zmiane" style="color: #0059b3; font-weight: bold;">[{{ t.zmien_zm }}]</a>
            {% else %}
            <span>👤 <strong>{{ user.pelna_nazwa }}</strong></span>
            {% endif %}
            {% if ma_dostep_produkcja %}<a href="/produkcja" class="switch-mod-btn">⚙️ Linie 1–6</a>{% endif %}
            {% if ma_dostep_kompletacja %}<a href="/kompletacja" class="switch-mod-btn" style="background:#4338ca;">🛒 Kompletacja</a>{% endif %}
            <a href="/logout" class="logout-btn">{{ t.wyloguj }}</a>
        </div>
    </div>

    {% if komunikat %}<div class="alert">{{ komunikat }}</div>{% endif %}
    {% if blad %}<div class="alert alert-danger">{{ blad }}</div>{% endif %}

    {% if not zmiana %}
    <div class="shift-overlay">
        <h2>{{ t.wybierz_zm }}</h2>
        <form method="POST" action="/ustaw_zmiane">
            <button type="submit" name="zmiana" value="1" class="shift-btn">Zmiana 1 (06:00 - 14:00)</button>
            <button type="submit" name="zmiana" value="2" class="shift-btn">Zmiana 2 (14:00 - 22:00)</button>
        </form>
    </div>
    {% else %}
    <div class="tabs">
        {% if '1' in user.dostep or user.rola == 'admin' %}<a href="/?tab=1&data={{ wybrana_data }}" class="tab-btn {% if aktywna_karta == '1' %}active{% endif %}">{{ t.linia_1 }}</a>{% endif %}
        {% if '2' in user.dostep or user.rola == 'admin' %}<a href="/?tab=2&data={{ wybrana_data }}" class="tab-btn {% if aktywna_karta == '2' %}active{% endif %}">{{ t.linia_2 }}</a>{% endif %}
        {% if '3' in user.dostep or user.rola == 'admin' %}<a href="/?tab=3&data={{ wybrana_data }}" class="tab-btn {% if aktywna_karta == '3' %}active{% endif %}">{{ t.linia_3 }}</a>{% endif %}
        {% if '4' in user.dostep or user.rola == 'admin' %}<a href="/?tab=4&data={{ wybrana_data }}" class="tab-btn {% if aktywna_karta == '4' %}active{% endif %}">{{ t.linia_4 }}</a>{% endif %}
        {% if 'plan' in user.dostep or user.rola == 'admin' %}<a href="/?tab=plan&data={{ wybrana_data }}" class="tab-btn {% if aktywna_karta == 'plan' %}active{% endif %}">📅 {{ t.plan_tab }}</a>{% endif %}
        {% if 'progress' in user.dostep or user.rola == 'admin' %}<a href="/?tab=progress&data={{ wybrana_data }}" class="tab-btn {% if aktywna_karta == 'progress' %}active{% endif %}">📊 {{ t.prog_tab }}</a>{% endif %}
        {% if 'wydajnosc' in user.dostep or user.rola == 'admin' %}<a href="/?tab=wydajnosc&data={{ wybrana_data }}" class="tab-btn {% if aktywna_karta == 'wydajnosc' %}active{% endif %}">⚡ {{ t.wydajnosc_tab }}</a>{% endif %}
        {% if 'raporty' in user.dostep or user.rola == 'admin' %}<a href="/?tab=raporty&data={{ wybrana_data }}" class="tab-btn raport-tab {% if aktywna_karta == 'raporty' %}active{% endif %}">📥 {{ t.raporty_tab }}</a>{% endif %}
        {% if 'magazyn_opak' in user.dostep or user.rola == 'admin' %}<a href="/?tab=magazyn_opak&data={{ wybrana_data }}" class="tab-btn magazyn-tab {% if aktywna_karta == 'magazyn_opak' %}active{% endif %}">📦 {{ t.magazyn_tab }}</a>{% endif %}
        {% if 'magazyn_luz' in user.dostep or user.rola == 'admin' %}<a href="/?tab=magazyn_luz&data={{ wybrana_data }}" class="tab-btn luz-tab {% if aktywna_karta == 'magazyn_luz' %}active{% endif %}">🥫 {{ t.magazyn_luz_tab }}</a>{% endif %}
        {% if 'db_art' in user.dostep or user.rola == 'admin' %}<a href="/?tab=db_art&data={{ wybrana_data }}" class="tab-btn {% if aktywna_karta == 'db_art' %}active{% endif %}">🗃️ {{ t.db_art_tab }}</a>{% endif %}
        {% if user.rola == 'admin' %}<a href="/?tab=admin&data={{ wybrana_data }}" class="tab-btn admin-tab {% if aktywna_karta == 'admin' %}active{% endif %}">🔐 {{ t.admin_tab }}</a>{% endif %}
    </div>

    {% if aktywna_karta in ['1', '2', '3', '4'] %}
        <h2>{{ t.zarejestruj }} {{ t['linia_' + aktywna_karta] }}</h2>
        {% if edytowany_wpis %}
        <div class="edit-modal">
            <h3>✏️ Edycja ilości dla wpisu: {{ edytowany_wpis.kod }} - {{ edytowany_wpis.nazwa }}</h3>
            <form method="POST" action="/edytuj_wpis/{{ edytowany_wpis.id }}" style="display: flex; gap: 15px; align-items: flex-end; flex-wrap: wrap;">
                <input type="hidden" name="tab" value="{{ aktywna_karta }}">
                <input type="hidden" name="data_powrotu" value="{{ wybrana_data }}">
                <div class="form-group">
                    <label>{{ t.nowa_ilosc_szt }}</label>
                    <input type="number" name="nowa_ilosc" value="{{ edytowany_wpis.ilosc }}" required min="1" style="width: 150px;">
                </div>
                <button type="submit" class="btn-submit" style="margin-top: 0; padding: 10px 20px; width: auto;">{{ t.zapisz_zmiane_btn }}</button>
                <a href="/?tab={{ aktywna_karta }}&data={{ wybrana_data }}" style="padding: 10px 15px; background: #6c757d; color: white; text-decoration: none; border-radius: 5px; font-weight: bold;">{{ t.anuluj_btn }}</a>
            </form>
        </div>
        {% endif %}

        <form method="POST" action="/dodaj" onsubmit="return wyczyscPamiecPoWyslaniu()">
            <input type="hidden" name="linia" value="{{ aktywna_karta }}">
            <div class="form-grid">
                <div class="form-group">
                    <label>{{ t.data_prod }}</label>
                    <input type="date" id="data_produkcji" name="data_produkcji" value="{{ wybrana_data }}" onchange="window.location.href='/?tab={{ aktywna_karta }}&data=' + this.value" required>
                </div>
                <div class="form-group">
                    <label>{{ t.kod_art }}</label>
                    <select id="kod" name="kod" onchange="zapiszWyborKodu(); aktualizujFormularz()" required>
                        <option value="">{{ t.wybierz_kod }}</option>
                        {% for k in kody_lista %}
                        <option value="{{ k }}">{{ k }} - {{ produkty[k].nazwa }} {% if plan_dzis.get(k) %}({{ t.plan_lbl }}: {{ plan_dzis[k] }} szt.){% endif %}</option>
                        {% endfor %}
                    </select>
                </div>
                <div class="form-group">
                    <label>{{ t.ilosc_szt }}</label>
                    <input type="number" id="ilosc" name="ilosc" min="1" placeholder="{{ t.ph_ilosc }}" required>
                </div>
                <div class="form-group">
                    <label>{{ t.nazwa_ind }}</label>
                    <input type="text" id="nazwa_display" readonly>
                </div>
                <div class="form-group">
                    <label>{{ t.odbiorca }}</label>
                    <input type="text" id="odbiorca_display" readonly>
                </div>
                <div class="form-group">
                    <label>{{ t.data_przyd }}</label>
                    <input type="text" id="data_przydatnosci" name="data_przydatnosci" readonly required>
                </div>
                <div class="form-group">
                    <label>{{ t.nr_partii }}</label>
                    <input type="text" id="partia_prod" name="partia_prod" readonly required>
                </div>
                <div class="form-group">
                    <label>{{ t.ety_gora }}</label>
                    <input type="text" id="etykieta_gora" name="etykieta_gora" placeholder="{{ t.ph_etygora }}" required>
                </div>
                <div class="form-group">
                    <label>{{ t.ety_dol }}</label>
                    <input type="text" id="etykieta_dol" name="etykieta_dol" placeholder="{{ t.ph_etydol }}" required>
                </div>
                <div class="form-group">
                    <label>{{ t.operator }}</label>
                    <input type="text" value="{{ user.pelna_nazwa }}" readonly>
                </div>

                <div class="time-box">
                    <div style="flex: 1 1 100%; font-weight: bold; color: #01579b; font-size: 14px;">⏱️ {{ t.czas_pracy_tytul }} <span style="font-weight: normal; font-size: 13px;">{{ t.czas_opis }}</span></div>
                    <button type="button" class="time-btn btn-start" onclick="ustawStart()">▶️ {{ t.start_palety }}</button>
                    <div class="form-group" style="margin: 0;">
                        <label>{{ t.czas_start_lbl }}</label>
                        <input type="time" id="czas_start" name="czas_start" required>
                    </div>
                    <button type="button" class="time-btn btn-koniec" onclick="ustawKoniec()">⏹️ {{ t.koniec_palety }}</button>
                    <div class="form-group" style="margin: 0;">
                        <label>{{ t.czas_koniec_lbl }}</label>
                        <input type="time" id="czas_koniec" name="czas_koniec" required>
                    </div>
                </div>

                <div class="bhp-box">
                    <div style="margin-bottom: 10px; color: #856404; font-weight: bold; font-size: 15px;">⚠️ {{ t.bhp_tytul }}</div>
                    <label class="bhp-item">
                        <input type="checkbox" name="potwierdzenie_kontroli" value="TAK" required>
                        <span>{{ t.bhp_1 }}</span>
                    </label>
                    <label class="bhp-item" style="margin-bottom: 0;">
                        <input type="checkbox" name="potwierdzenie_oczyszczenia" value="TAK" required>
                        <span>{{ t.bhp_2 }}</span>
                    </label>
                </div>

                <button type="submit" class="btn-submit">➕ {{ t.dodaj_btn }}</button>
            </div>
        </form>

        <h3>{{ t.realizacja_biez }} ({{ t['linia_' + aktywna_karta] }} | {{ wybrana_data }}):</h3>
        {% if wpisy_linii %}
        <div style="overflow-x: auto;">
        <table>
            <thead>
                <tr>
                    <th>{{ t.tabela_nr }}</th><th>{{ t.kol_kod }}</th><th>{{ t.kol_nazwa }}</th><th>{{ t.tabela_ilosc }}</th>
                    <th>{{ t.tabela_czas }}</th><th>{{ t.tabela_bhp }}</th><th>{{ t.tabela_szczegoly }}</th><th>{{ t.operator }}</th><th>{{ t.kol_akcja }}</th>
                </tr>
            </thead>
            <tbody>
                {% for w in wpisy_linii %}
                <tr>
                    <td>{{ loop.index }}</td>
                    <td><strong>{{ w.kod }}</strong></td>
                    <td>{{ w.nazwa }}</td>
                    <td><strong>{{ w.ilosc }} szt.</strong></td>
                    <td>🕒 {{ w.czas_start }} - {{ w.czas_koniec }}</td>
                    <td><span class="badge-ok">✔ Kontrola</span> <span class="badge-ok">✔ Oczyszczenie</span></td>
                    <td>Przyd: {{ w.data_przyd }} | Partia: {{ w.partia_prod }}<br>Góra: {{ w.etykieta_gora }} | Dół: {{ w.etykieta_dol }}</td>
                    <td>{{ w.operator }}</td>
                    <td>
                        <a href="/?tab={{ aktywna_karta }}&data={{ wybrana_data }}&edit_id={{ w.id }}" class="action-edit">{{ t.edytuj }}</a>
                        {% if user.rola == 'admin' %}
                        <a href="/usun_wpis/{{ w.id }}?tab={{ aktywna_karta }}&data={{ wybrana_data }}" class="action-del" onclick="return confirm('Usunąć ten wpis?')">{{ t.usun }}</a>
                        {% endif %}
                    </td>
                </tr>
                {% endfor %}
            </tbody>
        </table>
        </div>
        <p style="font-size: 16px; margin-top: 15px;"><strong>{{ t.lacznie }} {{ suma_linii }} szt.</strong></p>
        {% else %}<p style="color: #666;">{{ t.brak_wpisow }}</p>{% endif %}

    {% elif aktywna_karta == 'progress' %}
        <h2>📊 {{ t.postep_tytul }} ({{ wybrana_data }})</h2>
        <form method="GET" action="/" style="margin-bottom: 20px; display: flex; gap: 10px; align-items: center;">
            <input type="hidden" name="tab" value="progress">
            <label style="font-weight: bold;">{{ t.wybierz_dzien_prog }}</label>
            <input type="date" name="data" value="{{ wybrana_data }}" onchange="this.form.submit()" style="padding: 8px; border-radius: 5px; border: 1px solid #ccc;">
        </form>
        {% if suma_planu > 0 %}
        <div class="summary-box">
            <h3 style="margin-top: 0;">{{ t.podsumowanie_dnia }}</h3>
            <p style="margin-bottom: 5px;"><strong>{{ t.realizacja_podstawowa }}</strong> {{ procent_podstawowy }}% ({{ suma_wykonana_podstawowa }} / {{ suma_planu }} szt.)</p>
            <div class="progress-container" style="margin-bottom: 12px;"><div class="progress-bar bg-green" style="width: {{ procent_podstawowy }}%;">{{ procent_podstawowy }}%</div></div>
            <p style="margin-bottom: 5px;"><strong>{{ t.realizacja_z_nadwyzka }}</strong> {{ procent_calkowity }}% ({{ suma_wykonana_calkowita }} / {{ suma_planu }} szt.)</p>
            <div class="progress-container" style="margin-bottom: 12px;"><div class="progress-bar {% if procent_calkowity >= 100 %}bg-blue{% else %}bg-orange{% endif %}" style="width: {{ [procent_calkowity, 100]|min }}%;">{{ procent_calkowity }}%</div></div>
            <p style="margin-bottom: 0;"><strong>{{ t.do_zrobienia }}</strong> {{ suma_planu }} szt. | <strong>{{ t.wykonano }}</strong> {{ suma_wykonana_calkowita }} szt. | <strong>{{ t.pozostalo }}</strong> {{ [suma_planu - suma_wykonana_podstawowa, 0]|max }} szt.</p>
        </div>
        <h3>{{ t.postep_art }}</h3>
        {% for p in postep_lista %}
        <div class="prog-card">
            <div style="display: flex; justify-content: space-between; font-weight: bold; flex-wrap: wrap;">
                <span>{{ p.kod }} - {{ p.nazwa }} ({{ p.odbiorca }})</span>
                <span>{{ p.wykonano }} / {{ p.plan }} szt. ({% if p.wykonano > p.plan %}<span style="color: #0059b3;">+{{ p.wykonano - p.plan }} {{ t.nadwyzka }}</span>{% else %}{{ t.pozostalo }}: {{ p.pozostalo }} szt.{% endif %})</span>
            </div>
            <div class="progress-container"><div class="progress-bar {% if p.procent >= 100 %}bg-green{% elif p.procent > 50 %}bg-blue{% else %}bg-orange{% endif %}" style="width: {{ [p.procent, 100]|min }}%;">{{ p.procent }}%</div></div>
        </div>
        {% endfor %}
        {% else %}<div class="summary-box">{{ t.brak_planu_dzis }}</div>{% endif %}

    {% elif aktywna_karta == 'wydajnosc' %}
        <h2>⚡ {{ t.raport_wyd_tytul }} - {{ wybrana_data }}</h2>
        <form method="GET" action="/" style="margin-bottom: 20px; display: flex; gap: 10px; align-items: center;">
            <input type="hidden" name="tab" value="wydajnosc">
            <label style="font-weight: bold;">{{ t.wybierz_dzien_prog }}</label>
            <input type="date" name="data" value="{{ wybrana_data }}" onchange="this.form.submit()" style="padding: 8px; border-radius: 5px; border: 1px solid #ccc;">
        </form>
        <p>{{ t.raport_wyd_opis }}</p>
        {% if wydajnosc_dane %}
        <table>
            <thead>
                <tr><th>{{ t.th_linia }}</th><th>{{ t.th_zmiana }}</th><th>{{ t.th_wyprodukowano }}</th><th>{{ t.th_czas_pracy }}</th><th>{{ t.th_wydajnosc }}</th></tr>
            </thead>
            <tbody>
                {% for w in wydajnosc_dane %}
                <tr>
                    <td><strong>{{ t['linia_' + w.linia] }}</strong></td><td>Zmiana {{ w.zmiana }}</td>
                    <td>{{ w.sztuki }} szt.</td><td>{{ w.godziny }} h</td>
                    <td style="font-size: 16px; color: #0059b3;"><strong>{{ w.szt_na_h }} szt./h</strong></td>
                </tr>
                {% endfor %}
            </tbody>
        </table>
        <div class="summary-box" style="margin-top: 20px;">
            <strong>{{ t.laczna_suma_wypr }}</strong> {{ wyd_suma_szt }} szt. |
            <strong>{{ t.laczny_czas }}</strong> {{ wyd_suma_h }} h |
            <strong>{{ t.srednia_wyd }}</strong> {{ wyd_srednia }} szt./h
        </div>
        {% else %}<div class="summary-box">{{ t.brak_czasow }}</div>{% endif %}

    {% elif aktywna_karta == 'raporty' %}
        <h2>📥 {{ t.raporty_tab }}</h2>
        <p style="color: #475569; margin-bottom: 18px;">Pobierz gotowy raport Excel z historii produkcji dla wybranej daty (ze wszystkich linii 1–4) oraz podglądaj zarejestrowane wpisy.</p>
        <form method="GET" action="/" style="margin-bottom: 20px; display: flex; gap: 10px; align-items: center; flex-wrap: wrap;">
            <input type="hidden" name="tab" value="raporty">
            <label style="font-weight: bold;">{{ t.data_raportu_hist }}</label>
            <input type="date" name="data" value="{{ wybrana_data }}" onchange="this.form.submit()" style="padding: 8px; border-radius: 5px; border: 1px solid #ccc;">
            <a href="/raport/{{ wybrana_data }}" class="btn-excel" style="margin-top: 0;">📥 Pobierz Raport Excel (Historia produkcji {{ wybrana_data }})</a>
        </form>
        {% if wszystkie_wpisy_dnia %}
        <div style="overflow-x: auto;">
        <table>
            <thead>
                <tr><th>#</th><th>Linia</th><th>Zmiana</th><th>Kod</th><th>Nazwa</th><th>Ilość</th><th>Czas pracy</th><th>Przydatność / Partia</th><th>Operator</th></tr>
            </thead>
            <tbody>
                {% for w in wszystkie_wpisy_dnia %}
                <tr>
                    <td>{{ loop.index }}</td>
                    <td><strong>Linia {{ w.linia }}</strong></td>
                    <td>Zm. {{ w.zmiana }}</td>
                    <td><strong>{{ w.kod }}</strong></td>
                    <td>{{ w.nazwa }}</td>
                    <td><strong>{{ w.ilosc }} szt.</strong></td>
                    <td>{{ w.czas_start }} - {{ w.czas_koniec }}</td>
                    <td>{{ w.data_przyd }} | {{ w.partia_prod }}</td>
                    <td>{{ w.operator }}</td>
                </tr>
                {% endfor %}
            </tbody>
        </table>
        </div>
        {% else %}<div class="summary-box">Brak wpisów w historii produkcji dla daty {{ wybrana_data }}.</div>{% endif %}

    {% elif aktywna_karta == 'magazyn_opak' %}
        <h2>📦 Magazyn Opakowań i Etykiet — Zapotrzebowanie oraz Partie</h2>
        <p style="color: #475569; margin-bottom: 16px;">Zapotrzebowanie na opakowania wyliczone automatycznie z planu produkcyjnego na dzień <strong>{{ wybrana_data }}</strong>. Wpisane numery partii automatycznie podstawiają się operatorom przy produkcji oraz na ekranach linii.</p>
        <form method="GET" action="/" style="margin-bottom: 18px; display: flex; gap: 12px; align-items: center; flex-wrap: wrap;">
            <input type="hidden" name="tab" value="magazyn_opak">
            <label style="font-weight: bold;">Data planu produkcyjnego:</label>
            <input type="date" name="data" value="{{ wybrana_data }}" onchange="this.form.submit()" style="padding: 8px; border-radius: 5px; border: 1px solid #ccc;">
            <span style="background: #e0f2fe; color: #075985; padding: 8px 12px; border-radius: 6px; font-weight: bold; font-size: 13px;">ℹ️ Dla folii (OFOL) podawany jest tylko indeks i partia (bez ilości).</span>
        </form>
        <div style="overflow-x: auto;">
        <table>
            <thead>
                <tr><th>Typ</th><th>Indeks opakowania</th><th>Zapotrzebowanie ({{ wybrana_data }})</th><th>Powiązane artykuły</th><th>Aktualny numer partii (edycja)</th></tr>
            </thead>
            <tbody>
                {% for op in magazyn_opakowania %}
                <tr {% if op.ilosc_wymagana > 0 or op.wymaga_ofoli %}style="background: #f0f9ff;"{% endif %}>
                    <td><span class="badge-typ">{{ op.typ }}</span></td>
                    <td><strong>{{ op.indeks }}</strong></td>
                    <td>
                        {% if op.wymaga_ofoli and op.ilosc_wymagana == 0 %}<span style="color: #0369a1; font-weight: bold;">W planie (tylko partia folii)</span>
                        {% elif op.ilosc_wymagana > 0 %}<strong style="color: #0f172a; font-size: 15px;">{{ op.ilosc_wymagana }} szt.</strong>
                        {% else %}<span style="color: #94a3b8;">0 szt. (poza planem)</span>{% endif %}
                    </td>
                    <td style="font-size: 12px; color: #475569;">{{ op.artykuly | join(', ') if op.artykuly else '-' }}</td>
                    <td>
                        <form method="POST" action="/zapisz_partie_opakowania" style="display: flex; gap: 6px; align-items: center;">
                            <input type="hidden" name="data_powrotu" value="{{ wybrana_data }}">
                            <input type="hidden" name="indeks" value="{{ op.indeks }}">
                            <input type="hidden" name="typ" value="{{ op.typ }}">
                            <input type="text" name="numer_partii" value="{{ op.aktualna_partia }}" placeholder="Wpisz nr partii..." style="padding: 6px 10px; border: 1px solid #94a3b8; border-radius: 5px; font-weight: bold; width: 170px;">
                            <button type="submit" style="background: #0284c7; color: white; border: none; padding: 6px 12px; border-radius: 5px; font-weight: bold; cursor: pointer;">💾 Zapisz</button>
                        </form>
                    </td>
                </tr>
                {% endfor %}
            </tbody>
        </table>
        </div>

    {% elif aktywna_karta == 'magazyn_luz' %}
        <h2>🥫 Magazyn Luzów — Stany Magazynowe, Partie i Przyjęcia</h2>
        <form method="GET" action="/" style="margin-bottom: 18px; display: flex; gap: 12px; align-items: center; flex-wrap: wrap;">
            <input type="hidden" name="tab" value="magazyn_luz">
            <label style="font-weight: bold;">Data porównania z planem:</label>
            <input type="date" name="data" value="{{ wybrana_data }}" onchange="this.form.submit()" style="padding: 8px; border-radius: 5px; border: 1px solid #ccc;">
        </form>
        <div style="background: #fffbeb; border: 1px solid #fcd34d; padding: 16px; border-radius: 8px; margin-bottom: 22px;">
            <h3 style="margin-top: 0; color: #92400e;">➕ Przyjęcie / korekta stanu luzu na magazynie</h3>
            <form method="POST" action="/zapisz_stan_luzu" style="display: grid; grid-template-columns: repeat(auto-fit, minmax(180px, 1fr)); gap: 12px; align-items: end;">
                <input type="hidden" name="data_powrotu" value="{{ wybrana_data }}">
                <div class="form-group">
                    <label>Indeks luzu (wybierz lub wpisz):</label>
                    <input type="text" name="indeks_luzu" list="lista_indeksow_luzu" placeholder="np. LWRA-0400-0038" required>
                    <datalist id="lista_indeksow_luzu">
                        {% for lz in magazyn_luzy %}<option value="{{ lz.indeks_luzu }}">{{ lz.nazwa_luzu }}</option>{% endfor %}
                    </datalist>
                </div>
                <div class="form-group"><label>Nazwa luzu (opcjonalnie):</label><input type="text" name="nazwa_luzu" placeholder="Nazwa wyrobu luzem"></div>
                <div class="form-group"><label>Ilość (szt. — może być ujemna dla rozchodu):</label><input type="number" name="ilosc" placeholder="np. 1200" required></div>
                <div class="form-group"><label>Data przyjęcia / produkcji:</label><input type="date" name="data_przyjecia" value="{{ wybrana_data }}" required></div>
                <div class="form-group"><label>Numer partii luzu:</label><input type="text" name="partia" placeholder="np. L26340"></div>
                <div class="form-group"><label>Uwagi / lokalizacja:</label><input type="text" name="uwagi" placeholder="np. Chłodnia 2 / Paleta 4"></div>
                <button type="submit" class="btn-submit" style="margin-top: 0; padding: 10px 18px; background: #b45309;">💾 Zapisz stan luzu</button>
            </form>
        </div>

        <h3>📊 Bilans luzów (Stan magazynowy vs Plan dnia {{ wybrana_data }})</h3>
        <div style="overflow-x: auto; margin-bottom: 25px;">
        <table>
            <thead>
                <tr><th>Indeks luzu</th><th>Nazwa luzu</th><th>Odbiorca</th><th>Powiązane artykuły</th><th>Plan dnia ({{ wybrana_data }})</th><th>Aktualny stan na magazynie</th><th>Różnica (Stan - Plan)</th><th>Dostępne partie</th></tr>
            </thead>
            <tbody>
                {% for lz in magazyn_luzy %}
                {% set roznica = lz.stan_magazyn - lz.plan_szt %}
                <tr>
                    <td><strong>{{ lz.indeks_luzu }}</strong></td><td>{{ lz.nazwa_luzu or '-' }}</td><td><strong>{{ lz.odbiorca or '-' }}</strong></td>
                    <td style="font-size: 12px; color: #475569;">{{ lz.artykuly | join(', ') if lz.artykuly else '-' }}</td>
                    <td><strong>{{ lz.plan_szt }} szt.</strong></td>
                    <td><strong style="font-size: 15px; color: #0f172a;">{{ lz.stan_magazyn }} szt.</strong></td>
                    <td>
                        {% if lz.plan_szt == 0 %}<span style="color: #64748b;">Brak w planie</span>
                        {% elif roznica >= 0 %}<span class="badge-ok">+{{ roznica }} szt. (OK)</span>
                        {% else %}<span style="background: #fee2e2; color: #991b1b; padding: 3px 7px; border-radius: 4px; font-weight: bold;">{{ roznica }} szt. (BRAK)</span>{% endif %}
                    </td>
                    <td style="font-size: 12px;">{{ lz.partie | join(', ') if lz.partie else '-' }}</td>
                </tr>
                {% endfor %}
            </tbody>
        </table>
        </div>

        <h3>📋 Szczegółowy rejestr partii i przyjęć na magazynie luzów</h3>
        <div style="overflow-x: auto;">
        <table>
            <thead>
                <tr><th>Data</th><th>Indeks luzu</th><th>Nazwa luzu</th><th>Odbiorca</th><th>Ilość (szt.)</th><th>Partia</th><th>Uwagi</th><th>Dodał</th><th>Akcja</th></tr>
            </thead>
            <tbody>
                {% for st in magazyn_luzy_stany %}
                <tr>
                    <td>{{ st.data_przyjecia }}</td><td><strong>{{ st.indeks_luzu }}</strong></td><td>{{ st.nazwa_luzu or '-' }}</td><td><strong>{{ st.odbiorca or '-' }}</strong></td>
                    <td><strong>{{ st.ilosc }} szt.</strong></td><td>{{ st.partia or '-' }}</td><td>{{ st.uwagi or '-' }}</td><td>{{ st.updated_by }}</td>
                    <td><a href="/usun_stan_luzu/{{ st.id }}?data={{ wybrana_data }}" class="action-del" onclick="return confirm('Usunąć ten wpis ze stanu luzów?')">{{ t.usun }}</a></td>
                </tr>
                {% else %}<tr><td colspan="9" style="color: #64748b;">Brak zarejestrowanych partii luzów.</td></tr>{% endfor %}
            </tbody>
        </table>
        </div>

    {% elif aktywna_karta == 'plan' %}
        <h2>📅 {{ t.wklej_plan }}</h2>
        <p>{{ t.instrukcja_plan }}</p>
        <form method="POST" action="/zapisz_plan">
            <div style="margin-bottom: 15px;">
                <label style="font-weight: bold;">{{ t.wybierz_dzien_plan }}</label>
                <input type="date" name="data_planu" value="{{ wybrana_data }}" onchange="window.location.href='/?tab=plan&data=' + this.value" required style="padding: 8px; border-radius: 5px; border: 1px solid #ccc;">
            </div>
            <textarea name="dane_planu" rows="7" style="width: 100%; font-family: monospace; padding: 10px; box-sizing: border-box;" placeholder="5167&#9;2000&#10;5168&#9;1500" required></textarea>
            <button type="submit" class="btn-submit" style="width: auto; padding: 10px 25px;">💾 {{ t.zapisz_plan_btn }}</button>
        </form>
        {% if plan_dzis %}
        <h3 style="margin-top: 25px;">{{ t.podglad_planu }} ({{ wybrana_data }})</h3>
        <table>
            <thead><tr><th>{{ t.kol_kod }}</th><th>{{ t.kol_nazwa }}</th><th>{{ t.kol_odbiorca }}</th><th>Plan (szt.)</th></tr></thead>
            <tbody>
                {% for k, ilosc in plan_dzis.items() %}
                <tr>
                    <td><strong>{{ k }}</strong></td><td>{{ produkty[k].nazwa if k in produkty else 'Nieznany' }}</td>
                    <td>{{ produkty[k].odbiorca if k in produkty else '-' }}</td><td><strong>{{ ilosc }} szt.</strong></td>
                </tr>
                {% endfor %}
            </tbody>
        </table>
        {% else %}<p style="color: #666; margin-top: 20px;">{{ t.brak_planow }}</p>{% endif %}

    {% elif aktywna_karta == 'db_art' %}
        <h2>🗃️ {{ t.zarzadzanie_art }} ({{ kody_lista|length }} artykułów)</h2>
        <div style="background: #f0f9ff; border: 1px solid #bae6fd; padding: 14px; border-radius: 8px; margin-bottom: 18px; display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 10px;">
            <div>
                <strong>📥 Synchronizacja z plikiem Excel (<code>zestawienie do planu.xlsx</code>):</strong>
                <div style="font-size: 13px; color: #334155;">Wczytuje/aktualizuje wszystkie indeksy, luz (L), wyrób gotowy (W), opakowania (OETY, OKUB, OBAN/OKAN, OFOL) oraz maksymalne MHD.</div>
            </div>
            <form method="POST" action="/importuj_excel"><button type="submit" class="btn-excel" style="margin-top: 0;">🔄 Importuj / aktualizuj z zestawienie do planu.xlsx</button></form>
        </div>

        <form method="POST" action="/dodaj_artykul" class="form-grid">
            <div class="form-group"><label>{{ t.kol_kod }} (EAN / indeks):</label><input type="text" name="kod" placeholder="{{ t.ph_kod }}" required></div>
            <div class="form-group"><label>{{ t.kol_nazwa }}:</label><input type="text" name="nazwa" placeholder="{{ t.ph_nazwa }}" required></div>
            <div class="form-group"><label>{{ t.kol_odbiorca }}:</label><input type="text" name="odbiorca" placeholder="{{ t.ph_odbiorca }}" required></div>
            <div class="form-group"><label>Indeks luzu (L):</label><input type="text" name="indeks_luzu" placeholder="np. LWRA-0400-0038"></div>
            <div class="form-group"><label>Indeks wyrobu gotowego (W):</label><input type="text" name="indeks_wg" placeholder="np. WWRA-0400-0038"></div>
            <div class="form-group"><label>Nazwa wyrobu gotowego (W):</label><input type="text" name="nazwa_wg" placeholder="Nazwa W"></div>
            <div class="form-group"><label>Etykieta 1 (OETY):</label><input type="text" name="oety_1" placeholder="OETY-..."></div>
            <div class="form-group"><label>Etykieta 2 (OETY):</label><input type="text" name="oety_2" placeholder="OETY-..."></div>
            <div class="form-group"><label>Kubek (OKUB):</label><input type="text" name="okub" placeholder="OKUB-..."></div>
            <div class="form-group"><label>Banderola / Karton (OBAN/OKAN):</label><input type="text" name="oban_okan" placeholder="OBAN-... / OKAN-..."></div>
            <div class="form-group"><label>Folia 1 (OFOL):</label><input type="text" name="ofol_1" placeholder="OFOL-..."></div>
            <div class="form-group"><label>Folia 2 (OFOL):</label><input type="text" name="ofol_2" placeholder="OFOL-..."></div>
            <div class="form-group"><label>Maksymalne MHD (dni):</label><input type="number" name="mhd_max" min="0" value="0"></div>
            <button type="submit" class="btn-submit">➕ {{ t.dodaj_art_btn }}</button>
        </form>

        <h3>{{ t.istniejace_art }}</h3>
        <div style="overflow-x: auto;">
        <table>
            <thead>
                <tr><th>{{ t.kol_kod }}</th><th>{{ t.kol_nazwa }}</th><th>{{ t.kol_odbiorca }}</th><th>Indeks Luzu / W</th><th>Opakowania (OETY / OKUB / OBAN / OFOL)</th><th>MHD</th><th>{{ t.kol_akcja }}</th></tr>
            </thead>
            <tbody>
                {% for k in kody_lista %}
                {% set p = produkty[k] %}
                <tr>
                    <td><strong>{{ k }}</strong></td><td>{{ p.nazwa }}</td><td>{{ p.odbiorca }}</td>
                    <td style="font-size: 12px;">{% if p.indeks_luzu %}<div>L: <strong>{{ p.indeks_luzu }}</strong></div>{% endif %}{% if p.indeks_wg %}<div>W: <strong>{{ p.indeks_wg }}</strong></div>{% endif %}</td>
                    <td style="font-size: 12px;">
                        {% if p.oety_1 or p.oety_2 %}<div>OETY: {{ p.oety_1 }} {{ p.oety_2 }}</div>{% endif %}
                        {% if p.okub %}<div>OKUB: {{ p.okub }}</div>{% endif %}
                        {% if p.oban_okan %}<div>OBAN/OKAN: {{ p.oban_okan }}</div>{% endif %}
                        {% if p.ofol_1 or p.ofol_2 %}<div>OFOL: {{ p.ofol_1 }} {{ p.ofol_2 }}</div>{% endif %}
                    </td>
                    <td><strong>{% if p.mhd_max > 0 %}+{{ p.mhd_max }} d.{% else %}-{% endif %}</strong></td>
                    <td><a href="/usun_artykul/{{ k }}" class="action-del" onclick="return confirm('Na pewno usunąć ten artykuł?')">{{ t.usun }}</a></td>
                </tr>
                {% endfor %}
            </tbody>
        </table>
        </div>

    {% elif aktywna_karta == 'admin' and user.rola == 'admin' %}
        <h2>🔐 {{ t.zarzadzanie_uzyt }}</h2>
        <div class="summary-box">
            <h3>{{ t.dodaj_nowego_uzyt }}</h3>
            <form method="POST" action="/dodaj_uzytkownika" style="display: grid; grid-template-columns: repeat(auto-fit, minmax(200px, 1fr)); gap: 15px;">
                <div class="form-group"><label>{{ t.login }}</label><input type="text" name="new_user" required></div>
                <div class="form-group"><label>{{ t.haslo }}</label><input type="text" name="new_pass" required></div>
                <div class="form-group"><label>{{ t.imie_nazwisko }}</label><input type="text" name="new_name" required></div>
                <div class="form-group">
                    <label>{{ t.rola }}</label>
                    <select name="new_role"><option value="operator">Operator</option><option value="admin">Administrator</option></select>
                </div>
                <div style="grid-column: 1 / -1;">
                    <label style="font-weight: bold; display: block; margin-bottom: 8px;">{{ t.uprawnienia_lbl }}</label>
                    <div style="background: #fff; padding: 10px; border-radius: 6px; border: 1px solid #cbd5e1; margin-bottom: 8px;">
                        <strong>Dostępne moduły:</strong><br>
                        <label style="margin-right: 18px;"><input type="checkbox" name="perms" value="mod_koncowki" checked> 📦 Końcówki Linii</label>
                        <label style="margin-right: 18px;"><input type="checkbox" name="perms" value="mod_produkcja"> ⚙️ Moduł Produkcyjny (Linie 1–6 / QR)</label>
                        <label><input type="checkbox" name="perms" value="mod_kompletacja"> 🛒 Moduł Kompletacji (Zlecenia / Stoły 1–3)</label>
                    </div>
                    <div style="background: #fff; padding: 10px; border-radius: 6px; border: 1px solid #cbd5e1;">
                        <strong>Zakładki w module Końcówki Linii:</strong><br>
                        <label style="margin-right: 15px;"><input type="checkbox" name="perms" value="1" checked> Linia 1</label>
                        <label style="margin-right: 15px;"><input type="checkbox" name="perms" value="2" checked> Linia 2</label>
                        <label style="margin-right: 15px;"><input type="checkbox" name="perms" value="3" checked> Linia 3</label>
                        <label style="margin-right: 15px;"><input type="checkbox" name="perms" value="4" checked> Linia 4</label>
                        <label style="margin-right: 15px;"><input type="checkbox" name="perms" value="plan"> Plan</label>
                        <label style="margin-right: 15px;"><input type="checkbox" name="perms" value="progress" checked> Postęp</label>
                        <label style="margin-right: 15px;"><input type="checkbox" name="perms" value="wydajnosc" checked> Wydajność</label>
                        <label style="margin-right: 15px;"><input type="checkbox" name="perms" value="raporty" checked> Raporty</label>
                        <label style="margin-right: 15px;"><input type="checkbox" name="perms" value="magazyn_opak"> Magazyn Opakowań</label>
                        <label style="margin-right: 15px;"><input type="checkbox" name="perms" value="magazyn_luz"> Magazyn Luzów</label>
                        <label><input type="checkbox" name="perms" value="db_art"> Baza Artykułów</label>
                    </div>
                </div>
                <button type="submit" class="btn-submit">💾 {{ t.zapisz_uzyt_btn }}</button>
            </form>
        </div>

        <h3>{{ t.zarejestrowani_uzyt }}</h3>
        <table>
            <thead><tr><th>{{ t.login }}</th><th>{{ t.imie_nazwisko }}</th><th>{{ t.rola }}</th><th>Uprawnienia</th><th>{{ t.kol_akcja }}</th></tr></thead>
            <tbody>
                {% for u_login, u_data in uzytkownicy.items() %}
                <tr>
                    <td><strong>{{ u_login }}</strong></td><td>{{ u_data.pelna_nazwa }}</td><td>{{ u_data.rola }}</td><td>{{ u_data.dostep | join(', ') }}</td>
                    <td>{% if u_login != 'admin' %}<a href="/usun_uzytkownika/{{ u_login }}" class="action-del" onclick="return confirm('Usunąć użytkownika?')">{{ t.usun }}</a>{% else %}{{ t.systemowy }}{% endif %}</td>
                </tr>
                {% endfor %}
            </tbody>
        </table>
    {% endif %}
    {% endif %}
</div>
</body>
</html>
"""

# --- SZABLON HTML: MODUŁ PRODUKCYJNY (LINIE 1-6 / PRACOWNICY / QR) ---

PRODUKCJA_HTML = """
<!DOCTYPE html>
<html lang="{{ lang }}">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>{{ t.mod_produkcja_nazwa }}</title>
    <script src="https://cdn.jsdelivr.net/npm/qrcodejs@1.0.0/qrcode.min.js"></script>
    <style>
        body { font-family: 'Segoe UI', Tahoma, sans-serif; background: #f1f5f9; margin: 0; padding: 14px; color: #1e293b; }
        .top-header { max-width: 1450px; margin: 0 auto 16px auto; background: #0f172a; color: white; padding: 14px 20px; border-radius: 12px; display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 12px; box-shadow: 0 4px 12px rgba(0,0,0,0.15); }
        .top-header h1 { margin: 0; font-size: 20px; display: flex; align-items: center; gap: 10px; }
        .nav-actions { display: flex; gap: 8px; align-items: center; flex-wrap: wrap; }
        .nav-btn { padding: 8px 13px; border-radius: 7px; text-decoration: none; font-weight: bold; font-size: 13px; border: none; cursor: pointer; display: inline-flex; align-items: center; gap: 6px; }
        .btn-blue { background: #2563eb; color: white; }
        .btn-teal { background: #0d9488; color: white; }
        .btn-amber { background: #d97706; color: white; }
        .btn-slate { background: #334155; color: white; }
        .btn-red { background: #dc2626; color: white; }
        .lang-pill { padding: 4px 8px; border-radius: 5px; font-size: 12px; font-weight: bold; text-decoration: none; background: #1e293b; color: #cbd5e1; border: 1px solid #475569; }
        .lang-pill.active { background: #38bdf8; color: #0f172a; border-color: #38bdf8; }
        .shift-bar { max-width: 1450px; margin: 0 auto 14px auto; background: #fff; border: 1px solid #cbd5e1; border-radius: 10px; padding: 10px 18px; display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 10px; }
        .shift-pill { padding: 7px 14px; border-radius: 7px; border: 2px solid #cbd5e1; background: #f8fafc; font-weight: bold; cursor: pointer; font-size: 13px; }
        .shift-pill.active { background: #1d4ed8; color: white; border-color: #1d4ed8; }
        .lines-grid { max-width: 1450px; margin: 0 auto; display: grid; grid-template-columns: repeat(auto-fit, minmax(430px, 1fr)); gap: 16px; }
        .line-card { background: white; border-radius: 12px; border: 2px solid #cbd5e1; padding: 16px; box-shadow: 0 3px 10px rgba(0,0,0,0.05); display: flex; flex-direction: column; gap: 12px; }
        .line-card.status-RUNNING { border-color: #16a34a; }
        .line-card.status-STOPPED { border-color: #dc2626; background: #fffafa; }
        .line-header { display: flex; justify-content: space-between; align-items: center; border-bottom: 2px solid #e2e8f0; padding-bottom: 8px; }
        .line-title { font-size: 20px; font-weight: 800; color: #0f172a; }
        .status-badge { padding: 5px 12px; border-radius: 999px; font-size: 12px; font-weight: 800; letter-spacing: 0.5px; }
        .badge-RUNNING { background: #dcfce7; color: #15803d; }
        .badge-STOPPED { background: #fee2e2; color: #b91c1c; }
        .badge-IDLE { background: #e2e8f0; color: #475569; }
        .timers-row { display: grid; grid-template-columns: 1fr 1fr; gap: 8px; }
        .timer-box { background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 8px; padding: 8px 10px; }
        .timer-lbl { font-size: 11px; font-weight: 700; color: #64748b; text-transform: uppercase; }
        .timer-val { font-size: 18px; font-weight: 800; font-family: monospace; color: #0f172a; margin-top: 2px; }
        .plan-box { background: #f0f9ff; border: 1px solid #bae6fd; border-radius: 8px; padding: 10px; font-size: 13px; }
        .plan-box.warn-opak { background: #fef2f2; border-color: #fca5a5; }
        .controls-row { display: flex; gap: 8px; flex-wrap: wrap; }
        .ctrl-btn { flex: 1; padding: 10px; border: none; border-radius: 7px; font-weight: bold; font-size: 14px; cursor: pointer; color: white; }
        .ctrl-start { background: #16a34a; }
        .ctrl-stop { background: #dc2626; }
        .ctrl-end { background: #475569; }
        .reason-box { display: flex; gap: 6px; flex-wrap: wrap; }
        .reason-box select, .reason-box input { flex: 1; padding: 7px 9px; border: 1px solid #cbd5e1; border-radius: 6px; font-size: 13px; }
        .emp-section { background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 8px; padding: 10px; }
        .scan-row { display: flex; gap: 6px; margin-top: 6px; }
        .scan-row input { flex: 1; padding: 8px 10px; border: 1px solid #94a3b8; border-radius: 6px; font-size: 13px; }
        .scan-row button { background: #0284c7; color: white; border: none; padding: 8px 12px; border-radius: 6px; font-weight: bold; cursor: pointer; }
        .emp-chip { display: flex; justify-content: space-between; align-items: center; background: white; border: 1px solid #cbd5e1; padding: 6px 10px; border-radius: 6px; margin-top: 6px; font-size: 13px; }
        .emp-out-btn { background: #ef4444; color: white; border: none; padding: 3px 8px; border-radius: 4px; font-size: 11px; font-weight: bold; cursor: pointer; }
        .modal-backdrop { display: none; position: fixed; inset: 0; background: rgba(15,23,42,0.65); z-index: 999; justify-content: center; align-items: center; padding: 16px; }
        .modal-card { background: white; border-radius: 12px; max-width: 950px; width: 100%; max-height: 88vh; overflow-y: auto; padding: 22px; box-shadow: 0 15px 40px rgba(0,0,0,0.35); }
        .qr-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(170px, 1fr)); gap: 14px; margin-top: 14px; }
        .qr-item { border: 1px solid #cbd5e1; border-radius: 8px; padding: 10px; text-align: center; background: #f8fafc; }
        @media print { .no-print { display: none !important; } }
    </style>
</head>
<body>
    <div class="top-header no-print">
        <h1>⚙️ {{ t.mod_produkcja_nazwa }}</h1>
        <div class="nav-actions">
            <a href="/set_lang/pl" class="lang-pill {% if lang=='pl' %}active{% endif %}">PL</a>
            <a href="/set_lang/en" class="lang-pill {% if lang=='en' %}active{% endif %}">EN</a>
            <a href="/set_lang/uk" class="lang-pill {% if lang=='uk' %}active{% endif %}">UK</a>
            <a href="/set_lang/es" class="lang-pill {% if lang=='es' %}active{% endif %}">ES</a>
            <button type="button" class="nav-btn btn-amber" onclick="openQrModal()">🪪 Kody QR Pracowników</button>
            <button type="button" class="nav-btn btn-red" onclick="endWholeShift()">🏁 Zakończ całą zmianę</button>
            {% if ma_dostep_koncowki %}<a href="/?tab=1" class="nav-btn btn-teal">📦 Końcówki Linii</a>{% endif %}
            {% if ma_dostep_kompletacja %}<a href="/kompletacja" class="nav-btn btn-blue">🛒 Kompletacja</a>{% endif %}
            <a href="/logout" class="nav-btn btn-slate">{{ t.wyloguj }}</a>
        </div>
    </div>

    <div class="shift-bar no-print">
        <div>
            👤 Operator: <strong>{{ user.pelna_nazwa }}</strong> |
            📅 Data: <input type="date" id="monitorDate" value="{{ today_iso }}" onchange="fetchSnapshot()" style="padding:5px 8px; border-radius:5px; border:1px solid #cbd5e1;">
        </div>
        <div style="display:flex; gap:8px; align-items:center;">
            <strong>Zmiana:</strong>
            <button type="button" id="shiftBtn1" class="shift-pill {% if active_shift != '2' %}active{% endif %}" onclick="setActiveShift('1')">Zmiana 1</button>
            <button type="button" id="shiftBtn2" class="shift-pill {% if active_shift == '2' %}active{% endif %}" onclick="setActiveShift('2')">Zmiana 2</button>
        </div>
    </div>

    <div class="lines-grid" id="linesGrid"></div>

    <datalist id="qrEmployeesList">
        {% for emp in pracownicy_qr %}
        <option value="{{ emp.emp_id }}">{{ emp.emp_id }} - {{ emp.imie_nazwisko }}</option>
        {% endfor %}
    </datalist>

    <div class="modal-backdrop" id="qrModal">
        <div class="modal-card">
            <div style="display:flex; justify-content:space-between; align-items:center;" class="no-print">
                <h2 style="margin:0;">🪪 Kody QR Pracowników ({{ pracownicy_qr|length }})</h2>
                <div style="display:flex; gap:8px;">
                    <button type="button" class="nav-btn btn-blue" onclick="window.print()">🖨️ Drukuj kody QR</button>
                    <button type="button" class="nav-btn btn-slate" onclick="document.getElementById('qrModal').style.display='none'">✖ Zamknij</button>
                </div>
            </div>
            <div class="qr-grid" id="qrGridContainer"></div>
        </div>
    </div>

    <script>
        const T_DICT = {{ t | tojson }};
        const QR_EMPLOYEES = {{ pracownicy_qr | tojson }};
        let activeShift = "{{ active_shift or '1' }}";
        let latestSnapshot = null;

        function fmtSec(sec) {
            sec = Math.max(0, Math.floor(sec || 0));
            const h = String(Math.floor(sec / 3600)).padStart(2, '0');
            const m = String(Math.floor((sec % 3600) / 60)).padStart(2, '0');
            const s = String(sec % 60).padStart(2, '0');
            return `${h}:${m}:${s}`;
        }

        function setActiveShift(sh) {
            activeShift = sh;
            document.getElementById('shiftBtn1').classList.toggle('active', sh === '1');
            document.getElementById('shiftBtn2').classList.toggle('active', sh === '2');
            fetchSnapshot();
        }

        async function fetchSnapshot() {
            const d = document.getElementById('monitorDate').value;
            const res = await fetch(`/api/monitor/state?date=${encodeURIComponent(d)}&shift=${encodeURIComponent(activeShift)}`);
            if (!res.ok) return;
            latestSnapshot = await res.json();
            renderLines(latestSnapshot);
        }

        async function lineAction(lineId, action) {
            let reason = '';
            if (action === 'STOP') {
                const sel = document.getElementById(`reason_sel_${lineId}`);
                const inp = document.getElementById(`reason_txt_${lineId}`);
                reason = (inp && inp.value.trim()) ? inp.value.trim() : (sel ? sel.value : '');
                if (!reason) {
                    alert(T_DICT.reason_lbl);
                    return;
                }
            }
            const res = await fetch('/api/monitor/line_action', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ lineId, action, reason, shift: activeShift })
            });
            const data = await res.json();
            if (!res.ok) {
                alert(data.error || 'Błąd operacji');
                return;
            }
            fetchSnapshot();
        }

        async function scanEmployee(lineId) {
            const inp = document.getElementById(`scan_inp_${lineId}`);
            const empId = (inp.value || '').trim().toUpperCase();
            if (!empId) return;
            const res = await fetch('/api/monitor/employee_scan', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ lineId, empId, shift: activeShift })
            });
            const data = await res.json();
            if (!res.ok) {
                alert(data.error || 'Nieznany pracownik');
                return;
            }
            inp.value = '';
            fetchSnapshot();
        }

        async function removeEmployeeSession(sessionId) {
            await fetch('/api/monitor/employee_remove', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ sessionId })
            });
            fetchSnapshot();
        }

        async function toggleCallPackaging(lineId, activeState) {
            await fetch('/api/monitor/line_plan', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ lineId, wezwanieOpakowanAktywne: activeState })
            });
            fetchSnapshot();
        }

        async function endWholeShift() {
            if (!confirm('Zakończyć pracę wszystkich linii i wymeldować wszystkich pracowników?')) return;
            await fetch('/api/monitor/end_shift', { method: 'POST' });
            fetchSnapshot();
        }

        function renderLines(snap) {
            const grid = document.getElementById('linesGrid');
            const focusedId = document.activeElement ? document.activeElement.id : '';
            const savedInputs = {};
            for (let i = 1; i <= 6; i++) {
                const sEl = document.getElementById(`scan_inp_${i}`);
                const rSel = document.getElementById(`reason_sel_${i}`);
                const rTxt = document.getElementById(`reason_txt_${i}`);
                savedInputs[i] = {
                    scan: sEl ? sEl.value : '',
                    sel: rSel ? rSel.value : '',
                    txt: rTxt ? rTxt.value : ''
                };
            }

            let html = '';
            for (let i = 1; i <= 6; i++) {
                const ln = snap.lines[String(i)];
                const stLabel = ln.status === 'RUNNING' ? T_DICT.st_running : (ln.status === 'STOPPED' ? T_DICT.st_stopped : T_DICT.st_idle);
                const currLbl = ln.status === 'STOPPED' ? T_DICT.t_curr_stop : T_DICT.t_curr_work;
                const ps = ln.planState || {};
                const akt = ps.aktualny;
                const callActive = !!ps.wezwanieOpakowanAktywne;

                html += `
                <div class="line-card status-${ln.status}">
                    <div class="line-header">
                        <span class="line-title">${T_DICT.linia_prefix} ${i}</span>
                        <span class="status-badge badge-${ln.status}">${stLabel}${ln.status === 'STOPPED' && ln.reason ? ' — ' + ln.reason : ''}</span>
                    </div>
                    <div class="timers-row">
                        <div class="timer-box"><div class="timer-lbl">${currLbl}</div><div class="timer-val">${fmtSec(ln.currentElapsedSec)}</div></div>
                        <div class="timer-box"><div class="timer-lbl">${T_DICT.t_emp_sum}</div><div class="timer-val">${fmtSec(ln.totalEmpSec)}</div></div>
                        <div class="timer-box"><div class="timer-lbl">${T_DICT.t_day_work}</div><div class="timer-val" style="color:#15803d;">${fmtSec(ln.dailyWorkSec)}</div></div>
                        <div class="timer-box"><div class="timer-lbl">${T_DICT.t_day_stop}</div><div class="timer-val" style="color:#b91c1c;">${fmtSec(ln.dailyStopSec)}</div></div>
                    </div>
                    <div class="plan-box ${callActive ? 'warn-opak' : ''}">
                        <div style="display:flex; justify-content:space-between; align-items:center; gap:6px; flex-wrap:wrap;">
                            <div><strong>Produkt:</strong> ${akt ? (akt.kod + ' — ' + akt.nazwa + ' (' + akt.wykonane_szt + '/' + akt.plan_szt + ' szt.)') : 'Brak przypisanego artykułu'}</div>
                            <button type="button" onclick="toggleCallPackaging(${i}, ${!callActive})" style="background:${callActive ? '#dc2626' : '#0284c7'}; color:white; border:none; padding:4px 9px; border-radius:5px; font-size:11px; font-weight:bold; cursor:pointer;">
                                ${callActive ? '🔔 Wezwano opakowania (Odwołaj)' : '📦 Wezwij opakowania'}
                            </button>
                        </div>
                    </div>
                    <div class="controls-row">
                        <button type="button" class="ctrl-btn ctrl-start" onclick="lineAction(${i}, 'START')">${T_DICT.btn_start}</button>
                        <button type="button" class="ctrl-btn ctrl-stop" onclick="lineAction(${i}, 'STOP')">${T_DICT.btn_stop}</button>
                        <button type="button" class="ctrl-btn ctrl-end" onclick="lineAction(${i}, 'END')">${T_DICT.btn_end}</button>
                    </div>
                    <div class="reason-box">
                        <select id="reason_sel_${i}">
                            <option value="">${T_DICT.reason_select_ph}</option>
                            <option value="${T_DICT.r_mech}">${T_DICT.r_mech}</option>
                            <option value="${T_DICT.r_mat}">${T_DICT.r_mat}</option>
                            <option value="${T_DICT.r_change}">${T_DICT.r_change}</option>
                            <option value="${T_DICT.r_break}">${T_DICT.r_break}</option>
                            <option value="${T_DICT.r_qual}">${T_DICT.r_qual}</option>
                            <option value="${T_DICT.r_other}">${T_DICT.r_other}</option>
                        </select>
                        <input type="text" id="reason_txt_${i}" placeholder="${T_DICT.reason_custom_ph}">
                    </div>
                    <div class="emp-section">
                        <div style="font-weight:bold; font-size:13px;">${T_DICT.scan_title} (${ln.activeEmployees.length})</div>
                        <div class="scan-row">
                            <input type="text" id="scan_inp_${i}" list="qrEmployeesList" placeholder="${T_DICT.scan_ph}" onkeydown="if(event.key==='Enter'){event.preventDefault(); scanEmployee(${i});}">
                            <button type="button" onclick="scanEmployee(${i})">➕ OK</button>
                        </div>
                        ${ln.activeEmployees.length === 0 ? `<div style="font-size:12px; color:#64748b; margin-top:6px;">${T_DICT.no_emp}</div>` : ln.activeEmployees.map(e => `
                            <div class="emp-chip">
                                <span><strong>${e.empId}</strong> — ${e.empName}</span>
                                <button type="button" class="emp-out-btn" onclick="removeEmployeeSession(${e.id})">${T_DICT.logout_emp}</button>
                            </div>
                        `).join('')}
                    </div>
                </div>`;
            }
            grid.innerHTML = html;

            for (let i = 1; i <= 6; i++) {
                if (savedInputs[i].scan) document.getElementById(`scan_inp_${i}`).value = savedInputs[i].scan;
                if (savedInputs[i].sel) document.getElementById(`reason_sel_${i}`).value = savedInputs[i].sel;
                if (savedInputs[i].txt) document.getElementById(`reason_txt_${i}`).value = savedInputs[i].txt;
            }
            if (focusedId && document.getElementById(focusedId)) {
                document.getElementById(focusedId).focus();
            }
        }

        function openQrModal() {
            const modal = document.getElementById('qrModal');
            const cont = document.getElementById('qrGridContainer');
            modal.style.display = 'flex';
            if (!cont.innerHTML.trim()) {
                QR_EMPLOYEES.forEach((emp, idx) => {
                    const card = document.createElement('div');
                    card.className = 'qr-item';
                    card.innerHTML = `<div id="qr_box_${idx}" style="display:flex; justify-content:center; margin-bottom:6px;"></div><strong>${emp.emp_id}</strong><div style="font-size:12px;">${emp.imie_nazwisko}</div>`;
                    cont.appendChild(card);
                    new QRCode(document.getElementById(`qr_box_${idx}`), { text: emp.emp_id, width: 110, height: 110 });
                });
            }
        }

        fetchSnapshot();
        setInterval(fetchSnapshot, 2000);
    </script>
</body>
</html>
"""

# --- SZABLON HTML: MODUŁ KOMPLETACJI (WARIANT A: WYBÓR STOŁU + PALETYZACJA + WIELE L + MHD/PARTIA NA KAŻDE L) ---

KOMPLETACJA_HTML = """
<!DOCTYPE html>
<html lang="{{ lang }}">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Moduł Kompletacji — Stoły 1–3 / Paletyzacja / Katalog W</title>
    <style>
        body { font-family: 'Segoe UI', Tahoma, sans-serif; background: #f3f4f8; margin: 0; padding: 16px; color: #1e293b; }
        .wrap { max-width: 1440px; margin: 0 auto; }
        .top-bar { background: #1e1b4b; color: white; padding: 14px 22px; border-radius: 12px; display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 12px; margin-bottom: 16px; box-shadow: 0 4px 14px rgba(30,27,75,0.2); }
        .top-bar h1 { margin: 0; font-size: 20px; display: flex; align-items: center; gap: 10px; }
        .top-actions { display: flex; gap: 8px; align-items: center; flex-wrap: wrap; }
        .btn-nav { padding: 7px 13px; border-radius: 7px; text-decoration: none; font-weight: bold; font-size: 13px; border: none; cursor: pointer; display: inline-flex; align-items: center; gap: 5px; }
        .btn-purple { background: #6d28d9; color: white; }
        .btn-purple:hover { background: #5b21b6; }
        .btn-teal { background: #0d9488; color: white; }
        .btn-slate { background: #334155; color: white; }
        .btn-red { background: #dc2626; color: white; }
        .btn-green { background: #16a34a; color: white; }
        .btn-outline-purple { background: white; color: #6d28d9; border: 2px solid #6d28d9; }
        .btn-outline-purple:hover { background: #f5f3ff; }
        .alert { padding: 12px 16px; border-radius: 8px; margin-bottom: 14px; font-weight: bold; font-size: 14px; }
        .alert-ok { background: #dcfce7; color: #166534; border: 1px solid #86efac; }
        .alert-err { background: #fee2e2; color: #991b1b; border: 1px solid #fca5a5; }
        .summary-strip { background: white; border-radius: 12px; padding: 14px 20px; border: 1px solid #e2e8f0; display: flex; align-items: center; gap: 20px; flex-wrap: wrap; margin-bottom: 16px; box-shadow: 0 2px 8px rgba(0,0,0,0.04); }
        .prog-track { flex: 1; min-width: 240px; height: 14px; background: #e2e8f0; border-radius: 999px; overflow: hidden; }
        .prog-fill { height: 100%; background: linear-gradient(90deg, #6d28d9, #10b981); transition: width 0.35s; }
        .main-tabs { display: flex; gap: 10px; flex-wrap: wrap; margin-bottom: 18px; }
        .mtab { padding: 11px 18px; border-radius: 10px; text-decoration: none; font-weight: bold; font-size: 14px; background: white; color: #334155; border: 1px solid #cbd5e1; box-shadow: 0 1px 3px rgba(0,0,0,0.04); }
        .mtab.active { background: #6d28d9; color: white; border-color: #6d28d9; }
        .card { background: white; border-radius: 12px; border: 1px solid #e2e8f0; padding: 20px; box-shadow: 0 3px 10px rgba(0,0,0,0.04); margin-bottom: 18px; }
        .card h2 { margin-top: 0; font-size: 18px; color: #1e1b4b; display: flex; align-items: center; gap: 8px; }
        .form-row { display: grid; grid-template-columns: repeat(auto-fit, minmax(190px, 1fr)); gap: 12px; align-items: end; }
        .fg { display: flex; flex-direction: column; }
        .fg label { font-size: 12px; font-weight: 700; color: #475569; margin-bottom: 5px; }
        .fg input, .fg select { padding: 9px 11px; border: 1px solid #cbd5e1; border-radius: 7px; font-size: 14px; background: #fff; }
        .fg input[readonly] { background: #f1f5f9; color: #334155; font-weight: bold; }
        table { width: 100%; border-collapse: collapse; font-size: 13px; margin-top: 12px; }
        th, td { border-bottom: 1px solid #e2e8f0; padding: 10px 12px; text-align: left; }
        th { background: #f8fafc; color: #334155; font-weight: 700; border-top: 1px solid #e2e8f0; }
        tr.selected-row { background: #ede9fe !important; }
        .editor-panel { background: #fafafe; border: 2px solid #c4b5fd; border-radius: 12px; padding: 20px; margin-top: 18px; }
        .editor-grid { display: grid; grid-template-columns: 1fr 1.15fr; gap: 18px; margin-top: 14px; }
        @media (max-width: 980px) { .editor-grid { grid-template-columns: 1fr; } }
        .sub-card { background: white; border: 1px solid #e2e8f0; border-radius: 10px; padding: 16px; }
        .sub-card h3 { margin-top: 0; font-size: 15px; color: #1e293b; border-bottom: 1px solid #f1f5f9; padding-bottom: 8px; }
        .pal-pills { display: flex; gap: 6px; }
        .pal-pill { flex: 1; text-align: center; padding: 8px; border: 1px solid #cbd5e1; border-radius: 7px; cursor: pointer; font-weight: bold; font-size: 13px; background: #f8fafc; }
        .pal-pill input { display: none; }
        .pal-pill.active { background: #6d28d9; color: white; border-color: #6d28d9; }
        .station-overlay { background: white; border: 2px dashed #6d28d9; border-radius: 14px; padding: 34px 20px; text-align: center; margin-bottom: 18px; }
        .station-cards { display: grid; grid-template-columns: repeat(auto-fit, minmax(210px, 1fr)); gap: 14px; max-width: 960px; margin: 18px auto 0 auto; }
        .st-pick-btn { background: #f5f3ff; border: 2px solid #8b5cf6; border-radius: 12px; padding: 18px 14px; cursor: pointer; font-weight: 800; font-size: 16px; color: #3b0764; transition: 0.15s; }
        .st-pick-btn:hover { background: #6d28d9; color: white; }
        .station-banner { background: #ede9fe; border: 1px solid #c4b5fd; border-radius: 10px; padding: 10px 16px; margin-bottom: 16px; display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 10px; }
        .tables-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(430px, 1fr)); gap: 16px; }
        .order-card { border: 1px solid #cbd5e1; border-radius: 10px; padding: 14px; background: #f8fafc; margin-bottom: 14px; }
        .order-card.done { background: #f0fdf4; border-color: #86efac; }
        .l-item-box { background: white; border: 1px solid #ddd6fe; border-left: 4px solid #6d28d9; border-radius: 8px; padding: 10px 12px; margin-top: 8px; }
        .badge { display: inline-block; padding: 3px 8px; border-radius: 6px; font-size: 11px; font-weight: 700; }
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
                <td><input type="text" name="l_indeks[]" list="dl_luzy_katalog" placeholder="np. LKAN-0400-0002" required style="width:155px; padding:6px 8px; border:1px solid #cbd5e1; border-radius:5px; font-weight:bold;"></td>
                <td><input type="text" name="l_nazwa[]" placeholder="Nazwa indeksu luzu" style="width:100%; min-width:150px; padding:6px 8px; border:1px solid #cbd5e1; border-radius:5px;"></td>
                <td><input type="number" name="l_ilosc_na_w[]" value="1" min="1" required style="width:75px; padding:6px 8px; border:1px solid #cbd5e1; border-radius:5px;"></td>
                <td><input type="text" name="l_jm[]" value="szt." style="width:55px; padding:6px 8px; border:1px solid #cbd5e1; border-radius:5px;"></td>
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
    <div class="top-bar">
        <h1>🛒 Moduł Kompletacji (Stoły 1–3 / Paletyzacja / Katalog W)</h1>
        <div class="top-actions">
            <span>👤 <strong>{{ user.pelna_nazwa }}</strong></span>
            {% if aktywny_stol %}
            <span style="background:#4c1d95; padding:5px 10px; border-radius:6px; font-size:13px;">
                🪑 Stanowisko: <strong>{{ 'Wszystkie stoły (Podgląd)' if aktywny_stol == 'ALL' else 'Stół ' + aktywny_stol }}</strong>
            </span>
            {% endif %}
            {% if ma_dostep_koncowki %}<a href="/?tab=1" class="btn-nav btn-teal">📦 Końcówki Linii</a>{% endif %}
            {% if ma_dostep_produkcja %}<a href="/produkcja" class="btn-nav btn-slate">⚙️ Linie 1–6</a>{% endif %}
            <a href="/logout" class="btn-nav btn-red">{{ t.wyloguj }}</a>
        </div>
    </div>

    {% if komunikat %}<div class="alert alert-ok">{{ komunikat }}</div>{% endif %}
    {% if blad %}<div class="alert alert-err">{{ blad }}</div>{% endif %}

    <div class="summary-strip">
        <form method="GET" action="/kompletacja" style="display:flex; align-items:center; gap:10px;">
            <input type="hidden" name="tab" value="{{ aktywna_karta }}">
            <label style="font-weight:bold; font-size:13px;">📅 Data zleceń / kompletacji:</label>
            <input type="date" name="data" value="{{ wybrana_data }}" onchange="this.form.submit()" style="padding:7px 10px; border:1px solid #cbd5e1; border-radius:7px; font-weight:bold;">
        </form>
        <div style="font-size:14px;">
            📊 Postęp kompletacji (<strong>{{ wybrana_data }}</strong>): <strong>{{ suma_spakowana }} / {{ suma_zamowiona }} szt.</strong>
        </div>
        <div class="prog-track">
            <div class="prog-fill" style="width: {{ [procent_kompletacji, 100]|min }}%;"></div>
        </div>
        <div style="font-weight:800; color:#4c1d95;">{{ procent_kompletacji }}%</div>
    </div>

    <div class="main-tabs">
        <a href="/kompletacja?tab=stoly&data={{ wybrana_data }}" class="mtab {% if aktywna_karta == 'stoly' %}active{% endif %}">🪑 Stoły kompletacyjne (1–3) i Historia ({{ historia_dnia|length }})</a>
        <a href="/kompletacja?tab=zlecenia&data={{ wybrana_data }}" class="mtab {% if aktywna_karta == 'zlecenia' %}active{% endif %}">📋 Zlecenia klientów i Przypisywanie ({{ zamowienia_dnia|length }})</a>
        <a href="/kompletacja?tab=katalog&data={{ wybrana_data }}" class="mtab {% if aktywna_karta == 'katalog' %}active{% endif %}">📚 Katalog wyrobów W ({{ katalog_w|length }})</a>
    </div>

    {% if aktywna_karta == 'stoly' %}
        {% if not aktywny_stol %}
        <div class="station-overlay">
            <h2 style="margin-top:0; color:#1e1b4b;">🪑 Wybierz swoje stanowisko kompletacyjne (Wariant A)</h2>
            <p style="color:#475569; max-width:650px; margin:0 auto;">Wybierz stół, przy którym dziś pracujesz. Na ekranie zobaczysz zlecenia przypisane do Twojego stołu oraz pola do wpisania <strong>daty MHD i partii dla każdego indeksu luzu (L)</strong>.</p>
            <form method="POST" action="/kompletacja/wybierz_stol" class="station-cards">
                <input type="hidden" name="data_powrotu" value="{{ wybrana_data }}">
                <button type="submit" name="stol_nr" value="1" class="st-pick-btn">🪑 Stół 1<div style="font-size:12px; font-weight:normal; margin-top:4px;">Stanowisko kompletacji nr 1</div></button>
                <button type="submit" name="stol_nr" value="2" class="st-pick-btn">🪑 Stół 2<div style="font-size:12px; font-weight:normal; margin-top:4px;">Stanowisko kompletacji nr 2</div></button>
                <button type="submit" name="stol_nr" value="3" class="st-pick-btn">🪑 Stół 3<div style="font-size:12px; font-weight:normal; margin-top:4px;">Stanowisko kompletacji nr 3</div></button>
                <button type="submit" name="stol_nr" value="ALL" class="st-pick-btn" style="background:#f8fafc; border-color:#64748b; color:#1e293b;">👁️ Podgląd wszystkich (1–3)<div style="font-size:12px; font-weight:normal; margin-top:4px;">Widok brygadzisty / lidera</div></button>
            </form>
        </div>
        {% else %}
        <div class="station-banner">
            <div>
                🪑 Aktywne stanowisko: <strong>{{ 'Wszystkie stoły (1–3)' if aktywny_stol == 'ALL' else 'Stół ' + aktywny_stol }}</strong> |
                👤 Operator: <strong>{{ user.pelna_nazwa }}</strong>
            </div>
            <form method="POST" action="/kompletacja/wybierz_stol" style="display:flex; gap:6px; align-items:center; flex-wrap:wrap;">
                <input type="hidden" name="data_powrotu" value="{{ wybrana_data }}">
                <span style="font-size:12px; font-weight:bold; color:#4c1d95;">Przełącz stół:</span>
                <button type="submit" name="stol_nr" value="1" class="btn-nav {% if aktywny_stol == '1' %}btn-purple{% else %}btn-outline-purple{% endif %}" style="padding:5px 10px;">Stół 1</button>
                <button type="submit" name="stol_nr" value="2" class="btn-nav {% if aktywny_stol == '2' %}btn-purple{% else %}btn-outline-purple{% endif %}" style="padding:5px 10px;">Stół 2</button>
                <button type="submit" name="stol_nr" value="3" class="btn-nav {% if aktywny_stol == '3' %}btn-purple{% else %}btn-outline-purple{% endif %}" style="padding:5px 10px;">Stół 3</button>
                <button type="submit" name="stol_nr" value="ALL" class="btn-nav {% if aktywny_stol == 'ALL' %}btn-purple{% else %}btn-outline-purple{% endif %}" style="padding:5px 10px;">Wszystkie (1–3)</button>
            </form>
        </div>

        <div class="tables-grid">
            {% set wyswietlane_stoly = ['1', '2', '3'] if aktywny_stol == 'ALL' else [aktywny_stol] %}
            {% for snr in wyswietlane_stoly %}
            {% set lista_z = zlecenia_na_stolach.get(snr, []) %}
            <div class="card">
                <h2>🪑 Stół {{ snr }} <span class="badge b-purple">{{ lista_z|length }} zleceń</span></h2>
                {% if not lista_z %}
                    <p style="color:#64748b; font-size:14px;">Brak zleceń przypisanych do Stołu {{ snr }} na dzień {{ wybrana_data }}.</p>
                {% else %}
                    {% for z in lista_z %}
                    {% set kw = katalog_w_map.get(z.indeks_w) %}
                    {% set luzy_w = luzy_dla_w_map.get(z.indeks_w, []) %}
                    {% set pozostalo_z = [z.ilosc_w - z.ilosc_spakowana, 0]|max %}
                    <div class="order-card {% if z.status == 'ZAKONCZONE' %}done{% endif %}">
                        <div style="display:flex; justify-content:space-between; align-items:flex-start; gap:8px; flex-wrap:wrap;">
                            <div>
                                <div style="font-size:15px; font-weight:800; color:#1e1b4b;">{{ z.indeks_w }} — {{ z.nazwa_w }}</div>
                                <div style="font-size:12px; color:#475569; margin-top:2px;">
                                    Zlecenie: <strong>{{ z.nr_zlecenia or '-' }}</strong> | Klient: <strong>{{ z.klient }}</strong> ({{ z.oddzial_klienta or '-' }})
                                </div>
                            </div>
                            <div style="text-align:right;">
                                <span class="badge {% if z.status == 'ZAKONCZONE' %}b-green{% else %}b-amber{% endif %}">{{ z.status }}</span>
                                <div style="font-size:13px; font-weight:bold; margin-top:3px;">Spakowano: {{ z.ilosc_spakowana }} / {{ z.ilosc_w }} {{ z.jm }}</div>
                            </div>
                        </div>

                        <div style="display:flex; gap:8px; flex-wrap:wrap; margin-top:8px; font-size:12px;">
                            <span class="badge b-slate">Min. MHD klienta: {{ z.data_minimalna or 'Brak' }}</span>
                            {% if kw %}
                                {% set maks_k = (kw.kartony_na_warstwie or 0) * (kw.ilosc_warstw or 0) %}
                                <span class="badge b-purple">Paleta: {{ kw.typ_palety or 'EUR' }} | {{ kw.kartony_na_warstwie }}×{{ kw.ilosc_warstw }} ({{ maks_k }} kart.)</span>
                                {% if kw.karton_okar %}<span class="badge b-slate">OKAR: {{ kw.karton_okar }}</span>{% endif %}
                                {% if kw.wieczko_okaw %}<span class="badge b-slate">OKAW: {{ kw.wieczko_okaw }}</span>{% endif %}
                                <span class="badge b-slate">Szt. w kartonie: {{ kw.ilosc_luzu_w_kartonie }}</span>
                            {% endif %}
                        </div>

                        {% if z.status != 'ZAKONCZONE' %}
                        <form method="POST" action="/kompletacja/zatwierdz_pakowanie" style="margin-top:12px; border-top:1px solid #cbd5e1; padding-top:10px;">
                            <input type="hidden" name="zamowienie_id" value="{{ z.id }}">
                            <input type="hidden" name="stol_nr" value="{{ snr }}">
                            <input type="hidden" name="data_powrotu" value="{{ wybrana_data }}">

                            <div class="form-row" style="margin-bottom:10px;">
                                <div class="fg">
                                    <label>Ilość pakowana teraz ({{ z.jm }} W):</label>
                                    <input type="number" name="ilosc_pakowana" value="{{ pozostalo_z if pozostalo_z > 0 else z.ilosc_w }}" min="1" required>
                                </div>
                                <div class="fg">
                                    <label>Zmiana:</label>
                                    <select name="zmiana">
                                        <option value="1" {% if zmiana != '2' %}selected{% endif %}>Zmiana 1</option>
                                        <option value="2" {% if zmiana == '2' %}selected{% endif %}>Zmiana 2</option>
                                    </select>
                                </div>
                                <div class="fg">
                                    <label>Paleta MIX / Nr nośnika:</label>
                                    <input type="text" name="paleta_mix" placeholder="np. MIX-01 lub zostaw puste">
                                </div>
                            </div>

                            <div style="font-size:12px; font-weight:800; color:#4c1d95; margin-bottom:4px;">
                                🔗 Skład luzu (L) — wpisz datę MHD i partię dla każdego spakowanego L ({{ luzy_w|length }} pozycji):
                            </div>

                            {% for lw in luzy_w %}
                            {% set dostepne_stany = stany_luzow_by_idx.get(lw.indeks_luzu, []) %}
                            <div class="l-item-box">
                                <input type="hidden" name="l_indeks[]" value="{{ lw.indeks_luzu }}">
                                <input type="hidden" name="l_nazwa[]" value="{{ lw.nazwa_luzu }}">
                                <input type="hidden" name="l_przelicznik[]" value="{{ lw.ilosc_na_w }}">
                                <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:6px; margin-bottom:6px;">
                                    <div style="font-size:13px;">
                                        <strong>{{ lw.indeks_luzu }}</strong> — {{ lw.nazwa_luzu or 'Indeks luzu' }}
                                        <span class="badge b-purple">Przelicznik: {{ lw.ilosc_na_w }} {{ lw.jm }} / 1 W</span>
                                    </div>
                                    {% if dostepne_stany %}
                                    <select onchange="ustawPodpowiedzLuzu(this, 'mhd_{{ z.id }}_{{ loop.index }}', 'partia_{{ z.id }}_{{ loop.index }}')" style="font-size:11px; padding:4px 6px; border-radius:5px; border:1px solid #cbd5e1; max-width:260px;">
                                        <option value="">-- Podpowiedź z magazynu luzów ({{ dostepne_stany|length }}) --</option>
                                        {% for st in dostepne_stany %}
                                        <option value="{{ st.id }}" data-mhd="{{ st.data_przyjecia }}" data-partia="{{ st.partia }}">Partia: {{ st.partia or '-' }} | Data: {{ st.data_przyjecia }} ({{ st.ilosc }} szt.)</option>
                                        {% endfor %}
                                    </select>
                                    {% endif %}
                                </div>
                                <div class="form-row">
                                    <div class="fg">
                                        <label>Spakowana data MHD (L):</label>
                                        <input type="date" id="mhd_{{ z.id }}_{{ loop.index }}" name="l_mhd[]" value="{{ z.data_minimalna }}" required>
                                    </div>
                                    <div class="fg">
                                        <label>Spakowany numer partii (L):</label>
                                        <input type="text" id="partia_{{ z.id }}_{{ loop.index }}" name="l_partia[]" placeholder="np. L26345" required>
                                    </div>
                                    <div class="fg">
                                        <label>Ilość tego L (opcjonalnie, auto z W×{{ lw.ilosc_na_w }}):</label>
                                        <input type="number" name="l_ilosc_reczna[]" min="1" placeholder="Auto: {{ (pozostalo_z if pozostalo_z > 0 else z.ilosc_w) * lw.ilosc_na_w }}">
                                    </div>
                                </div>
                            </div>
                            {% endfor %}

                            <div class="fg" style="margin-top:8px;">
                                <label>Uwagi operatora (opcjonalnie):</label>
                                <input type="text" name="uwagi" placeholder="np. Pełna paleta EUR, etykiety OK">
                            </div>

                            <button type="submit" class="btn-nav btn-green" style="width:100%; justify-content:center; padding:11px; margin-top:10px; font-size:14px;">
                                ✅ Zatwierdź spakowanie na Stole {{ snr }}
                            </button>
                        </form>
                        {% endif %}
                    </div>
                    {% endfor %}
                {% endif %}
            </div>
            {% endfor %}
        </div>
        {% endif %}

        <div class="card">
            <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px;">
                <h2 style="margin:0;">📜 Historia kompletacji ({{ wybrana_data }})</h2>
                <a href="/kompletacja/raport/{{ wybrana_data }}" class="btn-nav btn-green">📥 Pobierz Raport Excel Kompletacji ({{ wybrana_data }})</a>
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
                        <td><strong>Stół {{ h.stol_nr }}</strong></td>
                        <td><strong>{{ h.nr_zlecenia or '-' }}</strong><br><span style="font-size:11px; color:#64748b;">{{ h.klient }} {{ h.oddzial_klienta }}</span></td>
                        <td><strong>{{ h.indeks_w }}</strong><br><span style="font-size:11px;">{{ h.nazwa_w }}</span></td>
                        <td><strong>{{ h.ilosc_spakowana }} {{ h.jm }}</strong></td>
                        <td><strong>{{ h.indeks_luzu }}</strong><br><span style="font-size:11px;">{{ h.nazwa_luzu }}</span></td>
                        <td><strong>{{ h.ilosc_luzu_spakowana }} szt.</strong></td>
                        <td><strong>{{ h.data_przydatnosci_spakowana }}</strong></td>
                        <td><strong>{{ h.numer_partii }}</strong></td>
                        <td style="font-size:11px;">
                            Paleta: <strong>{{ h.typ_palety or '-' }}</strong>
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
            <p style="color:#64748b; margin-top:12px;">Brak zapisanych kompletacji dla daty {{ wybrana_data }}.</p>
            {% endif %}
        </div>

    {% elif aktywna_karta == 'zlecenia' %}
        <div class="card">
            <h2>➕ Dodaj zlecenie klienta do kompletacji</h2>
            <form method="POST" action="/kompletacja/dodaj_zlecenie" class="form-row">
                <input type="hidden" name="data_zlecenia" value="{{ wybrana_data }}">
                <div class="fg"><label>Nr zlecenia / zamówienia:</label><input type="text" name="nr_zlecenia" placeholder="np. ZAM-2026-104"></div>
                <div class="fg"><label>Klient:</label><input type="text" name="klient" placeholder="np. Lidl DE / Aldi" required></div>
                <div class="fg"><label>Oddział / magazyn klienta:</label><input type="text" name="oddzial_klienta" placeholder="np. Magazyn Centralny"></div>
                <div class="fg">
                    <label>Wyrób gotowy (W):</label>
                    <select name="indeks_w" required>
                        <option value="">-- Wybierz wyrób W z katalogu --</option>
                        {% for kw in katalog_w %}
                        <option value="{{ kw.indeks_w }}">{{ kw.indeks_w }} — {{ kw.nazwa_w }}</option>
                        {% endfor %}
                    </select>
                </div>
                <div class="fg"><label>Ilość W (szt.):</label><input type="number" name="ilosc_w" min="1" placeholder="np. 720" required></div>
                <div class="fg"><label>Min. data MHD klienta:</label><input type="date" name="data_minimalna"></div>
                <div class="fg">
                    <label>Przypisz od razu do stołu:</label>
                    <select name="stol_nr">
                        <option value="">-- Nieprzypisane --</option>
                        <option value="1">Stół 1</option>
                        <option value="2">Stół 2</option>
                        <option value="3">Stół 3</option>
                    </select>
                </div>
                <button type="submit" class="btn-nav btn-purple" style="padding:10px 18px; justify-content:center;">💾 Dodaj zlecenie</button>
            </form>
        </div>

        <div class="card">
            <h2>📋 Lista zleceń na dzień {{ wybrana_data }} ({{ zamowienia_dnia|length }})</h2>
            {% if zamowienia_dnia %}
            <div style="overflow-x:auto;">
            <table>
                <thead>
                    <tr>
                        <th>Nr zlecenia</th><th>Klient / Oddział</th><th>Wyrób W</th><th>Składniki L</th>
                        <th>Ilość (Spak. / Zam.)</th><th>Min. MHD</th><th>Status</th><th>Przypisany stół</th><th>Akcja</th>
                    </tr>
                </thead>
                <tbody>
                    {% for z in zamowienia_dnia %}
                    {% set luzy_w = luzy_dla_w_map.get(z.indeks_w, []) %}
                    <tr>
                        <td><strong>{{ z.nr_zlecenia or '-' }}</strong></td>
                        <td><strong>{{ z.klient }}</strong><br><span style="font-size:11px; color:#64748b;">{{ z.oddzial_klienta or '-' }}</span></td>
                        <td><strong>{{ z.indeks_w }}</strong><br><span style="font-size:12px;">{{ z.nazwa_w }}</span></td>
                        <td style="font-size:11px;">
                            {% for lw in luzy_w %}
                                <div>• <strong>{{ lw.indeks_luzu }}</strong> (×{{ lw.ilosc_na_w }})</div>
                            {% else %}
                                <span style="color:#94a3b8;">Brak L</span>
                            {% endfor %}
                        </td>
                        <td><strong>{{ z.ilosc_spakowana }} / {{ z.ilosc_w }} {{ z.jm }}</strong></td>
                        <td>{{ z.data_minimalna or '-' }}</td>
                        <td><span class="badge {% if z.status == 'ZAKONCZONE' %}b-green{% elif z.stol_nr %}b-purple{% else %}b-amber{% endif %}">{{ z.status }}</span></td>
                        <td>
                            <form method="POST" action="/kompletacja/przypisz_stol" style="display:flex; gap:6px; align-items:center;">
                                <input type="hidden" name="zamowienie_id" value="{{ z.id }}">
                                <input type="hidden" name="data_powrotu" value="{{ wybrana_data }}">
                                <select name="stol_nr" onchange="this.form.submit()" style="padding:5px 8px; border-radius:6px; border:1px solid #cbd5e1; font-weight:bold;">
                                    <option value="" {% if not z.stol_nr %}selected{% endif %}>-- Brak --</option>
                                    <option value="1" {% if z.stol_nr == '1' %}selected{% endif %}>Stół 1</option>
                                    <option value="2" {% if z.stol_nr == '2' %}selected{% endif %}>Stół 2</option>
                                    <option value="3" {% if z.stol_nr == '3' %}selected{% endif %}>Stół 3</option>
                                </select>
                            </form>
                        </td>
                        <td>
                            <a href="/kompletacja/usun_zlecenie/{{ z.id }}?data={{ wybrana_data }}" style="color:#dc2626; font-weight:bold; text-decoration:none;" onclick="return confirm('Usunąć zlecenie?')">[Usuń]</a>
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

    {% elif aktywna_karta == 'katalog' %}
        <div class="card">
            <h2>📚 Katalog wyrobów gotowych (W)</h2>
            <form method="POST" action="/kompletacja/zapisz_w" class="form-row">
                <input type="hidden" name="data_powrotu" value="{{ wybrana_data }}">
                <div class="fg"><label>ID wyrobu (W):</label><input type="text" name="indeks_w" placeholder="np. WWRA-0400-0038" required></div>
                <div class="fg"><label>Nazwa wyrobu W:</label><input type="text" name="nazwa_w" placeholder="Pełna nazwa wyrobu" required></div>
                <div class="fg"><label>j.m.:</label><input type="text" name="jm" value="szt."></div>
                <div class="fg"><label>Powiązany indeks luzu (podstawowy):</label><input type="text" name="indeks_luzu" placeholder="np. LWRA-0400-0064"></div>
                <button type="submit" class="btn-nav btn-purple" style="padding:10px 18px; justify-content:center;">💾 Zapisz w katalogu</button>
            </form>

            <div style="overflow-x:auto; max-height:360px; overflow-y:auto; margin-top:14px; border:1px solid #e2e8f0; border-radius:8px;">
            <table style="margin-top:0;">
                <thead>
                    <tr>
                        <th>ID wyrobu (W)</th>
                        <th>Nazwa wyrobu</th>
                        <th>j.m.</th>
                        <th>Indeks luzu (L)</th>
                        <th>Paletyzacja / Opakowania</th>
                        <th>Akcja</th>
                    </tr>
                </thead>
                <tbody>
                    {% for kw in katalog_w %}
                    {% set luzy_tej_w = luzy_dla_w_map.get(kw.indeks_w, []) %}
                    {% set maks_kart = (kw.kartony_na_warstwie or 0) * (kw.ilosc_warstw or 0) %}
                    <tr class="{% if edytowany_w and edytowany_w.indeks_w == kw.indeks_w %}selected-row{% endif %}">
                        <td><strong>{{ kw.indeks_w }}</strong></td>
                        <td>{{ kw.nazwa_w }}</td>
                        <td>{{ kw.jm }}</td>
                        <td>
                            {% if luzy_tej_w|length > 1 %}
                                <span class="badge b-purple">Wielokrotny / Lista L ({{ luzy_tej_w|length }})</span>
                            {% elif luzy_tej_w|length == 1 %}
                                <strong>{{ luzy_tej_w[0].indeks_luzu }}</strong>
                            {% else %}
                                {{ kw.indeks_luzu or '-' }}
                            {% endif %}
                        </td>
                        <td style="font-size:12px;">
                            {% if maks_kart > 0 %}
                                {{ kw.typ_palety or 'EUR' }}: {{ kw.kartony_na_warstwie }}×{{ kw.ilosc_warstw }} = <strong>{{ maks_kart }} kart.</strong> ({{ maks_kart * (kw.ilosc_luzu_w_kartonie or 1) }} szt.)
                            {% else %}
                                <span style="color:#94a3b8;">Nie skonfigurowano</span>
                            {% endif %}
                            {% if kw.karton_okar %} | OKAR: <strong>{{ kw.karton_okar }}</strong>{% endif %}
                            {% if kw.wieczko_okaw %} | OKAW: <strong>{{ kw.wieczko_okaw }}</strong>{% endif %}
                        </td>
                        <td>
                            <a href="/kompletacja?tab=katalog&data={{ wybrana_data }}&edit_w={{ kw.indeks_w }}#panel-edycji-w" class="btn-nav btn-outline-purple" style="padding:4px 10px; font-size:12px;">✏️ Edytuj paletyzację i L</a>
                        </td>
                    </tr>
                    {% endfor %}
                </tbody>
            </table>
            </div>

            {% if edytowany_w %}
            <datalist id="dl_luzy_katalog">
                {% for lz in magazyn_luzy %}
                <option value="{{ lz.indeks_luzu }}">{{ lz.nazwa_luzu }}</option>
                {% endfor %}
            </datalist>

            <div class="editor-panel" id="panel-edycji-w">
                <h2 style="margin-top:0; font-size:19px;">Edycja wyrobu: {{ edytowany_w.indeks_w }} — {{ edytowany_w.nazwa_w }}</h2>
                <form method="POST" action="/kompletacja/zapisz_edycje_w">
                    <input type="hidden" name="indeks_w" value="{{ edytowany_w.indeks_w }}">
                    <input type="hidden" name="data_powrotu" value="{{ wybrana_data }}">

                    <div class="form-row" style="margin-bottom:14px;">
                        <div class="fg" style="grid-column: span 2;">
                            <label>Nazwa wyrobu W:</label>
                            <input type="text" name="nazwa_w" value="{{ edytowany_w.nazwa_w }}" required>
                        </div>
                        <div class="fg">
                            <label>j.m.:</label>
                            <input type="text" name="jm" value="{{ edytowany_w.jm or 'szt.' }}">
                        </div>
                    </div>

                    <div class="editor-grid">
                        <div class="sub-card">
                            <h3>📦 Paletyzacja i opakowania (Karton, Wieczko, Paleta)</h3>
                            <div class="form-row" style="grid-template-columns: repeat(3, 1fr); margin-bottom:12px;">
                                <div class="fg">
                                    <label>Ilość kartonów na warstwie</label>
                                    <input type="number" id="inp_kartony_na_warstwie" name="kartony_na_warstwie" min="0" value="{{ edytowany_w.kartony_na_warstwie or 0 }}" oninput="przeliczPalete()">
                                </div>
                                <div class="fg">
                                    <label>Ilość warstw</label>
                                    <input type="number" id="inp_ilosc_warstw" name="ilosc_warstw" min="0" value="{{ edytowany_w.ilosc_warstw or 0 }}" oninput="przeliczPalete()">
                                </div>
                                <div class="fg">
                                    <label>Maks. ilość na palecie</label>
                                    <input type="text" id="out_maks_paleta" readonly value="0 kartonów / 0 szt.">
                                </div>
                            </div>

                            <div class="form-row" style="grid-template-columns: repeat(3, 1fr); margin-bottom:12px;">
                                <div class="fg">
                                    <label>Karton zbiorczy (OKAR)</label>
                                    <input type="text" name="karton_okar" list="dl_okar_list" value="{{ edytowany_w.karton_okar or '' }}" placeholder="np. OKAR-0400-001">
                                    <datalist id="dl_okar_list">
                                        {% for k_op in sugerowane_kartony %}<option value="{{ k_op }}">{% endfor %}
                                    </datalist>
                                </div>
                                <div class="fg">
                                    <label>Wieczko (OKAW)</label>
                                    <input type="text" name="wieczko_okaw" list="dl_okaw_list" value="{{ edytowany_w.wieczko_okaw or '' }}" placeholder="np. OKAW-0400-001">
                                    <datalist id="dl_okaw_list">
                                        {% for w_op in sugerowane_wieczka %}<option value="{{ w_op }}">{% endfor %}
                                    </datalist>
                                </div>
                                <div class="fg">
                                    <label>Typ palety</label>
                                    {% set tpal = edytowany_w.typ_palety or 'EUR' %}
                                    <div class="pal-pills">
                                        <label class="pal-pill {% if tpal == 'EUR' %}active{% endif %}" onclick="wybierzTypPalety('EUR')"><input type="radio" name="typ_palety" value="EUR" {% if tpal == 'EUR' %}checked{% endif %}>EUR</label>
                                        <label class="pal-pill {% if tpal == 'CHEP' %}active{% endif %}" onclick="wybierzTypPalety('CHEP')"><input type="radio" name="typ_palety" value="CHEP" {% if tpal == 'CHEP' %}checked{% endif %}>CHEP</label>
                                        <label class="pal-pill {% if tpal == 'Inna' %}active{% endif %}" onclick="wybierzTypPalety('Inna')"><input type="radio" name="typ_palety" value="Inna" {% if tpal == 'Inna' %}checked{% endif %}>Inna</label>
                                    </div>
                                </div>
                            </div>

                            <div class="form-row" style="grid-template-columns: 1fr 1fr;">
                                <div class="fg">
                                    <label>Ilość szt. luzu w kartonie</label>
                                    <input type="number" id="inp_ilosc_luzu_w_kartonie" name="ilosc_luzu_w_kartonie" min="1" value="{{ edytowany_w.ilosc_luzu_w_kartonie or 1 }}" oninput="przeliczPalete()">
                                </div>
                            </div>
                        </div>

                        <div class="sub-card">
                            <h3>🔗 Powiązane indeksy luzu (L) dla W — Relacja 1 W = wiele L</h3>
                            <p style="font-size:12px; color:#64748b; margin-top:0;">Zdefiniuj indeksy luzu wchodzące w skład wyrobu gotowego W:</p>
                            <div style="overflow-x:auto;">
                            <table style="margin-top:6px;">
                                <thead>
                                    <tr>
                                        <th>Indeks luzu (L)</th>
                                        <th>Nazwa indeksu luzu</th>
                                        <th>Ilość na 1 szt. W</th>
                                        <th>j.m.</th>
                                        <th>Akcje</th>
                                    </tr>
                                </thead>
                                <tbody id="luzyWBody">
                                    {% for lw in edytowane_luzy_w %}
                                    <tr>
                                        <td><input type="text" name="l_indeks[]" list="dl_luzy_katalog" value="{{ lw.indeks_luzu }}" required style="width:155px; padding:6px 8px; border:1px solid #cbd5e1; border-radius:5px; font-weight:bold;"></td>
                                        <td><input type="text" name="l_nazwa[]" value="{{ lw.nazwa_luzu }}" style="width:100%; min-width:150px; padding:6px 8px; border:1px solid #cbd5e1; border-radius:5px;"></td>
                                        <td><input type="number" name="l_ilosc_na_w[]" value="{{ lw.ilosc_na_w }}" min="1" required style="width:75px; padding:6px 8px; border:1px solid #cbd5e1; border-radius:5px;"></td>
                                        <td><input type="text" name="l_jm[]" value="{{ lw.jm or 'szt.' }}" style="width:55px; padding:6px 8px; border:1px solid #cbd5e1; border-radius:5px;"></td>
                                        <td><button type="button" onclick="this.closest('tr').remove()" style="background:#fee2e2; color:#b91c1c; border:none; padding:5px 9px; border-radius:5px; font-weight:bold; cursor:pointer;">🗑️ Usuń</button></td>
                                    </tr>
                                    {% endfor %}
                                </tbody>
                            </table>
                            </div>
                            <button type="button" onclick="dodajWierszLuzu()" class="btn-nav btn-outline-purple" style="margin-top:12px;">+ Dodaj powiązany indeks L</button>
                        </div>
                    </div>

                    <div style="display:flex; justify-content:flex-end; gap:10px; margin-top:16px;">
                        <a href="/kompletacja?tab=katalog&data={{ wybrana_data }}" class="btn-nav" style="background:#e2e8f0; color:#334155; padding:10px 18px;">Anuluj</a>
                        <button type="submit" class="btn-nav btn-purple" style="padding:10px 22px; font-size:14px;">💾 Zapisz zmiany i paletyzację</button>
                    </div>
                </form>
            </div>
            {% endif %}
        </div>
    {% endif %}
</div>
</body>
</html>
"""

# --- TRASY APLIKACJI (ROUTING) ---

@app.route('/set_lang/<lang_code>')
def set_lang(lang_code):
    if lang_code in T:
        session['lang'] = lang_code
    return redirect(request.referrer or url_for('index'))

@app.route('/login', methods=['GET', 'POST'])
def login():
    t, lang = get_lang_dict()
    blad = None
    selected_modul = request.form.get('modul') or request.args.get('modul') or 'koncowki'
    if request.method == 'POST':
        usr = request.form.get('username', '').strip()
        pwd = request.form.get('password', '').strip()
        modul = request.form.get('modul', 'koncowki')
        u_obj = UzytkownikModel.query.filter_by(username=usr).first()
        if u_obj and u_obj.haslo == pwd:
            dostep_lista = json.loads(u_obj.dostep)
            if not czy_ma_dostep_do_modulu(dostep_lista, u_obj.rola, modul):
                blad = t["brak_dostepu"]
            else:
                session['user'] = usr
                session['modul'] = modul
                session.pop('zmiana', None)
                session.pop('aktywny_stol', None)
                if modul == 'produkcja':
                    return redirect(url_for('produkcja_panel'))
                if modul == 'kompletacja':
                    return redirect(url_for('kompletacja_panel'))
                return redirect(url_for('index'))
        else:
            blad = "Błędny login lub hasło!"
    return render_template_string(LOGIN_HTML, blad=blad, t=t, lang=lang, selected_modul=selected_modul)

@app.route('/logout')
def logout():
    session.clear()
    return redirect(url_for('login'))

@app.route('/ustaw_zmiane', methods=['POST'])
def ustaw_zmiane():
    if 'user' in session:
        session['zmiana'] = request.form.get('zmiana')
    return redirect(url_for('index'))

@app.route('/zmien_zmiane')
def zmien_zmiane():
    session.pop('zmiana', None)
    return redirect(url_for('index'))

@app.route('/')
def index():
    if 'user' not in session:
        return redirect(url_for('login'))
    u_obj = UzytkownikModel.query.filter_by(username=session['user']).first()
    if not u_obj:
        session.clear()
        return redirect(url_for('login'))

    t, lang = get_lang_dict()
    dostep_lista = json.loads(u_obj.dostep)
    if not czy_ma_dostep_do_modulu(dostep_lista, u_obj.rola, 'koncowki'):
        if czy_ma_dostep_do_modulu(dostep_lista, u_obj.rola, 'produkcja'):
            return redirect(url_for('produkcja_panel'))
        if czy_ma_dostep_do_modulu(dostep_lista, u_obj.rola, 'kompletacja'):
            return redirect(url_for('kompletacja_panel'))
        session.clear()
        return redirect(url_for('login'))

    user_data = {"username": u_obj.username, "rola": u_obj.rola, "pelna_nazwa": u_obj.pelna_nazwa, "dostep": dostep_lista}
    zmiana = session.get('zmiana')
    wybrana_data = request.args.get('data', teraz_pl().strftime('%Y-%m-%d'))
    komunikat = request.args.get('komunikat')
    blad = request.args.get('blad')
    edit_id = request.args.get('edit_id', type=int)

    domyslna_karta = '1'
    for k in ['1', '2', '3', '4', 'plan', 'progress', 'wydajnosc', 'raporty', 'magazyn_opak', 'magazyn_luz', 'db_art', 'admin']:
        if k in user_data['dostep'] or user_data['rola'] == 'admin':
            domyslna_karta = k
            break

    aktywna_karta = request.args.get('tab', domyslna_karta)
    if aktywna_karta not in user_data['dostep'] and user_data['rola'] != 'admin':
        aktywna_karta = domyslna_karta

    produkty_baza, kody_lista = pobierz_posortowane_produkty()
    plan_dzis = {p.kod: p.ilosc for p in PlanModel.query.filter_by(data=wybrana_data).all()}
    wpisy_dnia_db = WpisProdukcyjnyModel.query.filter_by(data=wybrana_data).all()

    wpisy_linii = [w for w in wpisy_dnia_db if w.linia == aktywna_karta]
    suma_linii = sum(w.ilosc for w in wpisy_linii)
    edytowany_wpis = WpisProdukcyjnyModel.query.get(edit_id) if edit_id else None

    wykonane_per_kod = {}
    for w in wpisy_dnia_db:
        wykonane_per_kod[w.kod] = wykonane_per_kod.get(w.kod, 0) + w.ilosc

    postep_lista = []
    suma_planu = 0
    suma_wykonana_podstawowa = 0
    suma_wykonana_calkowita = 0
    for k, ilosc_plan in plan_dzis.items():
        wyk = wykonane_per_kod.get(k, 0)
        suma_planu += ilosc_plan
        suma_wykonana_podstawowa += min(wyk, ilosc_plan)
        suma_wykonana_calkowita += wyk
        proc = round((wyk / ilosc_plan) * 100, 1) if ilosc_plan > 0 else 0
        info = produkty_baza.get(k, {"nazwa": "Nieznany", "odbiorca": "-"})
        postep_lista.append({
            "kod": k, "nazwa": info["nazwa"], "odbiorca": info["odbiorca"],
            "plan": ilosc_plan, "wykonano": wyk, "pozostalo": max(ilosc_plan - wyk, 0), "procent": proc
        })

    procent_podstawowy = round((suma_wykonana_podstawowa / suma_planu) * 100, 1) if suma_planu > 0 else 0
    procent_calkowity = round((suma_wykonana_calkowita / suma_planu) * 100, 1) if suma_planu > 0 else 0

    wyd_grupy = {}
    for w in wpisy_dnia_db:
        klucz = (w.linia, w.zmiana)
        if klucz not in wyd_grupy:
            wyd_grupy[klucz] = {"sztuki": 0, "przedzialy": []}
        wyd_grupy[klucz]["sztuki"] += w.ilosc
        if w.czas_start and w.czas_koniec:
            try:
                t1 = datetime.strptime(w.czas_start, "%H:%M")
                t2 = datetime.strptime(w.czas_koniec, "%H:%M")
                if t2 < t1:
                    t2 += timedelta(days=1)
                wyd_grupy[klucz]["przedzialy"].append(((t1 - datetime(1900, 1, 1)).total_seconds() / 60.0, (t2 - datetime(1900, 1, 1)).total_seconds() / 60.0))
            except ValueError:
                pass

    wydajnosc_dane = []
    wyd_suma_szt = 0
    wyd_suma_min = 0.0
    for (linia_k, zmiana_k), dane_g in sorted(wyd_grupy.items()):
        efektywne_min = oblicz_czas_bez_nakladania(dane_g["przedzialy"])
        godz = round(efektywne_min / 60.0, 2)
        szt_na_h = round(dane_g["sztuki"] / (efektywne_min / 60.0), 1) if efektywne_min > 0 else 0
        wydajnosc_dane.append({"linia": linia_k, "zmiana": zmiana_k, "sztuki": dane_g["sztuki"], "godziny": godz, "szt_na_h": szt_na_h})
        wyd_suma_szt += dane_g["sztuki"]
        wyd_suma_min += efektywne_min

    wyd_suma_h = round(wyd_suma_min / 60.0, 2)
    wyd_srednia = round(wyd_suma_szt / (wyd_suma_min / 60.0), 1) if wyd_suma_min > 0 else 0

    magazyn_opakowania, partie_opakowan_db = oblicz_zapotrzebowanie_opakowan(wybrana_data, produkty_baza, plan_dzis)
    magazyn_luzy, magazyn_luzy_stany = pobierz_liste_luzow_i_stany(produkty_baza, plan_dzis)

    uzytkownicy_dict = {}
    if user_data['rola'] == 'admin':
        for u in UzytkownikModel.query.all():
            uzytkownicy_dict[u.username] = {"rola": u.rola, "pelna_nazwa": u.pelna_nazwa, "dostep": json.loads(u.dostep)}

    return render_template_string(
        MAIN_HTML, t=t, lang=lang, user=user_data, zmiana=zmiana,
        ma_dostep_produkcja=czy_ma_dostep_do_modulu(dostep_lista, u_obj.rola, 'produkcja'),
        ma_dostep_kompletacja=czy_ma_dostep_do_modulu(dostep_lista, u_obj.rola, 'kompletacja'),
        aktywna_karta=aktywna_karta, wybrana_data=wybrana_data,
        produkty=produkty_baza, kody_lista=kody_lista,
        produkty_json=json.dumps(produkty_baza),
        partie_opakowan_json=json.dumps(partie_opakowan_db),
        wpisy_linii=wpisy_linii, suma_linii=suma_linii,
        wszystkie_wpisy_dnia=wpisy_dnia_db, edytowany_wpis=edytowany_wpis,
        plan_dzis=plan_dzis, postep_lista=postep_lista, suma_planu=suma_planu,
        suma_wykonana_podstawowa=suma_wykonana_podstawowa,
        suma_wykonana_calkowita=suma_wykonana_calkowita,
        procent_podstawowy=procent_podstawowy, procent_calkowity=procent_calkowity,
        wydajnosc_dane=wydajnosc_dane, wyd_suma_szt=wyd_suma_szt,
        wyd_suma_h=wyd_suma_h, wyd_srednia=wyd_srednia,
        magazyn_opakowania=magazyn_opakowania,
        magazyn_luzy=magazyn_luzy, magazyn_luzy_stany=magazyn_luzy_stany,
        uzytkownicy=uzytkownicy_dict, komunikat=komunikat, blad=blad
    )

@app.route('/dodaj', methods=['POST'])
def dodaj():
    if 'user' not in session or 'zmiana' not in session:
        return redirect(url_for('login'))
    u_obj = UzytkownikModel.query.filter_by(username=session['user']).first()
    linia = request.form.get('linia')
    data_prod = request.form.get('data_produkcji')
    kod = request.form.get('kod')
    ilosc = int(request.form.get('ilosc', 0))
    czas_start = request.form.get('czas_start', '')
    czas_koniec = request.form.get('czas_koniec', '')
    potw_kontrola = request.form.get('potwierdzenie_kontroli')
    potw_oczyszczenie = request.form.get('potwierdzenie_oczyszczenia')

    if not potw_kontrola or not potw_oczyszczenie or not czas_start or not czas_koniec:
        return redirect(url_for('index', tab=linia, data=data_prod, blad="BŁĄD: Wypełnij czas Start/Koniec i zaznacz potwierdzenia BHP!"))

    art = ArtykulModel.query.get(kod)
    if art and ilosc > 0:
        db.session.add(WpisProdukcyjnyModel(
            data=data_prod, linia=linia, zmiana=session['zmiana'],
            kod=kod, nazwa=art.nazwa, odbiorca=art.odbiorca,
            ilosc=ilosc, data_przyd=request.form.get('data_przydatnosci'),
            partia_prod=request.form.get('partia_prod'),
            etykieta_gora=request.form.get('etykieta_gora'),
            etykieta_dol=request.form.get('etykieta_dol'),
            czas_start=czas_start, czas_koniec=czas_koniec,
            potwierdzenie_kontroli="TAK", potwierdzenie_oczyszczenia="TAK",
            operator=u_obj.pelna_nazwa
        ))
        db.session.commit()
    return redirect(url_for('index', tab=linia, data=data_prod, komunikat="Paleta zarejestrowana!"))

@app.route('/edytuj_wpis/<int:wpis_id>', methods=['POST'])
def edytuj_wpis(wpis_id):
    if 'user' not in session:
        return redirect(url_for('login'))
    tab = request.form.get('tab', '1')
    data_powrotu = request.form.get('data_powrotu', teraz_pl().strftime('%Y-%m-%d'))
    nowa_ilosc = int(request.form.get('nowa_ilosc', 0))
    wpis = WpisProdukcyjnyModel.query.get(wpis_id)
    if wpis and nowa_ilosc > 0:
        wpis.ilosc = nowa_ilosc
        db.session.commit()
    return redirect(url_for('index', tab=tab, data=data_powrotu, komunikat="Zaktualizowano ilość sztuk!"))

@app.route('/usun_wpis/<int:wpis_id>')
def usun_wpis(wpis_id):
    if 'user' not in session:
        return redirect(url_for('login'))
    u_obj = UzytkownikModel.query.filter_by(username=session['user']).first()
    if u_obj and u_obj.rola == 'admin':
        wpis = WpisProdukcyjnyModel.query.get(wpis_id)
        if wpis:
            db.session.delete(wpis)
            db.session.commit()
    return redirect(url_for('index', tab=request.args.get('tab', '1'), data=request.args.get('data', teraz_pl().strftime('%Y-%m-%d'))))

@app.route('/zapisz_partie_opakowania', methods=['POST'])
def zapisz_partie_opakowania():
    if 'user' not in session:
        return redirect(url_for('login'))
    u_obj = UzytkownikModel.query.filter_by(username=session['user']).first()
    indeks = (request.form.get('indeks') or '').strip()
    typ = (request.form.get('typ') or 'INNE').strip()
    numer_partii = (request.form.get('numer_partii') or '').strip()
    data_powrotu = request.form.get('data_powrotu', teraz_pl().strftime('%Y-%m-%d'))
    if indeks:
        rek = OpakowaniePartiaModel.query.get(indeks)
        if rek:
            rek.typ = typ
            rek.numer_partii = numer_partii
            rek.updated_by = u_obj.pelna_nazwa if u_obj else session['user']
            rek.updated_at = teraz_pl().isoformat()
        else:
            db.session.add(OpakowaniePartiaModel(
                indeks=indeks, typ=typ, numer_partii=numer_partii,
                updated_by=u_obj.pelna_nazwa if u_obj else session['user'],
                updated_at=teraz_pl().isoformat()
            ))
        db.session.commit()
    return redirect(url_for('index', tab='magazyn_opak', data=data_powrotu, komunikat=f"Zapisano partię dla {indeks}"))

@app.route('/zapisz_stan_luzu', methods=['POST'])
def zapisz_stan_luzu():
    if 'user' not in session:
        return redirect(url_for('login'))
    u_obj = UzytkownikModel.query.filter_by(username=session['user']).first()
    indeks_luzu = (request.form.get('indeks_luzu') or '').strip()
    nazwa_luzu = (request.form.get('nazwa_luzu') or '').strip()
    ilosc = int(request.form.get('ilosc') or 0)
    data_przyjecia = request.form.get('data_przyjecia') or teraz_pl().strftime('%Y-%m-%d')
    partia = (request.form.get('partia') or '').strip()
    uwagi = (request.form.get('uwagi') or '').strip()
    data_powrotu = request.form.get('data_powrotu', data_przyjecia)
    if indeks_luzu and ilosc != 0:
        db.session.add(LuzStanModel(
            indeks_luzu=indeks_luzu, nazwa_luzu=nazwa_luzu, ilosc=ilosc,
            data_przyjecia=data_przyjecia, partia=partia, uwagi=uwagi,
            updated_by=u_obj.pelna_nazwa if u_obj else session['user'],
            updated_at=teraz_pl().isoformat()
        ))
        db.session.commit()
    return redirect(url_for('index', tab='magazyn_luz', data=data_powrotu, komunikat=f"Zapisano ruch magazynu luzów ({indeks_luzu}: {ilosc} szt.)"))

@app.route('/usun_stan_luzu/<int:stan_id>')
def usun_stan_luzu(stan_id):
    if 'user' not in session:
        return redirect(url_for('login'))
    data_powrotu = request.args.get('data', teraz_pl().strftime('%Y-%m-%d'))
    rek = LuzStanModel.query.get(stan_id)
    if rek:
        db.session.delete(rek)
        db.session.commit()
    return redirect(url_for('index', tab='magazyn_luz', data=data_powrotu, komunikat="Usunięto wpis stanu luzów."))

@app.route('/zapisz_plan', methods=['POST'])
def zapisz_plan():
    if 'user' not in session:
        return redirect(url_for('login'))
    data_planu = request.form.get('data_planu')
    surowe_dane = request.form.get('dane_planu', '')
    PlanModel.query.filter_by(data=data_planu).delete()
    for linia in surowe_dane.strip().split('\n'):
        czesci = linia.strip().split('\t')
        if len(czesci) >= 2:
            kod = _czysc_kod_ean(czesci[0])
            try:
                ilosc = int(float(czesci[1].strip().replace(' ', '').replace(',', '.')))
                if ilosc > 0:
                    db.session.add(PlanModel(data=data_planu, kod=kod, ilosc=ilosc))
            except ValueError:
                pass
    db.session.commit()
    return redirect(url_for('index', tab='plan', data=data_planu, komunikat="Plan zapisany!"))

@app.route('/importuj_excel', methods=['POST'])
def importuj_excel():
    if 'user' not in session:
        return redirect(url_for('login'))
    _, msg = importuj_baze_z_excela("zestawienie do planu.xlsx")
    return redirect(url_for('index', tab='db_art', komunikat=msg))

@app.route('/dodaj_artykul', methods=['POST'])
def dodaj_artykul():
    if 'user' not in session:
        return redirect(url_for('login'))
    kod = _czysc_kod_ean(request.form.get('kod', ''))
    nazwa = (request.form.get('nazwa') or '').strip()
    odbiorca = (request.form.get('odbiorca') or '').strip()
    indeks_luzu = (request.form.get('indeks_luzu') or '').strip()
    indeks_wg = (request.form.get('indeks_wg') or '').strip()
    nazwa_wg = (request.form.get('nazwa_wg') or '').strip()
    oety_1 = (request.form.get('oety_1') or '').strip()
    oety_2 = (request.form.get('oety_2') or '').strip()
    okub = (request.form.get('okub') or '').strip()
    oban_okan = (request.form.get('oban_okan') or '').strip()
    ofol_1 = (request.form.get('ofol_1') or '').strip()
    ofol_2 = (request.form.get('ofol_2') or '').strip()
    try:
        mhd_max = int(request.form.get('mhd_max') or 0)
    except ValueError:
        mhd_max = 0

    if kod and nazwa:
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
            art.mhd_max = mhd_max
        else:
            db.session.add(ArtykulModel(
                kod=kod, nazwa=nazwa, odbiorca=odbiorca, indeks_luzu=indeks_luzu,
                indeks_wg=indeks_wg, nazwa_wg=nazwa_wg, oety_1=oety_1, oety_2=oety_2,
                okub=okub, oban_okan=oban_okan, ofol_1=ofol_1, ofol_2=ofol_2, mhd_max=mhd_max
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
    return redirect(url_for('index', tab='db_art', komunikat=f"Zapisano artykuł {kod}"))

@app.route('/usun_artykul/<kod>')
def usun_artykul(kod):
    if 'user' not in session:
        return redirect(url_for('login'))
    art = ArtykulModel.query.get(kod)
    if art:
        db.session.delete(art)
        db.session.commit()
    return redirect(url_for('index', tab='db_art'))

@app.route('/dodaj_uzytkownika', methods=['POST'])
def dodaj_uzytkownika():
    if 'user' not in session:
        return redirect(url_for('login'))
    u_admin = UzytkownikModel.query.filter_by(username=session['user']).first()
    if u_admin and u_admin.rola == 'admin':
        new_user = (request.form.get('new_user') or '').strip()
        new_pass = (request.form.get('new_pass') or '').strip()
        new_name = (request.form.get('new_name') or '').strip()
        new_role = request.form.get('new_role', 'operator')
        perms = request.form.getlist('perms')
        if new_user and new_pass:
            istn = UzytkownikModel.query.filter_by(username=new_user).first()
            if istn:
                istn.haslo = new_pass
                istn.pelna_nazwa = new_name
                istn.rola = new_role
                istn.dostep = json.dumps(perms)
            else:
                db.session.add(UzytkownikModel(
                    username=new_user, haslo=new_pass, rola=new_role,
                    pelna_nazwa=new_name, dostep=json.dumps(perms)
                ))
            db.session.commit()
    return redirect(url_for('index', tab='admin', komunikat="Użytkownik zapisany!"))

@app.route('/usun_uzytkownika/<u_login>')
def usun_uzytkownika(u_login):
    if 'user' not in session:
        return redirect(url_for('login'))
    u_admin = UzytkownikModel.query.filter_by(username=session['user']).first()
    if u_admin and u_admin.rola == 'admin' and u_login != 'admin':
        u_del = UzytkownikModel.query.filter_by(username=u_login).first()
        if u_del:
            db.session.delete(u_del)
            db.session.commit()
    return redirect(url_for('index', tab='admin'))

@app.route('/raport/<data_raportu>')
def generuj_raport(data_raportu):
    if 'user' not in session:
        return redirect(url_for('login'))
    wpisy = WpisProdukcyjnyModel.query.filter_by(data=data_raportu).all()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"Raport_{data_raportu}"

    naglowki = ["LP", "Data", "Linia", "Zmiana", "Kod", "Nazwa", "Odbiorca", "Ilość (szt.)", "Start", "Koniec", "Data Przyd.", "Partia", "Etykieta Góra", "Etykieta Dół", "Operator"]
    ws.append(naglowki)
    fill_hdr = PatternFill(start_color="003366", end_color="003366", fill_type="solid")
    font_hdr = Font(color="FFFFFF", bold=True)
    for cell in ws[1]:
        cell.fill = fill_hdr
        cell.font = font_hdr
        cell.alignment = Alignment(horizontal="center")

    for idx, w in enumerate(wpisy, 1):
        ws.append([idx, w.data, w.linia, w.zmiana, w.kod, w.nazwa, w.odbiorca, w.ilosc, w.czas_start, w.czas_koniec, w.data_przyd, w.partia_prod, w.etykieta_gora, w.etykieta_dol, w.operator])

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name=f"Raport_Produkcji_{data_raportu}.xlsx", mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

# --- TRASY MODUŁU PRODUKCYJNEGO (LINIE 1-6 / QR) ---

@app.route('/produkcja')
def produkcja_panel():
    if 'user' not in session:
        return redirect(url_for('login'))
    u_obj = UzytkownikModel.query.filter_by(username=session['user']).first()
    if not u_obj:
        session.clear()
        return redirect(url_for('login'))
    dostep_lista = json.loads(u_obj.dostep)
    if not czy_ma_dostep_do_modulu(dostep_lista, u_obj.rola, 'produkcja'):
        return redirect(url_for('index'))
    t, lang = get_lang_dict()
    pracownicy_qr = [
        {"emp_id": p.emp_id, "imie_nazwisko": p.imie_nazwisko, "stanowisko": p.stanowisko}
        for p in PracownikQrModel.query.order_by(PracownikQrModel.kolejnosc.asc(), PracownikQrModel.imie_nazwisko.asc()).all()
    ]
    return render_template_string(
        PRODUKCJA_HTML, t=t, lang=lang, user=u_obj,
        today_iso=teraz_pl().strftime('%Y-%m-%d'),
        active_shift=session.get('zmiana', '1'),
        pracownicy_qr=pracownicy_qr,
        ma_dostep_koncowki=czy_ma_dostep_do_modulu(dostep_lista, u_obj.rola, 'koncowki'),
        ma_dostep_kompletacja=czy_ma_dostep_do_modulu(dostep_lista, u_obj.rola, 'kompletacja')
    )

@app.route('/api/monitor/state')
def api_monitor_state():
    if 'user' not in session:
        return jsonify({"error": "Unauthorized"}), 401
    target_date = request.args.get('date') or teraz_pl().strftime('%Y-%m-%d')
    active_shift = request.args.get('shift') or None
    return jsonify(build_monitor_snapshot(target_date, active_shift))

@app.route('/api/monitor/line_action', methods=['POST'])
def api_monitor_line_action():
    if 'user' not in session:
        return jsonify({"error": "Unauthorized"}), 401
    payload = request.get_json(silent=True) or {}
    line_id = int(payload.get('lineId', 0))
    action = (payload.get('action') or '').upper()
    reason = (payload.get('reason') or '').strip()
    shift = str(payload.get('shift') or '1')
    stan = LiniaMonitorStanModel.query.get(line_id)
    if not stan:
        return jsonify({"error": "Nieznana linia"}), 400

    now_dt = teraz_pl()
    now_iso = now_dt.isoformat()
    today_iso = now_dt.strftime('%Y-%m-%d')
    login_usr = session.get('user', 'system')

    if stan.status != 'IDLE' and stan.start_time_iso:
        prev_dt = parse_iso_dt(stan.start_time_iso)
        dur = max(0, int((now_dt - prev_dt).total_seconds())) if prev_dt else 0
        db.session.add(LiniaMonitorZdarzenieModel(
            linia_id=line_id,
            event_type='PRACA' if stan.status == 'RUNNING' else 'POSTÓJ',
            start_iso=stan.start_time_iso, end_iso=now_iso, duration_sec=dur,
            reason=stan.reason or '-', iso_date=today_iso, zmiana=stan.zmiana or shift,
            started_by_login=stan.started_by_login or login_usr, ended_by_login=login_usr
        ))

    if action == 'START':
        stan.status = 'RUNNING'
        stan.start_time_iso = now_iso
        stan.reason = ''
        stan.started_by_login = login_usr
        stan.zmiana = shift
    elif action == 'STOP':
        if not reason:
            return jsonify({"error": "Podaj przyczynę postoju"}), 400
        stan.status = 'STOPPED'
        stan.start_time_iso = now_iso
        stan.reason = reason
        stan.started_by_login = login_usr
        stan.zmiana = shift
    elif action == 'END':
        stan.status = 'IDLE'
        stan.start_time_iso = None
        stan.reason = ''
        stan.started_by_login = None

    db.session.commit()
    return jsonify({"ok": True})

@app.route('/api/monitor/employee_scan', methods=['POST'])
def api_monitor_employee_scan():
    if 'user' not in session:
        return jsonify({"error": "Unauthorized"}), 401
    payload = request.get_json(silent=True) or {}
    line_id = int(payload.get('lineId', 0))
    emp_id = (payload.get('empId') or '').strip().upper()
    shift = str(payload.get('shift') or '1')
    emp = PracownikQrModel.query.get(emp_id)
    if not emp:
        return jsonify({"error": f"Nie znaleziono pracownika o ID: {emp_id}"}), 404

    now_dt = teraz_pl()
    now_iso = now_dt.isoformat()
    today_iso = now_dt.strftime('%Y-%m-%d')

    for act in PracownikSesjaAktywnaModel.query.filter_by(emp_id=emp_id).all():
        act_dt = parse_iso_dt(act.start_time_iso)
        dur = max(0, int((now_dt - act_dt).total_seconds())) if act_dt else 0
        db.session.add(PracownikSesjaHistoriaModel(
            emp_id=act.emp_id, emp_name=act.emp_name, line_id=act.line_id,
            zmiana=act.zmiana or shift, start_time_iso=act.start_time_iso,
            end_time_iso=now_iso, duration_sec=dur, iso_date=act.iso_date or today_iso
        ))
        db.session.delete(act)

    db.session.add(PracownikSesjaAktywnaModel(
        emp_id=emp.emp_id, emp_name=emp.imie_nazwisko, line_id=line_id,
        zmiana=shift, start_time_iso=now_iso, iso_date=today_iso
    ))
    db.session.commit()
    return jsonify({"ok": True})

@app.route('/api/monitor/employee_remove', methods=['POST'])
def api_monitor_employee_remove():
    if 'user' not in session:
        return jsonify({"error": "Unauthorized"}), 401
    payload = request.get_json(silent=True) or {}
    sid = int(payload.get('sessionId', 0))
    act = PracownikSesjaAktywnaModel.query.get(sid)
    if act:
        now_dt = teraz_pl()
        act_dt = parse_iso_dt(act.start_time_iso)
        dur = max(0, int((now_dt - act_dt).total_seconds())) if act_dt else 0
        db.session.add(PracownikSesjaHistoriaModel(
            emp_id=act.emp_id, emp_name=act.emp_name, line_id=act.line_id,
            zmiana=act.zmiana or '1', start_time_iso=act.start_time_iso,
            end_time_iso=now_dt.isoformat(), duration_sec=dur, iso_date=act.iso_date or now_dt.strftime('%Y-%m-%d')
        ))
        db.session.delete(act)
        db.session.commit()
    return jsonify({"ok": True})

@app.route('/api/monitor/line_plan', methods=['POST'])
def api_monitor_line_plan():
    if 'user' not in session:
        return jsonify({"error": "Unauthorized"}), 401
    payload = request.get_json(silent=True) or {}
    line_id = int(payload.get('lineId', 0))
    st = LiniaPlanStanModel.query.get(line_id)
    if st and 'wezwanieOpakowanAktywne' in payload:
        st.wezwanie_opakowan_aktywne = bool(payload['wezwanieOpakowanAktywne'])
        st.updated_by = session.get('user')
        st.updated_at = teraz_pl().isoformat()
        db.session.commit()
    return jsonify({"ok": True})

@app.route('/api/monitor/end_shift', methods=['POST'])
def api_monitor_end_shift():
    if 'user' not in session:
        return jsonify({"error": "Unauthorized"}), 401
    zakoncz_wszystkie_linie_i_pracownikow(teraz_pl(), session.get('user', 'system'))
    return jsonify({"ok": True})

# --- TRASY MODUŁU KOMPLETACJI (WARIANT A + PALETYZACJA + WIELE L + MHD/PARTIA NA KAŻDE L) ---

@app.route('/kompletacja')
def kompletacja_panel():
    if 'user' not in session:
        return redirect(url_for('login'))
    u_obj = UzytkownikModel.query.filter_by(username=session['user']).first()
    if not u_obj:
        session.clear()
        return redirect(url_for('login'))
    dostep_lista = json.loads(u_obj.dostep)
    if not czy_ma_dostep_do_modulu(dostep_lista, u_obj.rola, 'kompletacja'):
        return redirect(url_for('index'))

    t, lang = get_lang_dict()
    wybrana_data = request.args.get('data', teraz_pl().strftime('%Y-%m-%d'))
    aktywna_karta = request.args.get('tab', 'stoly')
    if aktywna_karta not in ['stoly', 'zlecenia', 'katalog']:
        aktywna_karta = 'stoly'
    edit_w_id = (request.args.get('edit_w') or '').strip()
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

    return render_template_string(
        KOMPLETACJA_HTML,
        t=t, lang=lang, user=u_obj, zmiana=session.get('zmiana', '1'),
        aktywny_stol=session.get('aktywny_stol'),
        wybrana_data=wybrana_data, aktywna_karta=aktywna_karta,
        katalog_w=katalog_w, katalog_w_map=katalog_w_map,
        luzy_dla_w_map=luzy_dla_w_map,
        edytowany_w=edytowany_w, edytowane_luzy_w=edytowane_luzy_w,
        zamowienia_dnia=zamowienia_dnia, zlecenia_na_stolach=zlecenia_na_stolach,
        historia_dnia=historia_dnia,
        suma_zamowiona=suma_zamowiona, suma_spakowana=suma_spakowana,
        procent_kompletacji=procent_kompletacji,
        magazyn_luzy=magazyn_luzy, stany_luzow_by_idx=stany_luzow_by_idx,
        sugerowane_kartony=sugerowane_kartony, sugerowane_wieczka=sugerowane_wieczka,
        ma_dostep_koncowki=czy_ma_dostep_do_modulu(dostep_lista, u_obj.rola, 'koncowki'),
        ma_dostep_produkcja=czy_ma_dostep_do_modulu(dostep_lista, u_obj.rola, 'produkcja'),
        komunikat=komunikat, blad=blad
    )

@app.route('/kompletacja/wybierz_stol', methods=['POST'])
def kompletacja_wybierz_stol():
    if 'user' not in session:
        return redirect(url_for('login'))
    stol_nr = (request.form.get('stol_nr') or '').strip()
    data_powrotu = request.form.get('data_powrotu', teraz_pl().strftime('%Y-%m-%d'))
    if stol_nr in ['1', '2', '3', 'ALL']:
        session['aktywny_stol'] = stol_nr
    return redirect(url_for('kompletacja_panel', tab='stoly', data=data_powrotu))

@app.route('/kompletacja/zapisz_w', methods=['POST'])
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
    return redirect(url_for('kompletacja_panel', tab='katalog', data=data_powrotu, edit_w=indeks_w, komunikat=f"Zapisano wyrób {indeks_w} w katalogu W."))

@app.route('/kompletacja/zapisz_edycje_w', methods=['POST'])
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
        return redirect(url_for('kompletacja_panel', tab='katalog', data=data_powrotu, blad="Nie znaleziono wyrobu W."))

    kw.nazwa_w = nazwa_w or kw.nazwa_w
    kw.jm = jm or kw.jm
    kw.kartony_na_warstwie = kartony_na_warstwie
    kw.ilosc_warstw = ilosc_warstw
    kw.ilosc_luzu_w_kartonie = ilosc_luzu_w_kartonie
    kw.karton_okar = karton_okar
    kw.wieczko_okaw = wieczko_okaw
    kw.typ_palety = typ_palety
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
    return redirect(url_for('kompletacja_panel', tab='katalog', data=data_powrotu, edit_w=indeks_w, komunikat=f"Zapisano paletyzację oraz skład L dla {indeks_w}."))

@app.route('/kompletacja/dodaj_zlecenie', methods=['POST'])
def kompletacja_dodaj_zlecenie():
    if 'user' not in session:
        return redirect(url_for('login'))
    u_obj = UzytkownikModel.query.filter_by(username=session['user']).first()
    data_zlecenia = request.form.get('data_zlecenia') or teraz_pl().strftime('%Y-%m-%d')
    nr_zlecenia = (request.form.get('nr_zlecenia') or '').strip()
    klient = (request.form.get('klient') or '').strip()
    oddzial_klienta = (request.form.get('oddzial_klienta') or '').strip()
    indeks_w = (request.form.get('indeks_w') or '').strip()
    ilosc_w = max(1, int(request.form.get('ilosc_w') or 0))
    data_minimalna = (request.form.get('data_minimalna') or '').strip()
    stol_nr = (request.form.get('stol_nr') or '').strip()

    kw = KompletacjaKatalogWModel.query.get(indeks_w)
    if kw and ilosc_w > 0:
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
            stol_nr=stol_nr,
            status="PRZYPISANE" if stol_nr else "NOWE",
            created_by=u_obj.pelna_nazwa if u_obj else session['user'],
            created_at=teraz_pl().isoformat()
        ))
        db.session.commit()
    return redirect(url_for('kompletacja_panel', tab='zlecenia', data=data_zlecenia, komunikat="Dodano zlecenie klienta."))

@app.route('/kompletacja/przypisz_stol', methods=['POST'])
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
    return redirect(url_for('kompletacja_panel', tab='zlecenia', data=data_powrotu, komunikat="Zaktualizowano przypisanie stołu."))

@app.route('/kompletacja/usun_zlecenie/<int:zam_id>')
def kompletacja_usun_zlecenie(zam_id):
    if 'user' not in session:
        return redirect(url_for('login'))
    data_powrotu = request.args.get('data', teraz_pl().strftime('%Y-%m-%d'))
    zam = KompletacjaZamowienieModel.query.get(zam_id)
    if zam:
        db.session.delete(zam)
        db.session.commit()
    return redirect(url_for('kompletacja_panel', tab='zlecenia', data=data_powrotu, komunikat="Usunięto zlecenie."))

@app.route('/kompletacja/zatwierdz_pakowanie', methods=['POST'])
def kompletacja_zatwierdz_pakowanie():
    if 'user' not in session:
        return redirect(url_for('login'))
    u_obj = UzytkownikModel.query.filter_by(username=session['user']).first()
    zam_id = int(request.form.get('zamowienie_id') or 0)
    stol_nr = (request.form.get('stol_nr') or '1').strip()
    data_powrotu = request.form.get('data_powrotu', teraz_pl().strftime('%Y-%m-%d'))
    ilosc_pakowana = max(1, int(request.form.get('ilosc_pakowana') or 0))
    zmiana = (request.form.get('zmiana') or '1').strip()
    paleta_mix = (request.form.get('paleta_mix') or '').strip()
    uwagi = (request.form.get('uwagi') or '').strip()

    zam = KompletacjaZamowienieModel.query.get(zam_id)
    if not zam:
        return redirect(url_for('kompletacja_panel', tab='stoly', data=data_powrotu, blad="Nie znaleziono zlecenia."))

    kw = KompletacjaKatalogWModel.query.get(zam.indeks_w)
    l_indeksy = request.form.getlist('l_indeks[]')
    l_nazwy = request.form.getlist('l_nazwa[]')
    l_przeliczniki = request.form.getlist('l_przelicznik[]')
    l_mhds = request.form.getlist('l_mhd[]')
    l_partie = request.form.getlist('l_partia[]')
    l_ilosci_reczne = request.form.getlist('l_ilosc_reczna[]')

    now_dt = teraz_pl()
    grupa_id = f"PKG-{zam.id}-{now_dt.strftime('%Y%m%d%H%M%S')}"
    godz_str = now_dt.strftime('%H:%M')
    operator_name = u_obj.pelna_nazwa if u_obj else session['user']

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
    return redirect(url_for('kompletacja_panel', tab='stoly', data=data_powrotu, komunikat=f"Zatwierdzono spakowanie {ilosc_pakowana} {zam.jm} wyrobu {zam.indeks_w} na Stole {stol_nr}."))

@app.route('/kompletacja/raport/<data_raportu>')
def kompletacja_raport_excel(data_raportu):
    if 'user' not in session:
        return redirect(url_for('login'))
    wpisy = KompletacjaHistoriaModel.query.filter_by(data_kompletacji=data_raportu).order_by(KompletacjaHistoriaModel.id.asc()).all()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"Kompletacja_{data_raportu}"

    headers = [
        "LP", "Data", "Godzina", "Zmiana", "Stół", "Nr Zlecenia", "Klient", "Oddział",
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
            idx, h.data_kompletacji, h.godzina, h.zmiana, h.stol_nr, h.nr_zlecenia, h.klient, h.oddzial_klienta,
            h.indeks_w, h.nazwa_w, h.ilosc_spakowana, h.jm,
            h.indeks_luzu, h.nazwa_luzu, h.ilosc_luzu_spakowana,
            h.data_minimalna, h.data_przydatnosci_spakowana, h.numer_partii,
            h.typ_palety, h.karton_okar, h.wieczko_okaw, h.paleta_mix, h.operator, h.uwagi
        ])

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name=f"Raport_Kompletacji_{data_raportu}.xlsx", mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port, debug=False)
