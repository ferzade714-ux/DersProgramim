import hashlib
import traceback
import sys
import os
import json
import glob
import wmi
import pandas as pd
import openpyxl
import locale
import copy
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, Border, Side, PatternFill
from openpyxl.utils.dataframe import dataframe_to_rows
from typing import Dict, List, Tuple, Optional, Set
from datetime import datetime, date, timedelta
from copy import deepcopy
from utils import resource_path 
import random
from datetime import datetime, date
from collections import defaultdict, deque
import zipfile
import calendar
import qtawesome as qta
from PyQt6.QtWidgets import (QApplication, QWidget, QVBoxLayout, QLabel, QMainWindow, QPushButton, QStyledItemDelegate, QInputDialog,
                             QListWidget, QDialog, QLineEdit, QFormLayout, QHBoxLayout, QHeaderView, QStyleOptionViewItem,
                             QMessageBox, QTabWidget, QSpinBox, QTableWidget, QTableWidgetItem, QCheckBox, QStyle, QMenu, QGraphicsDropShadowEffect,
                             QComboBox, QListWidgetItem, QAbstractItemView, QStackedWidget, QToolButton, QGridLayout, QAbstractItemView, QAbstractButton,
                             QGraphicsDropShadowEffect, QFileDialog, QGraphicsScene, QGraphicsView, QScrollArea, QGroupBox, QDateEdit, QDialogButtonBox, QHeaderView,
                             QGraphicsTextItem, QButtonGroup, QRadioButton, QSlider)
from PyQt6.QtCore import Qt, QDate, pyqtSignal, QMimeData, QSize, QPointF, QRectF, QRect, QMarginsF, QObject, QEvent, QPoint
from PyQt6.QtPrintSupport import QPrinter, QPrintPreviewDialog
from PyQt6.QtGui import QPainter, QPageSize, QPageLayout, QBrush, QPen, QDrag, QFont, QIcon, QPixmap, QColor, QPalette, QFontDatabase, QTransform, QRegion, QTextDocument
from models import Ogretmen, Ders, Sinif, Idareci, Derslik, AyarlarModel, StajyerOgrenci
from duty_schedule import(
    DutyScheduleManager, DutyLocation, Teacher as DutyTeacher,
    RotationPeriod, WeeklyDutySchedule, DutyAssignment, resource_path as duty_resource_path
)
import uuid
import database
import scheduler
import scheduler_logic
from scheduler_logic import ChainDisplacementScheduler, ScheduleEntry
import base64
import re
from datetime import datetime, timedelta
class NaturalSortTableWidgetItem(QTableWidgetItem):
    """
    Türkçe karakter ve sayısal büyüklüğe göre sıralama yapan özel hücre.
    """
    def __lt__(self, other):
        # utils.py içindeki merkezi fonksiyonu kullan
        from utils import natural_sort_key
        return natural_sort_key(self.text()) < natural_sort_key(other.text())
# PRINT LİMİTER SİSTEMİ - Sonsuz döngülerde terminal spam'ini önler
class PrintLimiter:
    """Print çıktılarını sınırlayarak sonsuz döngü durumlarında bilgisayarın donmasını önler"""
    def __init__(self, limit=100):
        self.counter = 0
        self.limit = limit
        self.warning_shown = False
        self.original_print = print  # Orijinal print fonksiyonunu sakla
    def limited_print(self, *args, **kwargs):
        """Sınırlı print fonksiyonu"""
        if self.counter < self.limit:
            self.original_print(*args, **kwargs)
            self.counter += 1
        elif not self.warning_shown:
            self.original_print(f"\⚠️ UYARI: {self.limit} print limiti aşıldı. Sonraki çıktılar susturuldu (bilgisayar koruması).\n")
            self.warning_shown = True
    def reset(self):
        """Sayacı sıfırla"""
        self.counter = 0
        self.warning_shown = False
    def get_count(self):
        """Mevcut print sayısını döndür"""
        return self.counter
# Global print limiter instance
_print_limiter = PrintLimiter(limit=150)
# Orijinal print fonksiyonunu yedekle
_original_print = print
# print fonksiyonunu override et
def print(*args, **kwargs):
    """Global print override - otomatik limiter"""
    _print_limiter.limited_print(*args, **kwargs)
# Reset fonksiyonu (gerektiğinde kullanılabilir)
def reset_print_limiter():
    """Print limiter sayacını sıfırlar"""
    _print_limiter.reset()
# ============================================================================
PAGE_WIDTH = 900
PAGE_HEIGHT = 1272
class NoScrollComboBox(QComboBox):
    """Fare tekerleği olayını yok sayan özel bir ComboBox sınıfı."""
    def wheelEvent(self, event):
        # Fare tekerleği döndürüldüğünde hiçbir şey yapma
        event.ignore()
class ConstraintDelegate(QStyledItemDelegate):
    def paint(self, painter, option, index):
        # 1. ÖNCE ARKA PLANI ÇİZ (Böylece yazı üstte kalır)
        constraint_type = index.data(Qt.ItemDataRole.UserRole)
        painter.save()
        if constraint_type == "unavailable":
            painter.fillRect(option.rect, self.parent().unavailability_color)
        elif constraint_type == "class_closed":
            painter.fillRect(option.rect, self.parent().class_constraint_color)
        elif constraint_type == "koordinatorluk":
            painter.fillRect(option.rect, self.parent().koordinatorluk_color)
        elif constraint_type == "staj_gunu":
            painter.fillRect(option.rect, self.parent().staj_gunu_color)
        painter.restore()
        # 2. SONRA STANDART İÇERİĞİ (YAZIYI) ÇİZ
        super().paint(painter, option, index)    
class LocationManagementDialog(QDialog):
    """Nöbet yerleri yönetim dialog'u"""
    def __init__(self, manager: DutyScheduleManager, parent=None):
        super().__init__(parent)
        self.manager = manager
        self.setWindowTitle("Nöbet Yerleri Yönetimi")
        self.setMinimumSize(600, 400)
        self.init_ui()
        # --- YENİ EKLENEN STİL BLOĞU ---
        if parent and hasattr(parent, 'visual_settings'):
            try:
                bg_color = parent.visual_settings.get('AppContainer', {}).get('MainWindow', {}).get('background-color', '#FFFFFF')
                label_color = parent.visual_settings.get('ProgramSayfasi', {}).get('PageTitle', {}).get('color', 'black')
                # QGroupBox stilini 'Kısıtlamalar' sekmesinden ödünç al
                group_style = parent.visual_settings.get('Kisitlamalar', {}).get('Labels', {}) 
                group_qss = f"""
                    QGroupBox {{ 
                        color: {group_style.get('color', 'black')}; 
                        font-weight: {group_style.get('font-weight', 'bold')}; 
                        border: 1px solid #ccc; 
                        border-radius: 5px; 
                        margin-top: 10px;
                    }} 
                    QGroupBox::title {{ subcontrol-origin: margin; left: 10px; padding: 0 3px 0 3px; }}
                """
                # Ana pencereye, etiketlere ve grup kutularına stil uygula
                self.setStyleSheet(f"QDialog {{ background-color: {bg_color}; }} QLabel {{ color: {label_color}; }} {group_qss}")
                # Butonları stilize et
                apply_styles_from_config(self.add_btn, {"base": "StandartButon.base", "renk_temasi": "Yesil"}, parent.visual_settings)
                apply_styles_from_config(self.close_btn, {"base": "StandartButon.base", "renk_temasi": "Gri"}, parent.visual_settings)
                # Tabloyu stilize et
                apply_styles_from_config(self.locations_table, ['Atamalar', 'DerseOgretmenAtama', 'TableWidget'], parent.visual_settings)
            except Exception as e:
                print(f"LocationManagementDialog stillenirken hata: {e}")
        # --- YENİ STİL BLOĞU SONU ---
    def init_ui(self):
        layout = QVBoxLayout()
        # Üst kısım: Yeni yer ekleme
        add_group = QGroupBox("Yeni Nöbet Yeri Ekle")
        add_layout = QHBoxLayout()
        add_layout.addWidget(QLabel("Yer Adı:"))
        self.name_input = QLineEdit()
        self.name_input.setPlaceholderText("Örn: Bahçe, 1. Kat, Bodrum")
        add_layout.addWidget(self.name_input)
        add_layout.addWidget(QLabel("Öğretmen Sayısı:"))
        self.teacher_count_spin = QSpinBox()
        self.teacher_count_spin.setMinimum(1)
        self.teacher_count_spin.setMaximum(10)
        self.teacher_count_spin.setValue(1)
        add_layout.addWidget(self.teacher_count_spin)
        self.add_btn = QPushButton("Ekle")
        self.add_btn.clicked.connect(self.add_location)
        add_layout.addWidget(self.add_btn)
        add_group.setLayout(add_layout)
        layout.addWidget(add_group)
        # Liste
        list_group = QGroupBox("Mevcut Nöbet Yerleri")
        list_layout = QVBoxLayout()
        self.locations_table = QTableWidget()
        self.locations_table.setColumnCount(4)
        self.locations_table.setHorizontalHeaderLabels([
            "Sıra", "Yer Adı", "Öğretmen Sayısı", "İşlemler"
        ])
        self.locations_table.horizontalHeader().setStretchLastSection(True)
        self.refresh_locations_table()
        list_layout.addWidget(self.locations_table)
        list_group.setLayout(list_layout)
        layout.addWidget(list_group)
        # Alt kısım: Butonlar
        btn_layout = QHBoxLayout()
        self.close_btn = QPushButton("Kapat") # <<< Değişkeni 'self.close_btn' yap
        self.close_btn.clicked.connect(self.accept)
        btn_layout.addStretch()
        btn_layout.addWidget(self.close_btn)
        layout.addLayout(btn_layout)
        self.setLayout(layout)
    # main.py -> LocationManagementDialog -> add_location
    def add_location(self):
        """Yeni nöbet yeri ekle"""
        name = self.name_input.text().strip()
        if not name:
            self.parent().show_themed_messagebox('warning', "Uyarı", "Lütfen yer adını girin!")
            return
        teacher_count = self.teacher_count_spin.value()
        self.manager.add_location(name, teacher_count)
        self.name_input.clear()
        self.refresh_locations_table()
        self.parent().show_themed_messagebox('information', "Başarılı", f"'{name}' eklendi!")
    def refresh_locations_table(self):
        """Tablo görünümünü yenile"""
        self.locations_table.setRowCount(len(self.manager.locations))
        for row, location in enumerate(sorted(self.manager.locations, key=lambda x: x.order)):
            # Sıra
            self.locations_table.setItem(row, 0, QTableWidgetItem(str(location.order + 1)))
            # Yer adı
            self.locations_table.setItem(row, 1, QTableWidgetItem(location.name))
            # Öğretmen sayısı
            self.locations_table.setItem(row, 2, QTableWidgetItem(str(location.teacher_count)))
            # Butonlar için bir widget ve yatay layout oluştur
            buttons_widget = QWidget()
            buttons_layout = QHBoxLayout(buttons_widget)
            buttons_layout.setContentsMargins(5, 0, 5, 0) # Hücreye sığdır
            buttons_layout.setSpacing(10)
            # Düzenle Butonu
            edit_btn = QPushButton("Düzenle")
            edit_btn.clicked.connect(lambda checked, loc=location: self._open_location_edit_dialog(loc))
            apply_styles_from_config(edit_btn, {"base": "StandartButon.base", "renk_temasi": "Mavi", "padding": "1px 8px"}, self.parent().visual_settings)
            # Sil Butonu
            delete_btn = QPushButton("Sil")
            delete_btn.clicked.connect(lambda checked, loc_id=location.id: self.delete_location(loc_id))
            apply_styles_from_config(delete_btn, {"base": "StandartButon.base", "renk_temasi": "Kirmizi", "padding": "1px 8px"}, self.parent().visual_settings)
            buttons_layout.addWidget(edit_btn)
            buttons_layout.addWidget(delete_btn)
            buttons_layout.addStretch()
            # Widget'ı hücreye ata
            self.locations_table.setCellWidget(row, 3, buttons_widget)
    def _open_location_edit_dialog(self, location: DutyLocation):
        """Nöbet yerini düzenlemek için küçük bir diyalog açar."""
        # 1. Diyalog ve Form Oluştur
        dialog = QDialog(self)
        dialog.setWindowTitle(f"'{location.name}' Düzenle")
        form = QFormLayout(dialog)
        # 2. Alanları Oluştur
        name_input = QLineEdit(location.name)
        count_spin = QSpinBox()
        count_spin.setMinimum(1)
        count_spin.setMaximum(10)
        count_spin.setValue(location.teacher_count)
        form.addRow("Yer Adı:", name_input)
        form.addRow("Öğretmen Sayısı:", count_spin)
        # 3. Butonları Oluştur
        btn_box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        btn_box.accepted.connect(dialog.accept)
        btn_box.rejected.connect(dialog.reject)
        form.addWidget(btn_box)
        # 4. Diyalogu Stilize Et (Ana pencereden kopyala)
        if self.parent() and hasattr(self.parent(), 'visual_settings'):
            vs = self.parent().visual_settings
            try:
                bg_color = vs.get('AppContainer', {}).get('MainWindow', {}).get('background-color', '#FFFFFF')
                dialog.setStyleSheet(f"QDialog {{ background-color: {bg_color}; }} QLabel {{ color: black; font-weight: bold; }}")
                apply_styles_from_config(name_input, ['LoginPanel', 'InputFields'], vs)
                apply_styles_from_config(count_spin, ['ProgramSayfasi', 'ComboBox'], vs)
                ok_btn = btn_box.button(QDialogButtonBox.StandardButton.Ok)
                cancel_btn = btn_box.button(QDialogButtonBox.StandardButton.Cancel)
                apply_styles_from_config(ok_btn, {"base": "StandartButon.base", "renk_temasi": "Mavi"}, vs)
                apply_styles_from_config(cancel_btn, {"base": "StandartButon.base", "renk_temasi": "Kirmizi"}, vs)
            except Exception as e:
                print(f"Location edit dialog stillenirken hata: {e}")
        # 5. Diyalogu Çalıştır ve Kaydet
        if dialog.exec() == QDialog.DialogCode.Accepted:
            new_name = name_input.text().strip()
            new_count = count_spin.value()
            if new_name:
                self.manager.update_location(location.id, new_name, new_count)
                self.refresh_locations_table() # Tabloyu yenile
    def delete_location(self, location_id: str):
        """Nöbet yeri sil"""
        # reply = QMessageBox.question(...) # <<< ESKİ
        reply = self.parent().show_themed_messagebox(
            'question',
            "Silme Onayı", 
            "Bu nöbet yerini silmek istediğinizden emin misiniz?",
            buttons=QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            default_button=QMessageBox.StandardButton.No
        ) # <<< YENİ
        if reply == QMessageBox.StandardButton.Yes:
            self.manager.remove_location(location_id)
            self.refresh_locations_table()
    def closeEvent(self, event):
        """Dialog kapatılırken widget'ı temizle"""
        self.deleteLater()
        super().closeEvent(event)
class ExcludedTeacherDialog(QDialog):
    """ Nöbet tutmayacak öğretmenleri seçmek için dialog. """
    def __init__(self, all_teachers: List[Ogretmen], excluded_ids: Set[int], parent=None):
        super().__init__(parent)
        self.setWindowTitle("Nöbet Tutmayacak Öğretmenleri Seç")
        self.setMinimumSize(400, 500)
        layout = QVBoxLayout(self)
        info_label = QLabel("Listeden nöbet TUTMAYACAK öğretmenleri işaretleyin:")
        layout.addWidget(info_label)
        self.list_widget = QListWidget()
        layout.addWidget(self.list_widget)
        # Öğretmenleri listeye checkbox olarak ekle
        sorted_teachers = sorted(all_teachers, key=lambda t: locale.strxfrm(t.ad_soyad))
        for teacher in sorted_teachers:
            item = QListWidgetItem(f"{teacher.ad_soyad} ({teacher.brans})")
            item.setData(Qt.ItemDataRole.UserRole, teacher.ogretmen_id)
            # Checkbox ekle ve durumunu ayarla
            item.setFlags(item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            if teacher.ogretmen_id in excluded_ids:
                item.setCheckState(Qt.CheckState.Checked)
            else:
                item.setCheckState(Qt.CheckState.Unchecked)
            self.list_widget.addItem(item)
        # Butonlar
        btn_box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        btn_box.accepted.connect(self.accept)
        btn_box.rejected.connect(self.reject)
        layout.addWidget(btn_box)
        if parent and hasattr(parent, 'visual_settings'):
            try:
                bg_color = parent.visual_settings.get('AppContainer', {}).get('MainWindow', {}).get('background-color', '#FFFFFF')
                label_color = parent.visual_settings.get('ProgramSayfasi', {}).get('PageTitle', {}).get('color', 'black')
                list_bg = parent.visual_settings.get('VeriYonetimi', {}).get('ListWidget', {}).get('background-color', 'white')
                list_fg = parent.visual_settings.get('VeriYonetimi', {}).get('ListWidget', {}).get('color', 'black')
                self.setStyleSheet(f"QDialog {{ background-color: {bg_color}; }} QLabel {{ color: {label_color}; font-weight: bold; }}")
                # Liste ve Butonlar
                self.list_widget.setStyleSheet(f"QListWidget {{ background-color: {list_bg}; color: {list_fg}; border: 1px solid #ccc; }}")
                ok_btn = btn_box.button(QDialogButtonBox.StandardButton.Ok)
                cancel_btn = btn_box.button(QDialogButtonBox.StandardButton.Cancel)
                apply_styles_from_config(ok_btn, {"base": "StandartButon.base", "renk_temasi": "Mavi"}, parent.visual_settings)
                apply_styles_from_config(cancel_btn, {"base": "StandartButon.base", "renk_temasi": "Kirmizi"}, parent.visual_settings)
            except Exception as e:
                print(f"ExcludedTeacherDialog stillenirken hata: {e}")
    def get_selected_ids(self) -> List[int]:
        """ İşaretlenmiş (Checked) öğretmenlerin ID'lerini döndürür. """
        selected_ids = []
        for i in range(self.list_widget.count()):
            item = self.list_widget.item(i)
            if item.checkState() == Qt.CheckState.Checked:
                selected_ids.append(item.data(Qt.ItemDataRole.UserRole))
        return selected_ids
    def closeEvent(self, event):
        """Dialog kapatılırken widget'ı temizle"""
        self.deleteLater()
        super().closeEvent(event)
class ScheduleGenerationDialog(QDialog):
    """Program oluşturma dialog'u"""
    def __init__(self, manager: DutyScheduleManager, parent=None):
        super().__init__(parent)
        self.manager = manager
        self.setWindowTitle("Nöbet Programı Oluştur")
        self.setMinimumSize(500, 300)
        self.init_ui()
        # --- YENİ EKLENEN STİL BLOĞU ---
        if parent and hasattr(parent, 'visual_settings'):
            try:
                bg_color = parent.visual_settings.get('AppContainer', {}).get('MainWindow', {}).get('background-color', '#FFFFFF')
                label_color = parent.visual_settings.get('ProgramSayfasi', {}).get('PageTitle', {}).get('color', 'black')
                self.setStyleSheet(f"QDialog {{ background-color: {bg_color}; }} QLabel {{ color: {label_color}; }}")
                # Combobox/Spinbox/DateEdit
                apply_styles_from_config(self.start_date_edit, ['ProgramSayfasi', 'ComboBox'], parent.visual_settings) # QDateEdit'e ComboBox stili
                apply_styles_from_config(self.period_combo, ['ProgramSayfasi', 'ComboBox'], parent.visual_settings)
                apply_styles_from_config(self.months_spin, ['ProgramSayfasi', 'ComboBox'], parent.visual_settings) # QSpinBox'a ComboBox stili
                # Butonlar
                ok_btn = self.btn_box.button(QDialogButtonBox.StandardButton.Ok)
                cancel_btn = self.btn_box.button(QDialogButtonBox.StandardButton.Cancel)
                apply_styles_from_config(ok_btn, {"base": "StandartButon.base", "renk_temasi": "Mavi"}, parent.visual_settings)
                apply_styles_from_config(cancel_btn, {"base": "StandartButon.base", "renk_temasi": "Kirmizi"}, parent.visual_settings)
            except Exception as e:
                print(f"ScheduleGenerationDialog stillenirken hata: {e}")
        # --- YENİ STİL BLOĞU SONU ---
    def init_ui(self):
        layout = QVBoxLayout()
        # Başlangıç tarihi
        date_layout = QHBoxLayout()
        date_layout.addWidget(QLabel("Başlangıç Tarihi:"))
        self.start_date_edit = QDateEdit()
        self.start_date_edit.setCalendarPopup(True)
        self.start_date_edit.setDate(QDate.currentDate())
        date_layout.addWidget(self.start_date_edit)
        layout.addLayout(date_layout)
        # Rotasyon periyodu
        period_layout = QHBoxLayout()
        period_layout.addWidget(QLabel("Rotasyon Periyodu:"))
        self.period_combo = QComboBox()
        self.period_combo.addItems(["Haftalık", "Aylık"])
        period_layout.addWidget(self.period_combo)
        layout.addLayout(period_layout)
        # Ay sayısı
        months_layout = QHBoxLayout()
        months_layout.addWidget(QLabel("Süre (Ay):"))
        self.months_spin = QSpinBox()
        self.months_spin.setMinimum(1)
        self.months_spin.setMaximum(12)
        self.months_spin.setValue(9)
        months_layout.addWidget(self.months_spin)
        layout.addLayout(months_layout)
        # Bilgi
        info_label = QLabel()
        total_teachers = self.manager.calculate_total_teachers_needed()
        available_teachers = len(self.manager.teachers)
        info_text = f"""
        <b>Özet:</b><br>
        • Toplam Nöbet Yeri: {len(self.manager.locations)}<br>
        • Gerekli Öğretmen: {total_teachers}<br>
        • Mevcut Öğretmen: {available_teachers}<br>
        """
        if available_teachers < total_teachers:
            info_text += f"<br><font color='red'>⚠ Yetersiz öğretmen! {total_teachers - available_teachers} öğretmen daha gerekli.</font>"
        else:
            info_text += "<br><font color='green'>✓ Yeterli öğretmen mevcut.</font>"
        info_label.setText(info_text)
        layout.addWidget(info_label)
        layout.addStretch()
        # Butonlar
        self.btn_box = QDialogButtonBox( # <<< Değişkeni 'self.btn_box' yap
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel
        )
        self.btn_box.accepted.connect(self.generate_schedule)
        self.btn_box.rejected.connect(self.reject)
        layout.addWidget(self.btn_box)
        self.setLayout(layout)
    def generate_schedule(self):
        """Programı oluştur"""
        try:
            # Parametreleri al
            start_date = self.start_date_edit.date().toPyDate()
            start_date = datetime(start_date.year, start_date.month, start_date.day)
            period_text = self.period_combo.currentText()
            self.manager.rotation_period = (RotationPeriod.WEEKLY if period_text == "Haftalık" 
                                          else RotationPeriod.MONTHLY)
            months = self.months_spin.value()
            # Programı oluştur
            schedules = self.manager.generate_school_year_schedule(start_date, months)
            #QMessageBox.information(
            self.parent().show_themed_messagebox(
                'information',
                "Başarılı", 
                f"{len(schedules)} periyotluk nöbet programı oluşturuldu!"
            )
            self.accept()
        except ValueError as e:
            # QMessageBox.warning(self, "Hata", str(e)) # <<< ESKİ
            self.parent().show_themed_messagebox('warning', "Hata", str(e)) # <<< YENİ
        except Exception as e:
            # QMessageBox.critical(self, "Hata", f"Program oluşturulurken hata: {str(e)}") # <<< ESKİ
            self.parent().show_themed_messagebox('critical', "Hata", f"Program oluşturulurken hata: {str(e)}") # <<< YENİ
    def closeEvent(self, event):
        """Dialog kapatılırken widget'ı temizle"""
        self.deleteLater()
        super().closeEvent(event)
# >>> Sürükle-bırak özellikli ana program çizelgesini oluşturur.
class ScheduleTableWidget(QTableWidget): 
    lessonMoved = pyqtSignal(int, int, int, int)
    def __init__(self, main_window=None):
        super().__init__()
        self.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.main_window = main_window
        self.setDragEnabled(True)
        self.setAcceptDrops(True)
        self.setDropIndicatorShown(True)
        self.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection) # <-- DEĞİŞTİRİLDİ
        self.setDragDropMode(QAbstractItemView.DragDropMode.DragDrop)
        self._drag_start_position = None
        self._dragged_items = []
        self.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.setDragDropMode(QAbstractItemView.DragDropMode.DragDrop)
        self._drag_start_position = None
    def contextMenuEvent(self, event):
        item = self.itemAt(event.pos())
        if not item or item.column() == 0 or not item.text():
            return
        menu = QMenu(self)
        move_action = menu.addAction(qta.icon('fa5s.arrows-alt'), " Dersi Taşı...")
        action = menu.exec(event.globalPos())
        if action == move_action:
            # Ana penceredeki yeni ve basit taşıma fonksiyonunu çağır
            self.main_window._open_move_lesson_dialog(self, item.row(), item.column())    
    def mousePressEvent(self, event):
        if event.button() == Qt.MouseButton.LeftButton:
            self._drag_start_position = event.position().toPoint()
        super().mousePressEvent(event)
    # main.py -> ScheduleTableWidget.mouseMoveEvent fonksiyonunu bununla DEĞİŞTİRİN
    def mouseMoveEvent(self, event):
        # Sadece sol tuş basılıysa ve sürükleme mesafesi aşıldıysa devam et
        if not (event.buttons() & Qt.MouseButton.LeftButton) or self._drag_start_position is None:
            super().mouseMoveEvent(event)
            return
        if (event.position().toPoint() - self._drag_start_position).manhattanLength() < QApplication.instance().startDragDistance():
            super().mouseMoveEvent(event)
            return
        selected_items = self.selectedItems() # Seçili öğeleri al
        self._dragged_items = [] # Her sürükleme başlangıcında listeyi temizle
        # --- YENİ MANTIK (CTRL İLE SEÇİM) ---
        valid_drag = False
        if len(selected_items) == 1:
            item = selected_items[0]
            # Tek hücre sürükleme koşulları (dolu, kilitli/kapalı değil)
            if item.text() and self.main_window and \
            item.background().color() not in [self.main_window.locked_lesson_color, self.main_window.class_constraint_color]:
                self._dragged_items.append({
                    "item": item,
                    "row": item.row(),
                    "col": item.column()
                })
                valid_drag = True
        elif len(selected_items) == 2:
            item1, item2 = selected_items[0], selected_items[1]
            # İki hücre sürükleme koşulları
            # 1. Aynı satırda mı?
            # 2. Yatay olarak bitişik mi? (Sütun farkı 1 mi?)
            # 3. Her ikisi de dolu mu?
            # 4. Kilitli/Kapalı değiller mi?
            # 5. (İsteğe bağlı ama önerilir) Aynı bloğa mı aitler (metin aynı mı?)
            if item1.row() == item2.row() and \
            abs(item1.column() - item2.column()) == 1 and \
            item1.column() != 0 and item2.column() != 0 and \
            item1.text() and item2.text() and \
            item1.background().color() not in [self.main_window.locked_lesson_color, self.main_window.class_constraint_color] and \
            item2.background().color() not in [self.main_window.locked_lesson_color, self.main_window.class_constraint_color] and \
            item1.text() == item2.text(): # Basit metin kontrolü
                # Önce gelen sütunu başa al
                first_item = item1 if item1.column() < item2.column() else item2
                second_item = item2 if first_item == item1 else item1
                self._dragged_items.append({
                    "item": first_item,
                    "row": first_item.row(),
                    "col": first_item.column()
                })
                self._dragged_items.append({
                    "item": second_item,
                    "row": second_item.row(),
                    "col": second_item.column()
                })
                valid_drag = True
                print("Blok sürükleme algılandı (Yatay).") # Hata ayıklama mesajı
        # --- YENİ MANTIK SONU ---
        if valid_drag:
            drag = QDrag(self)
            mime_data = QMimeData()
            mime_data.setText(f"Dragging {len(self._dragged_items)} items")
            drag.setMimeData(mime_data)
            drag.exec(Qt.DropAction.MoveAction)
            # Sürükleme bittikten sonra _dragged_items dropEvent'te veya mouseReleaseEvent'te temizlenecek
        else:
            # Geçerli bir sürükleme değilse (örn. 3 öğe seçili), normal mouseMove olayına devam et
            # Bu, normal metin seçimi gibi davranışlara izin verir.
            super().mouseMoveEvent(event)
            # Eğer sürükleme niyeti varsa ama geçerli değilse _drag_start_position'ı sıfırla
            if (event.buttons() & Qt.MouseButton.LeftButton):
                self._drag_start_position = None # Yanlışlıkla sürüklemeyi önlemek için
    def dragEnterEvent(self, event):
        if event.source() is self and event.mimeData().hasText(): event.acceptProposedAction()
    def dragMoveEvent(self, event): event.acceptProposedAction()
    def dropEvent(self, event):
        # Print limiter'ı sıfırla (her sürükle-bırak işlemi başında)
        reset_print_limiter()
        # Sürüklenen öğe(ler) var mı diye kontrol et
        if not self._dragged_items:
            event.ignore()
            return
        drop_pos = event.position().toPoint()
        target_row = self.rowAt(int(drop_pos.y()))
        target_col = self.columnAt(int(drop_pos.x()))
        # Geçersiz alanlara bırakmayı engelle
        if target_col == 0:
            event.ignore()
            self._dragged_items = [] # Temizle
            return
        # --- TAŞIMA MANTIĞI ---
        if len(self._dragged_items) == 1:
            # --- Tekil Taşıma ---
            source_info = self._dragged_items[0]
            source_row, source_col = source_info["row"], source_info["col"]
            # Aynı hücreye bırakmayı engelle
            if source_row == target_row and source_col == target_col:
                event.ignore()
            else:
                # MainWindow'daki TEKİL taşıma fonksiyonunu çağır (yeniden adlandırılmış hali)
                self.main_window._handle_single_drop(source_row, source_col, target_row, target_col)
                event.acceptProposedAction()
        elif len(self._dragged_items) == 2:
            # --- Blok Taşıma ---
            source_info1 = self._dragged_items[0] # Önceki saat (kaynak)
            source_info2 = self._dragged_items[1] # Sonraki saat (kaynak)
            # Blok taşıma sadece aynı gün içindeki bitişik saatlere yapılabilir.
            # Target_row aynı kalır, Target_col ise bloğun ilk (sol) sütunu olmalıdır.
            # Hedefteki iki parçanın koordinatlarını belirle (Target_col ile Target_col+1)
            target_col2 = target_col + 1
            # İkinci hedef tablo sınırları içinde mi?
            if not (0 < target_col2 < self.columnCount()):
                # QMessageBox.warning(self.main_window, "Geçersiz Hedef", "Bloğun ikinci parçası tablo dışına taşıyor.") # <<< ESKİ
                self.main_window.show_themed_messagebox('warning', "Geçersiz Hedef", "Bloğun ikinci parçası tablo dışına taşıyor.") # <<< YENİ
                event.ignore()
            # Kaynaktaki parçalar aynı hedefe gidiyorsa ve aynı zamanda orijinal konumlarıysa
            elif source_info1["row"] == target_row and source_info1["col"] == target_col and \
                source_info2["row"] == target_row and source_info2["col"] == target_col2:
                event.ignore()
            else:
                # MainWindow'daki BLOK taşıma fonksiyonunu çağır
                self.main_window._handle_block_drop(
                    source_info1["row"], source_info1["col"], # Kaynak 1
                    source_info2["row"], source_info2["col"], # Kaynak 2
                    target_row, target_col,                   # Hedef 1 (Bloğun başlangıcı)
                    target_row, target_col2                   # Hedef 2 (Bloğun sonu)
                )
                event.acceptProposedAction()
        # Sürükleme bittiği için listeyi temizle
        self._dragged_items = []
        self._drag_start_position = None # Başlangıç pozisyonunu da temizle
    def mouseReleaseEvent(self, event):
        # Eğer sol tuş bırakıldıysa ve hala sürüklenen öğe varsa (drop olmadıysa)
        if event.button() == Qt.MouseButton.LeftButton and self._dragged_items:
            self._dragged_items = [] # Listeyi temizle
            self._drag_start_position = None
        super().mouseReleaseEvent(event)
    def closeEvent(self, event):
        """Dialog kapatılırken widget'ı temizle"""
        self.deleteLater()
        super().closeEvent(event)
class TeacherSelectionDialog(QDialog):
    """
    (YENİ ÇİFT LİSTE ARAYÜZÜ)
    Bir nöbet görevine öğretmen atamak veya çıkarmak için kullanılır.
    Sol liste: Atanabilir (Havuz)
    Sağ liste: Atanmış (Görevli)
    """
    def __init__(self, available_teachers, current_ids, target_branch=None, parent=None):
        self.target_branch = target_branch  # Branşı sakla
        super().__init__(parent)
        self.target_branch = target_branch  # Branşı sakla
        self.setWindowTitle("Nöbetçi Öğretmenleri Yönet")
        self.setMinimumSize(600, 400)
        main_layout = QHBoxLayout()
        # Havuzdaki öğretmen ID'lerini ve mevcut ID'leri set'e al
        available_ids = {t.ogretmen_id for t in available_teachers}
        current_ids_set = set(current_ids)
        # Havuz listesi (Mevcut görevliler hariç)
        pool_teachers = [t for t in available_teachers if t.ogretmen_id not in current_ids_set]
        # Görevli listesi (ID listesine göre)
        # (Ana listede (available) olmayan ama görevli görünen bir ID varsa (örn: sonradan silinmiş)
        # bu kod o öğretmeni bulamaz, bu bir güvenlik önlemidir.)
        assigned_teachers = [t for t in available_teachers if t.ogretmen_id in current_ids_set]
        # 1. Sol Liste (Havuz)
        left_layout = QVBoxLayout()
        left_label = QLabel("Atanabilir Öğretmenler (Havuz)")
        self.pool_list_widget = QListWidget()
        self.pool_list_widget.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        # Havuzu branşa göre sırala
        if target_branch:
            t_branch_upper = target_branch.upper()
            pool_teachers.sort(key=lambda t: (
                0 if (t_branch_upper in t.brans.upper() or t.brans.upper() in t_branch_upper) else 1,
                locale.strxfrm(t.ad_soyad)
            ))
        else:
            pool_teachers.sort(key=lambda t: locale.strxfrm(t.ad_soyad))
        # Havuzu doldur
        for teacher in pool_teachers:
            item = QListWidgetItem(f"{teacher.ad_soyad} ({teacher.brans})")
            item.setData(Qt.ItemDataRole.UserRole, teacher.ogretmen_id)
            self.pool_list_widget.addItem(item)
        left_layout.addWidget(left_label)
        left_layout.addWidget(self.pool_list_widget)
        # 2. Orta Butonlar (Ekle / Çıkar)
        middle_layout = QVBoxLayout()
        middle_layout.addStretch()
        add_button = QPushButton(qta.icon('fa5s.arrow-right'), "")
        add_button.setToolTip("Seçili öğretmen(ler)i göreve ekle")
        add_button.clicked.connect(self._add_teachers)
        remove_button = QPushButton(qta.icon('fa5s.arrow-left'), "")
        remove_button.setToolTip("Seçili öğretmen(ler)i görevden çıkar")
        remove_button.clicked.connect(self._remove_teachers)
        middle_layout.addWidget(add_button)
        middle_layout.addWidget(remove_button)
        middle_layout.addStretch()
        # 3. Sağ Liste (Görevliler)
        right_layout = QVBoxLayout()
        right_label = QLabel("Görevli Öğretmenler")
        self.assigned_list_widget = QListWidget()
        self.assigned_list_widget.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        # Görevlileri doldur
        assigned_teachers.sort(key=lambda t: locale.strxfrm(t.ad_soyad))
        for teacher in assigned_teachers:
            item = QListWidgetItem(f"{teacher.ad_soyad} ({teacher.brans})")
            item.setData(Qt.ItemDataRole.UserRole, teacher.ogretmen_id)
            self.assigned_list_widget.addItem(item)
        right_layout.addWidget(right_label)
        right_layout.addWidget(self.assigned_list_widget)
        main_layout.addLayout(left_layout, 2)
        main_layout.addLayout(middle_layout, 1)
        main_layout.addLayout(right_layout, 2)
        # 4. Ana Butonlar (Kaydet / İptal)
        # (Bu kod bloğunu 'right_layout'un altına, 'main_layout'a eklemeden önce yerleştirin)
        # (Düzeltme: Ayrı bir QVBoxLayout'a alıp ana layout'a ekleyelim)
        dialog_layout = QVBoxLayout()
        dialog_layout.addLayout(main_layout) # Üstteki 3'lü layout'u ekle
        self.button_box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        self.button_box.button(QDialogButtonBox.StandardButton.Ok).setText("Kaydet")
        self.button_box.button(QDialogButtonBox.StandardButton.Cancel).setText("İptal")
        self.button_box.accepted.connect(self.accept)
        self.button_box.rejected.connect(self.reject)
        dialog_layout.addWidget(self.button_box)
        self.setLayout(dialog_layout) # Ana diyalog penceresine bu dikey layout'u ata
        # --- Stil Uygulaması ---
        if parent and hasattr(parent, 'visual_settings'):
            vs = parent.visual_settings
            try:
                bg_color = vs.get('AppContainer', {}).get('MainWindow', {}).get('background-color', '#FFFFFF')
                list_bg = vs.get('VeriYonetimi', {}).get('ListWidget', {}).get('background-color', 'white')
                list_fg = vs.get('VeriYonetimi', {}).get('ListWidget', {}).get('color', 'black')
                self.setStyleSheet(f"QDialog {{ background-color: {bg_color}; }} QLabel {{ color: black; font-weight: bold; }}")
                self.pool_list_widget.setStyleSheet(f"QListWidget {{ background-color: {list_bg}; color: {list_fg}; border: 1px solid #ccc; }}")
                self.assigned_list_widget.setStyleSheet(f"QListWidget {{ background-color: {list_bg}; color: {list_fg}; border: 1px solid #ccc; }}")
                # Buton stilleri
                apply_styles_from_config(add_button, {"base": "StandartButon.base", "renk_temasi": "Mavi"}, vs)
                apply_styles_from_config(remove_button, {"base": "StandartButon.base", "renk_temasi": "Kirmizi"}, vs)
                ok_btn = self.button_box.button(QDialogButtonBox.StandardButton.Ok)
                cancel_btn = self.button_box.button(QDialogButtonBox.StandardButton.Cancel)
                apply_styles_from_config(ok_btn, {"base": "StandartButon.base", "renk_temasi": "Yesil"}, vs)
                apply_styles_from_config(cancel_btn, {"base": "StandartButon.base", "renk_temasi": "Kirmizi"}, vs)
            except Exception as e:
                print(f"TeacherSelectionDialog stillenirken hata: {e}")
    def _move_items(self, source: QListWidget, dest: QListWidget):
        """Bir listeden seçili öğeleri alır ve diğerine taşır."""
        selected_items = source.selectedItems()
        if not selected_items:
            return
        for item in selected_items:
            # Öğeyi kaynaktan çıkar (bu, QListWidget'ı günceller)
            source.takeItem(source.row(item))
            # Öğeyi hedefe ekle
            dest.addItem(item)
        # Listeleri yeniden sırala (opsiyonel ama güzel görünür)
        self._sort_list_widget(self.pool_list_widget)
        self._sort_list_widget(self.assigned_list_widget)
    def _sort_list_widget(self, list_widget: QListWidget):
        """
        QListWidget'ı metne göre alfabetik olarak sıralar (NESNELERİ SİLMEDEN).
        (RuntimeError Düzeltmesi)
        """
        items = []
        # --- DÜZELTME: .clear() yerine .takeItem() kullan ---
        # 1. Tüm öğeleri listeden "al" (silmeden). 
        #    takeItem(0) her zaman ilk öğeyi alır ve listeden çıkarır.
        while list_widget.count() > 0:
            items.append(list_widget.takeItem(0))
        # 2. Python listesini alfabetik olarak sırala (Bu kod aynı)
        items.sort(key=lambda x: locale.strxfrm(x.text()))
        # 3. Öğeleri (artık boş olan) listeye geri ekle
        #    .clear() çağrılmadığı için nesneler hala hayatta.
        for item in items:
            list_widget.addItem(item)
    def _add_teachers(self):
        self._move_items(self.pool_list_widget, self.assigned_list_widget)
    def _remove_teachers(self):
        self._move_items(self.assigned_list_widget, self.pool_list_widget)
        # Branşa göre yeniden sırala
        if hasattr(self, 'target_branch') and self.target_branch:
            self._sort_pool_by_branch(self.target_branch)
    def _sort_pool_by_branch(self, target_branch):
        """
        Havuz listesini branşa göre yeniden sıralar.
        Hedef branş üstte, diğerleri alfabetik.
        """
        if not target_branch:
            return
        items = []
        while self.pool_list_widget.count() > 0:
            items.append(self.pool_list_widget.takeItem(0))
        # Branşa göre sırala
        t_branch_upper = target_branch.upper()
        items.sort(key=lambda item: (
            0 if t_branch_upper in item.text().upper() else 1,
            locale.strxfrm(item.text())
        ))
        for item in items:
            self.pool_list_widget.addItem(item)
    def get_selected_teacher_ids(self) -> List[int]:
        """ 'Görevli' listesindeki TÜM öğretmenlerin ID'lerini döndürür. """
        selected_ids = []
        for i in range(self.assigned_list_widget.count()):
            item = self.assigned_list_widget.item(i)
            selected_ids.append(item.data(Qt.ItemDataRole.UserRole))
        return selected_ids
    def closeEvent(self, event):
        """Dialog kapatılırken widget'ı temizle"""
        self.deleteLater()
        super().closeEvent(event)
class TeacherDialog(QDialog):
    def __init__(self, teacher=None, parent=None):
        super().__init__(parent)
        self.teacher = teacher
        self.setWindowTitle("Öğretmen Düzenle" if teacher else "Yeni Öğretmen Ekle")
        self.layout = QFormLayout(self)
        self.name_input = QLineEdit(teacher.ad_soyad if teacher else "")
        self.branch_input = QLineEdit(teacher.brans if teacher else "")
        self.unavailability_input = QLineEdit(teacher.musait_degil if teacher else "")
        self.unavailability_input.setPlaceholderText("Örn: 0:0,1;4:8,9 (Gün:Saat,Saat)")
        # *** YENİ: Nöbet Günü Seçimi ***
        self.duty_days_layout = QHBoxLayout()
        self.day_checkboxes: List[QCheckBox] = []
        days = ["Pzt", "Salı", "Çarş", "Perş", "Cuma"]
        # --- UYUM DÜZELTMESİ BURADA BAŞLIYOR ---
        allowed_days: Set[int] = set()
        if teacher:
            # Ogretmen nesnesinin kendi metodunu kullanarak günleri al
            allowed_days_result = teacher.get_allowed_duty_days()
            if allowed_days_result is not None:
                allowed_days = allowed_days_result
        # --- UYUM DÜZELTMESİ BİTİYOR ---
        for i, day_name in enumerate(days):
            checkbox = QCheckBox(day_name)
            # Eğer gün index'i izin verilen günler set'inde varsa işaretle
            if i in allowed_days:
                checkbox.setChecked(True)
            self.day_checkboxes.append(checkbox)
            self.duty_days_layout.addWidget(checkbox)
        self.duty_days_layout.addStretch() # Checkboxları sola yasla
        # *** YENİ SONU ***
        self.belletmen_checkbox = QCheckBox("Belletmenlik (Yurt Nöbeti) Görevi Var")
        if teacher and teacher.belletmen_mi == 1:
            self.belletmen_checkbox.setChecked(True)
        self.layout.addRow("Adı Soyadı:", self.name_input)
        self.layout.addRow("Branşı:", self.branch_input)
        self.layout.addRow("Müsait Değil (Saat):", self.unavailability_input)
        # <<< YENİ SATIR: Nöbet günleri layout'unu forma ekle >>>
        self.layout.addRow("Nöbet Günleri (Boş=Hepsi):", self.duty_days_layout)
        self.layout.addRow("Yurt Görevi:", self.belletmen_checkbox)
        # Tamam/İptal Butonları
        button_layout = QHBoxLayout()
        button_layout.addStretch()
        self.cancel_button = QPushButton("İptal")
        self.ok_button = QPushButton("Tamam")
        if parent and hasattr(parent, 'visual_settings'):
            apply_styles_from_config(self.cancel_button, {"base": "StandartButon.base", "renk_temasi": "Kirmizi"}, parent.visual_settings)
            apply_styles_from_config(self.ok_button, {"base": "StandartButon.base", "renk_temasi": "Yesil"}, parent.visual_settings)
        self.cancel_button.clicked.connect(self.reject)
        self.ok_button.clicked.connect(self.accept)
        button_layout.addWidget(self.ok_button)      # Tamam butonu sola alındı
        button_layout.addWidget(self.cancel_button)  # İptal butonu sağa alındı
        self.ok_button.setDefault(True)              # Enter tuşuna basınca 'Tamam' çalışır
        self.layout.addRow(button_layout)
        if parent and hasattr(parent, 'visual_settings'):
            try:
                # Arka planı ayarla
                bg_color = parent.visual_settings.get('AppContainer', {}).get('MainWindow', {}).get('background-color', '#FFFFFF')
                # Etiketler, Checkbox'lar ve Input'lar için stil
                self.setStyleSheet(f"""
                    QDialog {{ background-color: {bg_color}; }}
                    QLabel {{ color: black; font-weight: bold; }}
                    QCheckBox {{ color: black; font-weight: bold; }}
                    QLineEdit {{ 
                        background-color: white; 
                        color: black; 
                        border: 1px solid #ccc; 
                        padding: 4px;
                    }}
                    QSpinBox {{ 
                        background-color: white; 
                        color: black; 
                        border: 1px solid #ccc; 
                        padding: 4px;
                    }}
                """)
            except Exception as e:
                print(f"TeacherDialog stillenirken hata: {e}")
    def get_data(self):
        name = self.name_input.text().strip()
        branch = self.branch_input.text().strip()
        unavailability = self.unavailability_input.text().strip()
        selected_days = []
        for i, checkbox in enumerate(self.day_checkboxes):
            if checkbox.isChecked():
                selected_days.append(str(i))
        duty_days_str = ""
        if 0 < len(selected_days) < len(self.day_checkboxes):
             duty_days_str = ",".join(sorted(selected_days))
        belletmen_value = 1 if self.belletmen_checkbox.isChecked() else 0
        if name and branch:
            return {
                "name": name,
                "branch": branch,
                "unavailability": unavailability,
                "duty_days": duty_days_str,
                "belletmen_mi": belletmen_value,
                # Yeni öğretmen eklerken (self.teacher=None) boş string,
                # düzenlerken mevcut değeri döndürür.
                "koordinatorluk_saatleri": self.teacher.koordinatorluk_saatleri if self.teacher else ""
            }
        return None
    def closeEvent(self, event):
        """Dialog kapatılırken widget'ı temizle"""
        self.deleteLater()
        super().closeEvent(event)
class CourseDialog(QDialog):
    def __init__(self, course=None, parent=None):
        super().__init__(parent)
        self.course = course
        self.setWindowTitle("Ders Düzenle" if course else "Yeni Ders Ekle")
        self.layout = QFormLayout(self)
        # ... (Diğer inputlar aynı kalıyor: name, abbreviation, hours, branch...) ...
        self.name_input = QLineEdit(course.ders_adi if course else "")
        self.abbreviation_input = QLineEdit(course.kisaltma if course else "")
        self.hours_input = QSpinBox()
        self.hours_input.setRange(1, 40)
        self.hours_input.setValue(course.haftalik_saat if course else 2)
        self.hours_input.valueChanged.connect(self._suggest_block_format) # Otomatik öneri
        self.branch_input = QLineEdit(course.brans if course else "")
        self.is_kultur_checkbox = QCheckBox()
        if course: self.is_kultur_checkbox.setChecked(bool(course.kultur_dersi_mi))
        self.zorluk_spin = QSpinBox()
        self.zorluk_spin.setRange(1, 5)
        self.zorluk_spin.setValue(course.zorluk_seviyesi if course and hasattr(course, 'zorluk_seviyesi') else 1)
        self.classroom_type_selector = QComboBox()
        self.classroom_type_selector.addItem("[Normal Derslik]", "")
        # ... (Derslik tipi doldurma kodu aynı) ...
        current_type = course.gereken_derslik_tipi if course else ""
        self.classroom_type_selector.setCurrentText(current_type if current_type else "[Normal Derslik]")
        # --- YENİ: BLOK FORMATI GİRİŞİ ---
        self.block_format_input = QLineEdit(getattr(course, 'blok_formati', "") if course else "")
        self.block_format_input.setPlaceholderText("Örn: 2+2+1 (Boş bırakırsanız otomatik hesaplanır)")
        self.block_format_input.setToolTip("Dersin haftalık saatinin nasıl bölüneceğini belirtin (Örn: 2+2+1). Toplam saat ile eşleşmelidir.")
        # Forma eklemeler
        self.layout.addRow("Ders Adı:", self.name_input)
        self.layout.addRow("Kısaltması:", self.abbreviation_input)
        self.layout.addRow("Haftalık Saati:", self.hours_input)
        self.layout.addRow("Blok Formatı (Örn: 2+2):", self.block_format_input) # YENİ SATIR
        self.layout.addRow("Branşı:", self.branch_input)
        self.layout.addRow("Zorluk Seviyesi (1-5):", self.zorluk_spin)
        self.layout.addRow("Kültür Dersi mi?:", self.is_kultur_checkbox)
        self.layout.addRow("Gereken Derslik Tipi:", self.classroom_type_selector)
        # Butonlar (Aynı)
        button_layout = QHBoxLayout()
        button_layout.addStretch()
        self.cancel_button = QPushButton("İptal"); self.ok_button = QPushButton("Tamam")
        if parent and hasattr(parent, 'visual_settings'):
            apply_styles_from_config(self.cancel_button, {"base": "StandartButon.base", "renk_temasi": "Kirmizi"}, parent.visual_settings)
            apply_styles_from_config(self.ok_button, {"base": "StandartButon.base", "renk_temasi": "Yesil"}, parent.visual_settings)
        self.cancel_button.clicked.connect(self.reject); self.ok_button.clicked.connect(self.accept)
        button_layout.addWidget(self.ok_button); button_layout.addWidget(self.cancel_button)
        self.layout.addRow(button_layout)
        # Stil (Aynı)
        if parent and hasattr(parent, 'visual_settings'):
            try:
                bg_color = parent.visual_settings.get('AppContainer', {}).get('MainWindow', {}).get('background-color', '#FFFFFF')
                self.setStyleSheet(f"QDialog {{ background-color: {bg_color}; }} QLabel {{ color: black; font-weight: bold; }} QCheckBox {{ color: black; font-weight: bold; }} QLineEdit, QSpinBox {{ background-color: white; color: black; border: 1px solid #ccc; padding: 4px; }}")
            except Exception: pass
    def _suggest_block_format(self):
        """Saat değiştiğinde varsayılan blok formatını (2+2+...) önerir."""
        hours = self.hours_input.value()
        if hours <= 0: return
        # Eğer kullanıcı özel bir şey yazmamışsa öneri yap
        current_text = self.block_format_input.text().strip()
        if not current_text:
            parts = []
            rem = hours
            while rem > 0:
                if rem >= 2: parts.append("2"); rem -= 2
                else: parts.append("1"); rem -= 1
            self.block_format_input.setText("+".join(parts))
    def get_data(self):
        name = self.name_input.text().strip()
        abbreviation = self.abbreviation_input.text().strip()
        hours = self.hours_input.value()
        branch = self.branch_input.text().strip()
        is_kultur = 1 if self.is_kultur_checkbox.isChecked() else 0
        derslik_tipi = self.classroom_type_selector.currentData()
        zorluk = self.zorluk_spin.value()
        # Blok formatını al ve doğrula
        blok_fmt = self.block_format_input.text().strip()
        if not blok_fmt:
            # Boşsa otomatik oluştur
            parts = []; rem = hours
            while rem > 0:
                if rem >= 2: parts.append("2"); rem -= 2
                else: parts.append("1"); rem -= 1
            blok_fmt = "+".join(parts)
        # Format toplamı saati tutuyor mu kontrol et (Basit validasyon)
        try:
            total_block = sum(int(x) for x in blok_fmt.split("+") if x.isdigit())
            if total_block != hours:
                # Toplam tutmuyorsa, saati baz alıp otomatik düzelt (veya kullanıcıyı uyar)
                # Şimdilik otomatik düzeltiyoruz
                print(f"Uyarı: Blok toplamı ({total_block}) ders saatine ({hours}) uymuyor. Otomatik düzeltildi.")
                parts = []; rem = hours
                while rem > 0:
                    if rem >= 2: parts.append("2"); rem -= 2
                    else: parts.append("1"); rem -= 1
                blok_fmt = "+".join(parts)
        except:
             # Format hatalıysa varsayılan yap
             blok_fmt = str(hours)
        if name and abbreviation and branch and hours > 0:
            return {
                "name": name,
                "abbreviation": abbreviation,
                "hours": hours,
                "branch": branch,
                "is_kultur": is_kultur,
                "derslik_tipi": derslik_tipi,
                "blok_butunlugu_sart": 0, # Artık blok_formati kullanılıyor, bunu pasif bırakabiliriz
                "zorluk_seviyesi": zorluk,
                "blok_formati": blok_fmt # YENİ VERİ
            }
        return None
    def closeEvent(self, event):
        """Dialog kapatılırken widget'ı temizle"""
        self.deleteLater()
        super().closeEvent(event)
class ClassDialog(QDialog):
    def __init__(self, class_obj=None, parent=None):
        super().__init__(parent)
        self.class_obj = class_obj
        self.setWindowTitle("Sınıf Düzenle" if class_obj else "Yeni Sınıf Ekle")
        self.layout = QFormLayout(self)
        self.level_input = QSpinBox()
        self.level_input.setRange(1, 12)
        self.level_input.setValue(class_obj.seviye if class_obj else 9)
        self.branch_input = QLineEdit(class_obj.sube if class_obj else "")
        self.student_count_input = QSpinBox()
        self.student_count_input.setRange(1, 200) # Max 200 öğrenci
        # Modeldan (Aşama 1'de eklenen) öğrenci sayısını oku
        self.student_count_input.setValue(class_obj.ogrenci_sayisi if class_obj else 30)
        self.layout.addRow("Seviye:", self.level_input)
        self.layout.addRow("Şube:", self.branch_input)
        # Tamam/İptal Butonları
        button_layout = QHBoxLayout()
        button_layout.addStretch()
        self.cancel_button = QPushButton("İptal")
        self.ok_button = QPushButton("Tamam")
        if parent and hasattr(parent, 'visual_settings'):
            apply_styles_from_config(self.cancel_button, {"base": "StandartButon.base", "renk_temasi": "Kirmizi"}, parent.visual_settings)
            apply_styles_from_config(self.ok_button, {"base": "StandartButon.base", "renk_temasi": "Yesil"}, parent.visual_settings)
        self.cancel_button.clicked.connect(self.reject)
        self.ok_button.clicked.connect(self.accept)
        # Buton sırası ve Enter desteği
        button_layout.addWidget(self.ok_button)
        button_layout.addWidget(self.cancel_button)
        self.ok_button.setDefault(True)
        self.layout.addRow(button_layout)
        if parent and hasattr(parent, 'visual_settings'):
            try:
                # Arka planı ayarla
                bg_color = parent.visual_settings.get('AppContainer', {}).get('MainWindow', {}).get('background-color', '#FFFFFF')
                # Etiketler, Checkbox'lar ve Input'lar için stil
                self.setStyleSheet(f"""
                    QDialog {{ background-color: {bg_color}; }}
                    QLabel {{ color: black; font-weight: bold; }}
                    QCheckBox {{ color: black; font-weight: bold; }}
                    QLineEdit {{ 
                        background-color: white; 
                        color: black; 
                        border: 1px solid #ccc; 
                        padding: 4px;
                    }}
                    QSpinBox {{ 
                        background-color: white; 
                        color: black; 
                        border: 1px solid #ccc; 
                        padding: 4px;
                    }}
                """)
            except Exception as e:
                print(f"ClassDialog stillenirken hata: {e}")
    def get_data(self):
        level, branch = self.level_input.value(), self.branch_input.text().strip()
        student_count = self.student_count_input.value() # <<< YENİ SATIR
        if level > 0 and branch and student_count > 0: # <<< GÜNCELLENDİ
            # --- DÜZELTME: "staj_gunleri" anahtarını ekle ---
            return {
                "level": level, 
                "branch": branch,
                # Yeni sınıf eklerken (self.class_obj=None) boş string,
                # düzenlerken mevcut değeri döndürür.
                "staj_gunleri": self.class_obj.staj_gunleri if self.class_obj else "" ,
                "student_count": student_count # <<< YENİ SATIR
            }
            # --- DÜZELTME SONU ---
        return None
    def closeEvent(self, event):
        """Dialog kapatılırken widget'ı temizle"""
        self.deleteLater()
        super().closeEvent(event)
class AdminDialog(QDialog):
    def __init__(self, admin=None, parent=None):
        super().__init__(parent)
        self.admin = admin
        self.setWindowTitle("İdareci Düzenle" if admin else "Yeni İdareci Ekle")
        self.layout = QFormLayout(self)
        self.title_input = QLineEdit(admin.unvan if admin else "")
        self.name_input = QLineEdit(admin.ad_soyad if admin else "")
        self.layout.addRow("Unvanı:", self.title_input)
        self.layout.addRow("Adı Soyadı:", self.name_input)
        # Tamam/İptal Butonları
        button_layout = QHBoxLayout()
        button_layout.addStretch()
        self.cancel_button = QPushButton("İptal")
        self.ok_button = QPushButton("Tamam")
        if parent and hasattr(parent, 'visual_settings'):
            apply_styles_from_config(self.cancel_button, {"base": "StandartButon.base", "renk_temasi": "Kirmizi"}, parent.visual_settings)
            apply_styles_from_config(self.ok_button, {"base": "StandartButon.base", "renk_temasi": "Yesil"}, parent.visual_settings)
        self.cancel_button.clicked.connect(self.reject)
        self.ok_button.clicked.connect(self.accept)
        # Buton sırası ve Enter desteği ---
        button_layout.addWidget(self.ok_button)
        button_layout.addWidget(self.cancel_button)
        self.ok_button.setDefault(True)
        self.layout.addRow(button_layout)
        if parent and hasattr(parent, 'visual_settings'):
            try:
                # Arka planı ayarla
                bg_color = parent.visual_settings.get('AppContainer', {}).get('MainWindow', {}).get('background-color', '#FFFFFF')
                # Etiketler, Checkbox'lar ve Input'lar için stil
                self.setStyleSheet(f"""
                    QDialog {{ background-color: {bg_color}; }}
                    QLabel {{ color: black; font-weight: bold; }}
                    QLineEdit {{ 
                        background-color: white; 
                        color: black; 
                        border: 1px solid #ccc; 
                        padding: 4px;
                    }}
                """)
            except Exception as e:
                print(f"AdminDialog stillenirken hata: {e}")
    def get_data(self):
        title = self.title_input.text().strip()
        name = self.name_input.text().strip()
        if title and name:
            return {"title": title, "name": name}
        return None
    def closeEvent(self, event):
        """Dialog kapatılırken widget'ı temizle"""
        self.deleteLater()
        super().closeEvent(event)
class DerslikDialog(QDialog):
    def __init__(self, classroom=None, parent=None):
        super().__init__(parent)
        self.classroom = classroom
        self.setWindowTitle("Derslik Düzenle" if classroom else "Yeni Derslik Ekle")
        self.layout = QFormLayout(self)
        self.name_input = QLineEdit(classroom.derslik_adi if classroom else "")
        self.type_input = QLineEdit(classroom.derslik_tipi if classroom else "")
        self.type_input.setPlaceholderText("Örn: Atölye, Laboratuvar, Spor Salonu, Normal")
        self.capacity_input = QSpinBox()
        self.capacity_input.setRange(1, 100)
        self.capacity_input.setValue(classroom.kapasite if classroom else 30)
        self.layout.addRow("Derslik Adı/No:", self.name_input)
        self.layout.addRow("Derslik Tipi:", self.type_input)
        self.layout.addRow("Kapasite:", self.capacity_input)
        # Tamam/İptal Butonları
        button_layout = QHBoxLayout()
        button_layout.addStretch()
        self.cancel_button = QPushButton("İptal")
        self.ok_button = QPushButton("Tamam")
        if parent and hasattr(parent, 'visual_settings'):
            apply_styles_from_config(self.cancel_button, {"base": "StandartButon.base", "renk_temasi": "Kirmizi"}, parent.visual_settings)
            apply_styles_from_config(self.ok_button, {"base": "StandartButon.base", "renk_temasi": "Yesil"}, parent.visual_settings)
        self.cancel_button.clicked.connect(self.reject)
        self.ok_button.clicked.connect(self.accept)
        # Buton sırası ve Enter desteği ---
        button_layout.addWidget(self.ok_button)
        button_layout.addWidget(self.cancel_button)
        self.ok_button.setDefault(True)
        self.layout.addRow(button_layout)
        # Diğer diyaloglardan kopyalanan stil bloğu
        if parent and hasattr(parent, 'visual_settings'):
            try:
                bg_color = parent.visual_settings.get('AppContainer', {}).get('MainWindow', {}).get('background-color', '#FFFFFF')
                self.setStyleSheet(f"""
                    QDialog {{ background-color: {bg_color}; }}
                    QLabel {{ color: black; font-weight: bold; }}
                    QLineEdit {{ 
                        background-color: white; 
                        color: black; 
                        border: 1px solid #ccc; 
                        padding: 4px;
                    }}
                    QSpinBox {{ 
                        background-color: white; 
                        color: black; 
                        border: 1px solid #ccc; 
                        padding: 4px;
                    }}
                """)
            except Exception as e:
                print(f"DerslikDialog stillenirken hata: {e}")
    def get_data(self):
        name = self.name_input.text().strip()
        type_str = self.type_input.text().strip()
        capacity = self.capacity_input.value()
        if not type_str:
            type_str = "Normal" # Varsayılan tip
        if name and capacity > 0:
            return {"name": name, "capacity": capacity, "type": type_str}
        return None
    def closeEvent(self, event):
        """Dialog kapatılırken widget'ı temizle"""
        self.deleteLater()
        super().closeEvent(event)
class MoveLessonDialog(QDialog):
    """Bir dersi taşımak için yeni gün ve saat seçimi yaptıran diyalog."""
    def __init__(self, lesson_info, period_times_list, parent=None): # <<< YENİ ARGÜMAN: period_times_list
        super().__init__(parent)
        self.setWindowTitle("Dersi Taşı")
        layout = QFormLayout(self)
        info_label = QLabel(f"<b>{lesson_info['course_abbr']}</b> ({lesson_info['class_name']}) dersini taşıyorsunuz.")
        layout.addRow(info_label)
        self.day_selector = QComboBox()
        self.day_selector.addItems(["Pazartesi", "Salı", "Çarşamba", "Perşembe", "Cuma"])
        self.day_selector.setCurrentIndex(lesson_info['day'])
        layout.addRow("Yeni Gün:", self.day_selector)
        # Dinamik saat listesini kullan ---
        self.period_selector = QComboBox()
        # Sabit kodlanmış liste yerine, dışarıdan gelen 'period_times_list'i kullan
        saatler_metinleri = []
        for i, times in enumerate(period_times_list):
            start_time = times[0] if len(times) > 0 else "??:??"
            saatler_metinleri.append(f"{i+1}. Ders (Saat {start_time})")
        self.period_selector.addItems(saatler_metinleri)
        self.period_selector.setCurrentIndex(lesson_info['period'])
        layout.addRow("Yeni Saat:", self.period_selector)
        buttons = QHBoxLayout()
        self.ok_button = QPushButton("Taşı")
        self.cancel_button = QPushButton("İptal")
        if parent and hasattr(parent, 'visual_settings'):
            apply_styles_from_config(self.ok_button, {"base": "StandartButon.base", "renk_temasi": "Yesil"}, parent.visual_settings)
            apply_styles_from_config(self.cancel_button, {"base": "StandartButon.base", "renk_temasi": "Kirmizi"}, parent.visual_settings)
        # Bu butonu QDialogButtonBox kullanmadığımız için kendimiz sinyale bağlamalıyız
        self.ok_button.clicked.connect(self.accept)
        self.cancel_button.clicked.connect(self.reject) 
        buttons.addWidget(self.cancel_button)
        buttons.addWidget(self.ok_button)
        layout.addRow(buttons)
        layout.addLayout(buttons)
    def get_selected_slot(self):
        return self.day_selector.currentIndex(), self.period_selector.currentIndex()
    def closeEvent(self, event):
        """Dialog kapatılırken widget'ı temizle"""
        self.deleteLater()
        super().closeEvent(event)
class ValidationReportDialog(QDialog):
    """Hata raporlarını göstermek için kaydırılabilir bir diyalog penceresi."""
    def __init__(self, report_text, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Program Doğrulama Raporu")
        self.setMinimumSize(700, 450)
        layout = QVBoxLayout(self)
        scroll_area = QScrollArea(self)
        scroll_area.setWidgetResizable(True)
        # Etiketi oluştur ve kopyalanabilir yap
        report_label = QLabel(report_text)
        report_label.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        report_label.setWordWrap(True)
        report_label.setOpenExternalLinks(False)
        report_label.setAlignment(Qt.AlignmentFlag.AlignTop)
        scroll_area.setWidget(report_label)
        layout.addWidget(scroll_area)
        close_button = QPushButton("Kapat")
        close_button.clicked.connect(self.accept)
        layout.addWidget(close_button)
        if parent and hasattr(parent, 'visual_settings'):
            try:
                bg_color = parent.visual_settings.get('AppContainer', {}).get('MainWindow', {}).get('background-color', '#FFFFFF')
                label_color = parent.visual_settings.get('ProgramSayfasi', {}).get('PageTitle', {}).get('color', 'black')
                # QDialog'a ve içindeki tüm temel widget'lara açık rengi uygula
                self.setStyleSheet(f"""
                    QDialog {{ background-color: {bg_color}; }}
                    QScrollArea {{ background-color: {bg_color}; border: none; }}
                """)
                # Etiketin hem arkaplanını şeffaf yap hem de metin rengini (siyah) zorla
                report_label.setStyleSheet(f"""
                    QLabel {{ 
                        color: {label_color}; 
                        background-color: transparent; 
                    }}
                """)
                # Butonu stilize et
                apply_styles_from_config(close_button, {"base": "StandartButon.base", "renk_temasi": "Mavi"}, parent.visual_settings)
            except Exception as e:
                print(f"ValidationReportDialog stillenirken hata: {e}")
    def closeEvent(self, event):
        """Dialog kapatılırken widget'ı temizle"""
        self.deleteLater()
        super().closeEvent(event)
class ExamPlanResultDialog(QDialog):
    """
    Aşama 5: Kelebek Sınav Planı sonuçlarını gösteren,
    salonlara göre sekmeli (QTabWidget) diyalog penceresi.
    (v2 - Gerçek Öğrenci Verisi Kullanır)
    """
    def __init__(self, final_plan: Dict, parent=None):
        super().__init__(parent)
        self.final_plan = final_plan
        self.visual_settings = parent.visual_settings if parent and hasattr(parent, 'visual_settings') else {}
        self.setWindowTitle("Sınav Planlama Sonucu")
        self.setMinimumSize(800, 600)
        main_layout = QVBoxLayout(self)
        # 1. Sekme Alanı
        self.tab_widget = QTabWidget()
        apply_styles_from_config(self.tab_widget, ['AppContainer', 'TabWidget'], self.visual_settings)
        main_layout.addWidget(self.tab_widget, 1) # Esneyen alan
        # 2. Planı Sekmelere Doldur
        self._populate_tabs()
        # 3. Alt Butonlar
        button_layout = QHBoxLayout()
        self.excel_button = QPushButton(" Excel'e Aktar")
        apply_styles_from_config(self.excel_button, {"base": "StandartButon.base", "renk_temasi": "Yesil", "icon": "fa5s.file-excel"}, self.visual_settings)
        self.excel_button.clicked.connect(self._export_to_excel)
        self.print_button = QPushButton(" Yazdır")
        apply_styles_from_config(self.print_button, {"base": "StandartButon.base", "renk_temasi": "Gri", "icon": "fa5s.print"}, self.visual_settings)
        self.print_button.clicked.connect(self._print_plan)
        self.close_button = QPushButton(" Kapat")
        apply_styles_from_config(self.close_button, {"base": "StandartButon.base", "renk_temasi": "Kirmizi"}, self.visual_settings)
        self.close_button.clicked.connect(self.accept)
        button_layout.addWidget(self.excel_button)
        button_layout.addWidget(self.print_button)
        button_layout.addStretch()
        button_layout.addWidget(self.close_button)
        main_layout.addLayout(button_layout)
        # Ana diyalog penceresini stilize et
        try:
            bg_color = self.visual_settings.get('AppContainer', {}).get('MainWindow', {}).get('background-color', '#FFFFFF')
            self.setStyleSheet(f"QDialog {{ background-color: {bg_color}; }}")
        except Exception as e:
            print(f"ExamPlanResultDialog stillenirken hata: {e}")
    def _populate_tabs(self):
        """ final_plan verisini okur ve her salon için bir sekme oluşturur. """
        sorted_room_names = sorted(self.final_plan.keys(), key=locale.strxfrm)
        for room_name in sorted_room_names:
            data = self.final_plan[room_name]
            gozetmenler = data.get("gozetmenler", [])
            ogrenciler = data.get("ogrenciler", []) # Bu artık [(Ogrenci, SınıfAdı), ...]
            tab_content = QWidget()
            tab_layout = QVBoxLayout(tab_content)
            gozetmen_label = QLabel(f"<b>Gözetmenler:</b> {', '.join(gozetmenler)}")
            gozetmen_label.setStyleSheet("color: black; font-size: 11pt;")
            tab_layout.addWidget(gozetmen_label)
            table = QTableWidget()
            # YENİ SÜTUNLAR: Gerçek öğrenci bilgisi için
            table.setColumnCount(4)
            table.setHorizontalHeaderLabels(["Sıra No", "Sınıf", "Okul No", "Adı Soyadı"])
            table.setRowCount(len(ogrenciler))
            for row, (student, sinif_adi) in enumerate(ogrenciler):
                item_sira = QTableWidgetItem(str(row + 1))
                item_sinif = QTableWidgetItem(sinif_adi)
                item_ogrenci_no = QTableWidgetItem(student.ogrenci_no)
                item_ogrenci_ad = QTableWidgetItem(student.ad_soyad)
                table.setItem(row, 0, item_sira)
                table.setItem(row, 1, item_sinif)
                table.setItem(row, 2, item_ogrenci_no)
                table.setItem(row, 3, item_ogrenci_ad)
            table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents) # Sıra
            table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents) # Sınıf
            table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents) # Okul No
            table.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeMode.Stretch) # Ad Soyad
            table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
            apply_styles_from_config(table, ['Atamalar', 'DerseOgretmenAtama', 'TableWidget'], self.visual_settings)
            tab_layout.addWidget(table)
            self.tab_widget.addTab(tab_content, room_name)
    def _generate_scene_for_room(self, room_name, page_width, page_height):
        """
        (v3 - Gerçek Öğrenci Verisi)
        Yazdırma için tek bir salonun (sayfanın) QGraphicsScene'ini oluşturur.
        """
        scene = QGraphicsScene(0, 0, page_width, page_height)
        scene.setBackgroundBrush(QBrush(Qt.GlobalColor.white))
        scene.addRect(0, 0, page_width, page_height, QPen(Qt.GlobalColor.white))
        try:
            okul_adi_str = self.parent().visual_settings.get("OkulAdi", "OKUL ADI").upper()
            data = self.final_plan[room_name]
            gozetmenler = data.get("gozetmenler", [])
            ogrenciler = data.get("ogrenciler", []) # [(Ogrenci, SınıfAdı), ...]
            title_font = QFont("Arial", 14, QFont.Weight.Bold)
            subtitle_font = QFont("Arial", 12, QFont.Weight.Bold)
            header_font = QFont("Arial", 10, QFont.Weight.Bold)
            cell_font = QFont("Arial", 10)
            current_y = 40; margin_x = 50
            content_width = page_width - (2 * margin_x)
            # 1. Okul Adı
            title_item = scene.addText(okul_adi_str, title_font)
            title_item.setDefaultTextColor(Qt.GlobalColor.black)
            title_item.setTextWidth(content_width)
            title_item.setPos(margin_x, current_y)
            title_item.setHtml(f"<div style='text-align: center;'>{okul_adi_str}</div>")
            current_y += 40
            # 2. Salon Adı
            subtitle_item = scene.addText(f"SALON: {room_name}", subtitle_font)
            subtitle_item.setDefaultTextColor(Qt.GlobalColor.black)
            subtitle_item.setTextWidth(content_width)
            subtitle_item.setHtml(f"<div style='text-align: center;'>SALON: {room_name}</div>")
            subtitle_item.setPos(margin_x, current_y)
            current_y += 50
            # 3. Gözetmenler
            gozetmen_item = scene.addText(f"Gözetmenler: {', '.join(gozetmenler)}", header_font)
            gozetmen_item.setDefaultTextColor(Qt.GlobalColor.black)
            gozetmen_item.setPos(margin_x, current_y)
            current_y += 40
            # 4. Tablo Başlıkları (YENİ SÜTUNLAR)
            col1_x = margin_x + 10  # Sıra
            col2_x = margin_x + 80  # Sınıf
            col3_x = margin_x + 180 # Okul No
            col4_x = margin_x + 300 # Adı Soyadı
            header1 = scene.addText("Sıra No", header_font); header1.setDefaultTextColor(Qt.GlobalColor.black); header1.setPos(col1_x, current_y)
            header2 = scene.addText("Sınıf", header_font); header2.setDefaultTextColor(Qt.GlobalColor.black); header2.setPos(col2_x, current_y)
            header3 = scene.addText("Okul No", header_font); header3.setDefaultTextColor(Qt.GlobalColor.black); header3.setPos(col3_x, current_y)
            header4 = scene.addText("Adı Soyadı", header_font); header4.setDefaultTextColor(Qt.GlobalColor.black); header4.setPos(col4_x, current_y)
            current_y += 15
            scene.addLine(margin_x, current_y, page_width - margin_x, current_y, QPen(Qt.GlobalColor.black))
            current_y += 15
            # 5. Öğrenci Listesi (YENİ VERİ)
            row_height = 25
            for row, (student, sinif_adi) in enumerate(ogrenciler):
                if current_y > page_height - (margin_x * 2): # Sayfa sonu
                    break 
                item1 = scene.addText(str(row + 1), cell_font); item1.setDefaultTextColor(Qt.GlobalColor.black); item1.setPos(col1_x, current_y)
                item2 = scene.addText(sinif_adi, cell_font); item2.setDefaultTextColor(Qt.GlobalColor.black); item2.setPos(col2_x, current_y)
                item3 = scene.addText(student.ogrenci_no, cell_font); item3.setDefaultTextColor(Qt.GlobalColor.black); item3.setPos(col3_x, current_y)
                item4 = scene.addText(student.ad_soyad, cell_font); item4.setDefaultTextColor(Qt.GlobalColor.black); item4.setPos(col4_x, current_y)
                current_y += row_height
        except Exception as e:
            print(f"HATA: Sınav planı sahnesi oluşturulurken: {e}")
            import traceback
            traceback.print_exc()
        return scene
    def _export_to_excel(self):
        """ (v2 - Gerçek Öğrenci Verisi) Excel'e aktarır. """
        timestamp = datetime.now().strftime("%Y%m%d")
        default_filename = resource_path(f"Kelebek_Sinav_Plani_{timestamp}.xlsx")
        save_path, _ = QFileDialog.getSaveFileName(self.parent(), "Excel Dosyasını Kaydet", default_filename, "Excel Dosyaları (*.xlsx)")
        if not save_path: return
        try:
            wb = Workbook()
            wb.remove(wb.active)
            header_font = Font(bold=True, name='Calibri', size=12)
            cell_font = Font(name='Calibri', size=11)
            thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
            sorted_room_names = sorted(self.final_plan.keys(), key=locale.strxfrm)
            for room_name in sorted_room_names:
                safe_sheet_title = room_name.replace("/", "-").replace("\\", "-")
                # Ayrıca Excel sayfa adları 31 karakterden uzun olamaz.
                if len(safe_sheet_title) > 31:
                    safe_sheet_title = safe_sheet_title[:31]
                ws = wb.create_sheet(title=safe_sheet_title)
                data = self.final_plan[room_name]
                ws['A1'] = "Gözetmenler:"; ws['A1'].font = header_font
                ws['B1'] = ", ".join(data.get("gozetmenler", [])); ws['B1'].font = cell_font
                ws['A3'] = "Oturma Listesi"; ws['A3'].font = header_font
                ws.merge_cells('A3:D3') # <<< 4 SÜTUN
                headers = ["Sıra No", "Sınıf", "Okul No", "Adı Soyadı"] # <<< YENİ SÜTUNLAR
                ws.append(headers) # 4. satıra ekler
                for row_idx, (student, sinif_adi) in enumerate(data.get("ogrenciler", []), 5):
                    ws.cell(row=row_idx, column=1, value=row_idx - 4)
                    ws.cell(row=row_idx, column=2, value=sinif_adi)
                    ws.cell(row=row_idx, column=3, value=student.ogrenci_no)
                    ws.cell(row=row_idx, column=4, value=student.ad_soyad)
                for row in ws.iter_rows(min_row=4, max_row=ws.max_row, min_col=1, max_col=4): # <<< 4 SÜTUN
                    for cell in row:
                        cell.font = header_font if cell.row == 4 else cell_font
                        cell.border = thin_border
                ws.column_dimensions['A'].width = 10
                ws.column_dimensions['B'].width = 15
                ws.column_dimensions['C'].width = 15
                ws.column_dimensions['D'].width = 30 # Ad Soyad
            wb.save(save_path)
            self.parent().show_themed_messagebox('information', "Başarılı", "Sınav planı başarıyla Excel'e aktarıldı.", informative_text=save_path)
        except ImportError:
             self.parent().show_themed_messagebox('critical', "Eksik Kütüphane", "Excel'e aktarmak için 'openpyxl' kütüphanesi gereklidir.")
        except PermissionError:
             self.parent().show_themed_messagebox('critical', "Erişim Hatası", f"Dosya kaydedilemedi.\n'{os.path.basename(save_path)}' dosyası başka bir programda açık olabilir.")
        except Exception as e:
            self.parent().show_themed_messagebox('critical', "Excel Aktarma Hatası", "Excel dosyası oluşturulurken beklenmedik bir hata oluştu:", informative_text=str(e))
    def _print_plan(self):
        """ (v2 - Gerçek Öğrenci Verisi) Tüm salon listelerini yazdırır. """
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        page_size = QPageSize(QPageSize.PageSizeId.A4)
        printer.setPageSize(page_size)
        printer.setPageOrientation(QPageLayout.Orientation.Portrait)
        margin_mm = 10
        printer.setPageMargins(QMarginsF(margin_mm, margin_mm, margin_mm, margin_mm), QPageLayout.Unit.Millimeter)
        preview_dialog = QPrintPreviewDialog(printer, self)
        def paint_requested_handler(p):
            painter = QPainter()
            if not painter.begin(p): return
            try:
                PAGE_WIDTH = self.parent().PAGE_WIDTH
                PAGE_HEIGHT = self.parent().PAGE_HEIGHT
                sorted_room_names = sorted(self.final_plan.keys(), key=locale.strxfrm)
                for i, room_name in enumerate(sorted_room_names):
                    if i > 0: p.newPage()
                    scene = self._generate_scene_for_room(room_name, PAGE_WIDTH, PAGE_HEIGHT)
                    target_rect = p.pageRect(QPrinter.Unit.Point)
                    source_rect = scene.sceneRect()
                    if source_rect.width() <= 0 or source_rect.height() <= 0: continue
                    # Sahneyi sayfaya sığdır (en/boy oranını koruyarak)
                    #x_scale = target_rect.width() / source_rect.width()
                    #y_scale = target_rect.height() / source_rect.height()
                    #scale_factor = min(x_scale, y_scale)
                    #target_x = (target_rect.width() - source_rect.width() * scale_factor) / 2.0
                    #target_y = (target_rect.height() - source_rect.height() * scale_factor) / 2.0
                    # YATAY ORTALA (GENİŞLİĞE SIĞDIR) VE ÜSTE YASLA
                    x_scale = target_rect.width() / source_rect.width()
                    scale_factor = x_scale * 1.7
                    target_x = (target_rect.width() - source_rect.width() * scale_factor) / 2.0
                    target_y = 0.0 # Üste yasla
                    painter.save()
                    painter.translate(target_rect.left(), target_rect.top())
                    painter.translate(target_x, target_y)
                    painter.scale(scale_factor, scale_factor)
                    scene.render(painter) 
                    painter.restore()
            except Exception as e:
                print(f"HATA: Sınav planı yazdırılırken: {e}")
                import traceback
                traceback.print_exc()
            finally:
                if painter.isActive():
                    painter.end()
        preview_dialog.paintRequested.connect(paint_requested_handler)
        preview_dialog.setWindowState(Qt.WindowState.WindowMaximized)
        preview_dialog.exec()
    def closeEvent(self, event):
        """Dialog kapatılırken widget'ı temizle"""
        self.deleteLater()
        super().closeEvent(event)
class LessonEditDialog(QDialog):
    def __init__(self, lesson_info, all_classes, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Dersi Düzenle / Sınıf Değiştir")
        layout = QFormLayout(self)
        # Bilgi etiketleri (değiştirilemez)
        self.ders_label = QLabel(f"<b>{lesson_info['course_name']}</b> ({lesson_info['course_abbr']})")
        self.ogretmen_label = QLabel(f"<i>{lesson_info['teacher_name']}</i>")
        # Yeni sınıfı seçmek için ComboBox
        self.class_selector = QComboBox()
        current_class_index = 0
        for i, class_obj in enumerate(all_classes):
            self.class_selector.addItem(str(class_obj), class_obj.sinif_id)
            if class_obj.sinif_id == lesson_info['class_id']:
                current_class_index = i
        self.class_selector.setCurrentIndex(current_class_index)
        layout.addRow("Ders:", self.ders_label)
        layout.addRow("Öğretmen:", self.ogretmen_label)
        layout.addRow("<b>Yeni Sınıf:</b>", self.class_selector)
        # Butonlar
        buttons = QHBoxLayout()
        self.ok_button = QPushButton("Sınıfı Değiştir")
        self.cancel_button = QPushButton("İptal")
        if parent and hasattr(parent, 'visual_settings'):
            apply_styles_from_config(self.ok_button, {"base": "StandartButon.base", "renk_temasi": "Yesil"}, parent.visual_settings)
            apply_styles_from_config(self.cancel_button, {"base": "StandartButon.base", "renk_temasi": "Kirmizi"}, parent.visual_settings)
        self.ok_button.clicked.connect(self.accept)
        self.cancel_button.clicked.connect(self.reject)
        buttons.addWidget(self.cancel_button)
        buttons.addWidget(self.ok_button)
        layout.addRow(buttons)
    def get_selected_class_id(self):
        return self.class_selector.currentData()
    def closeEvent(self, event):
        """Dialog kapatılırken widget'ı temizle"""
        self.deleteLater()
        super().closeEvent(event)
def apply_styles_from_config(widget, config_path, config_data):
    style_dict = config_data
    if isinstance(config_path, dict):
        style_dict = config_path
    else:
        for key in config_path:
            style_dict = style_dict.get(key, {})
    if not style_dict: return
    final_styles = {}
    if 'base' in style_dict:
        base_path = style_dict['base'].split('.')
        base_style_dict = config_data
        for key in base_path:
            base_style_dict = base_style_dict.get(key, {})
        final_styles.update(base_style_dict)
    if 'renk_temasi' in style_dict:
        theme_name = style_dict['renk_temasi']
        theme_styles = config_data.get("StandartButon", {}).get("renkler", {}).get(theme_name, {})
        final_styles.update(theme_styles)
    final_styles.update(style_dict)
    font = widget.font()
    if 'font-family' in final_styles: font.setFamily(final_styles['font-family'])
    if 'font-size' in final_styles:
        size_str = str(final_styles['font-size'])
        try:
            font_size_val = int(''.join(filter(str.isdigit, size_str)))
            if font_size_val > 0: font.setPointSize(font_size_val)
        except ValueError: pass
    widget.setFont(font)
    if 'fixed-size' in final_styles: widget.setFixedSize(final_styles['fixed-size'][0], final_styles['fixed-size'][1])
    if 'icon-size' in final_styles and isinstance(widget, (QPushButton, QToolButton)): widget.setIconSize(QSize(final_styles['icon-size'][0], final_styles['icon-size'][1]))
    if isinstance(widget, (QPushButton, QToolButton)):
        if 'label' in final_styles: widget.setText(final_styles['label'])
        if 'icon' in final_styles and final_styles['icon']: widget.setIcon(qta.icon(final_styles['icon']))
        if 'tooltip' in final_styles: widget.setToolTip(final_styles['tooltip'])
    if 'shadow' in final_styles:
        shadow_config = final_styles['shadow']
        shadow_effect = QGraphicsDropShadowEffect()
        shadow_effect.setBlurRadius(shadow_config.get('blur', 10))
        shadow_effect.setColor(QColor(shadow_config.get('color', 'rgba(0,0,0,80)')))
        shadow_effect.setOffset(QPointF(shadow_config.get('offset-x', 5), shadow_config.get('offset-y', 5)))
        widget.setGraphicsEffect(shadow_effect)
    stylesheet_parts = []
    widget_class = widget.metaObject().className()
    if not widget.objectName():
        import uuid
        widget.setObjectName(f"id_{uuid.uuid4().hex}")
    selector = f"{widget_class}#{widget.objectName()}"
    base_props, hover_props, pressed_props = {}, {}, {}
    non_qss_keys = ['_aciklama', 'base', 'renk_temasi', 'font-family', 'font-size', 
                'fixed-size', 'icon-size', 'label', 'icon', 'tooltip', 'shadow', 'sub-controls']
    for key, value in final_styles.items():
        if key in non_qss_keys: continue
        if key == 'radius': key = 'border-radius'
        if key.endswith('-hover'):
            hover_props[key.replace('-hover', '')] = value
        elif key.endswith('-pressed'):
            pressed_props[key.replace('-pressed', '')] = value
        else:
            base_props[key] = value
    def props_to_str(props):
        prop_list = []
        for k, v in props.items():
            css_key = k.replace('_', '-')
            if css_key in ['padding', 'border-radius', 'border-top-left-radius', 'border-top-right-radius'] and isinstance(v, int):
                v = f"{v}px"
            prop_list.append(f"{css_key}: {v};")
        return " ".join(prop_list)
    if base_props: stylesheet_parts.append(f"{selector} {{ {props_to_str(base_props)} }}")
    if hover_props: stylesheet_parts.append(f"{selector}:hover {{ {props_to_str(hover_props)} }}")
    if pressed_props: stylesheet_parts.append(f"{selector}:pressed {{ {props_to_str(pressed_props)} }}")
    if 'sub-controls' in final_styles:
        for sub_control, properties in final_styles['sub-controls'].items():
            clean_properties = {k: v for k,v in properties.items() if not k.startswith('_')}
            selector = sub_control
            if sub_control.startswith("::"):
                selector = widget_class + sub_control
            stylesheet_parts.append(f"{selector} {{ {props_to_str(clean_properties)} }}")
    final_stylesheet = " ".join(stylesheet_parts)
    if final_stylesheet:
        widget.setStyleSheet(final_stylesheet)
class LoginDialog(QDialog):
    """ Kullanıcı adı ve şifre soran giriş penceresi. """
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("DEŞTO Soft Giriş")
        self.setModal(True) # Arka plana tıklamayı engelle
        self.setMinimumWidth(300)
        layout = QVBoxLayout(self)
        form_layout = QFormLayout()
        self.username_input = QLineEdit()
        self.username_input.setPlaceholderText("Kullanıcı Adı")
        form_layout.addRow("Kullanıcı Adı:", self.username_input)
        self.password_input = QLineEdit()
        self.password_input.setPlaceholderText("Şifre")
        self.password_input.setEchoMode(QLineEdit.EchoMode.Password) # Şifreyi gizle
        form_layout.addRow("Şifre:", self.password_input)
        layout.addLayout(form_layout)
        # Hata mesajı için etiket (başlangıçta gizli)
        self.error_label = QLabel("")
        self.error_label.setStyleSheet("color: red;")
        self.error_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.error_label.hide()
        layout.addWidget(self.error_label)
        # Giriş ve İptal Butonları
        button_box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        button_box.button(QDialogButtonBox.StandardButton.Ok).setText("Giriş Yap")
        button_box.button(QDialogButtonBox.StandardButton.Cancel).setText("İptal")
        button_box.accepted.connect(self.accept) # Ok'a basılınca accept sinyali
        button_box.rejected.connect(self.reject) # Cancel'a basılınca reject sinyali
        layout.addWidget(button_box)
        # İlk açıldığında kullanıcı adı alanına odaklan
        self.username_input.setFocus()
    def get_credentials(self) -> Tuple[str, str]:
        """ Girilen kullanıcı adı ve şifreyi döndürür. """
        return self.username_input.text().strip(), self.password_input.text()
    def show_error(self, message: str):
        """ Hata mesajını gösterir. """
        self.error_label.setText(message)
        self.error_label.show()
    def clear_error(self):
        """ Hata mesajını temizler. """
        self.error_label.clear()
        self.error_label.hide()
    def closeEvent(self, event):
        """Dialog kapatılırken widget'ı temizle"""
        self.deleteLater()
        super().closeEvent(event)
class UserDialog(QDialog):
    """ Yeni kullanıcı eklemek için dialog. """
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Yeni Kullanıcı Ekle")
        layout = QFormLayout(self)
        self.username_input = QLineEdit()
        self.password_input = QLineEdit()
        self.password_input.setEchoMode(QLineEdit.EchoMode.Password)
        self.confirm_password_input = QLineEdit()
        self.confirm_password_input.setEchoMode(QLineEdit.EchoMode.Password)
        layout.addRow("Kullanıcı Adı:", self.username_input)
        layout.addRow("Şifre:", self.password_input)
        layout.addRow("Şifre Tekrar:", self.confirm_password_input)
        self.error_label = QLabel("")
        self.error_label.setStyleSheet("color: red;")
        layout.addRow(self.error_label)
        self.error_label.hide()
        button_box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        button_box.accepted.connect(self.accept)
        button_box.rejected.connect(self.reject)
        layout.addWidget(button_box)
        if parent and hasattr(parent, 'visual_settings'):
            try:
                # Arka planı ayarla
                bg_color = parent.visual_settings.get('AppContainer', {}).get('MainWindow', {}).get('background-color', '#FFFFFF') # Beyaz varsayılan
                # Etiketler, Checkbox'lar ve Input'lar için stil
                self.setStyleSheet(f"""
                    QDialog {{ background-color: {bg_color}; }}
                    QLabel {{ color: black; font-weight: bold; }}
                    QLineEdit {{ 
                        background-color: white; 
                        color: black; 
                        border: 1px solid #ccc; 
                        padding: 4px;
                    }}
                """)
                # Butonları stilize et (Mavi ve Kırmızı)
                ok_btn = button_box.button(QDialogButtonBox.StandardButton.Ok)
                cancel_btn = button_box.button(QDialogButtonBox.StandardButton.Cancel)
                apply_styles_from_config(ok_btn, {"base": "StandartButon.base", "renk_temasi": "Mavi"}, parent.visual_settings)
                apply_styles_from_config(cancel_btn, {"base": "StandartButon.base", "renk_temasi": "Kirmizi"}, parent.visual_settings)
            except Exception as e:
                print(f"UserDialog stillenirken hata: {e}")
    def get_data(self) -> Optional[Dict[str, str]]:
        username = self.username_input.text().strip()
        password = self.password_input.text()
        confirm = self.confirm_password_input.text()
        self.error_label.hide()
        if not username or not password:
            self.show_error("Kullanıcı adı ve şifre boş olamaz.")
            return None
        if password != confirm:
            self.show_error("Şifreler eşleşmiyor.")
            return None
        # İsteğe bağlı: Şifre karmaşıklığı kontrolü eklenebilir
        # if len(password) < 6:
        #    self.show_error("Şifre en az 6 karakter olmalı.")
        #    return None
        return {"username": username, "password": password}
    def show_error(self, msg):
        self.error_label.setText(msg); self.error_label.show()
    def closeEvent(self, event):
        """Dialog kapatılırken widget'ı temizle"""
        self.deleteLater()
        super().closeEvent(event)
class ClickableIcon(QLabel):
    """
    Kendi parlama, büyüme ve tıklama olaylarını yöneten özel QLabel sınıfı.
    """
    # Sinyal, tıklandığında index'i gönderecek
    clicked = pyqtSignal(int)
    def __init__(self, parent_widget, parent_window, index, pixmap):
        super().__init__(parent_widget)
        self.parent_window = parent_window
        self.menu_index = index
        self.original_pixmap = pixmap
        self.original_geometry = QRect() # Orijinal konumu saklamak için
        # Büyüme ve parlama miktarları
        self.grow_amount = 6 # Büyüme miktarı (piksel)
        self.blur_radius = 25
        self.glow_color = QColor(255, 255, 180, 200) # Sarımsı parlama
        self.setPixmap(self.original_pixmap)
        self.setScaledContents(False) # Pixmap'in manuel ölçeklenmesini engelle
    def setOriginalGeometry(self, rect):
        """İkonun orijinal konumunu ve boyutunu ayarlar."""
        self.original_geometry = rect
        self.setGeometry(rect)
    def enterEvent(self, event: QEvent):
        """Fare ikonun üzerine geldiğinde tetiklenir."""
        # 1. Parlama efekti ekle
        shadow = QGraphicsDropShadowEffect(self)
        shadow.setBlurRadius(self.blur_radius)
        shadow.setColor(self.glow_color)
        shadow.setOffset(0, 0)
        self.setGraphicsEffect(shadow)
        # 2. Büyütme efekti uygula (merkezi koruyarak)
        orig_rect = self.original_geometry
        new_width = orig_rect.width() + self.grow_amount
        new_height = orig_rect.height() + self.grow_amount
        new_x = orig_rect.x() - self.grow_amount // 2
        new_y = orig_rect.y() - self.grow_amount // 2
        self.setGeometry(new_x, new_y, new_width, new_height)
        self.raise_() # Diğerlerinin üzerine çık
        event.accept()
    def leaveEvent(self, event: QEvent):
        """Fare ikonun üzerinden çekildiğinde tetiklenir."""
        # 1. Efekti kaldır
        self.setGraphicsEffect(None)
        # 2. Orijinal geometriyi geri yükle
        if not self.original_geometry.isNull():
            self.setGeometry(self.original_geometry)
        event.accept()
    def mousePressEvent(self, event: QEvent):
        """İkona tıklandığında tetiklenir."""
        if event.button() == Qt.MouseButton.LeftButton:
            print(f"İkon tıklandı (Yeni Sınıf): {self.objectName()} (Index: {self.menu_index})")
            # Tıklama sinyalini yay
            self.clicked.emit(self.menu_index)
            # Tıklama işlemini doğrudan burada da yapabiliriz
            if self.menu_index == -1:
                if "YEDEKLE" in self.objectName() or "_-1" in self.objectName():
                    print("Yedekleme işlemi çağrılıyor...")
                    self.parent_window._backup_data()
                else:
                    print(f"Uyarı: Index -1 olan bilinmeyen ikon tıklandı: {self.objectName()}")
            elif self.menu_index >= 0:
                self.parent_window.go_to_tab(self.menu_index)
            else:
                print(f"Uyarı: Geçersiz negatif menu_index: {self.menu_index}")
            event.accept()
    def closeEvent(self, event):
        """Dialog kapatılırken widget'ı temizle"""
        self.deleteLater()
        super().closeEvent(event)
class ChangePasswordDialog(QDialog):
    """ Mevcut kullanıcının şifresini değiştirmek için dialog. """
    def __init__(self, username, parent=None):
        super().__init__(parent)
        self.setWindowTitle(f"'{username}' için Şifre Değiştir")
        layout = QFormLayout(self)
        self.password_input = QLineEdit()
        self.password_input.setEchoMode(QLineEdit.EchoMode.Password)
        self.confirm_password_input = QLineEdit()
        self.confirm_password_input.setEchoMode(QLineEdit.EchoMode.Password)
        layout.addRow("Yeni Şifre:", self.password_input)
        layout.addRow("Yeni Şifre Tekrar:", self.confirm_password_input)
        self.error_label = QLabel("")
        self.error_label.setStyleSheet("color: red;")
        layout.addRow(self.error_label)
        self.error_label.hide()
        button_box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        button_box.accepted.connect(self.accept)
        button_box.rejected.connect(self.reject)
        layout.addWidget(button_box)
        if parent and hasattr(parent, 'visual_settings'):
            try:
                bg_color = parent.visual_settings.get('AppContainer', {}).get('MainWindow', {}).get('background-color', '#FFFFFF')
                self.setStyleSheet(f"""
                    QDialog {{ background-color: {bg_color}; }}
                    QLabel {{ color: black; font-weight: bold; }}
                    QLineEdit {{ 
                        background-color: white; 
                        color: black; 
                        border: 1px solid #ccc; 
                        padding: 4px;
                    }}
                """)
                ok_btn = button_box.button(QDialogButtonBox.StandardButton.Ok)
                cancel_btn = button_box.button(QDialogButtonBox.StandardButton.Cancel)
                apply_styles_from_config(ok_btn, {"base": "StandartButon.base", "renk_temasi": "Mavi"}, parent.visual_settings)
                apply_styles_from_config(cancel_btn, {"base": "StandartButon.base", "renk_temasi": "Kirmizi"}, parent.visual_settings)
            except Exception as e:
                print(f"ChangePasswordDialog stillenirken hata: {e}")
    def get_password(self) -> Optional[str]:
        password = self.password_input.text()
        confirm = self.confirm_password_input.text()
        self.error_label.hide()
        if not password:
            self.show_error("Şifre boş olamaz.")
            return None
        if password != confirm:
            self.show_error("Şifreler eşleşmiyor.")
            return None
        # İsteğe bağlı: Şifre karmaşıklığı kontrolü
        # if len(password) < 6: ...
        return password
    def show_error(self, msg):
        self.error_label.setText(msg); self.error_label.show()
    def closeEvent(self, event):
        """Dialog kapatılırken widget'ı temizle"""
        self.deleteLater()
        super().closeEvent(event)
class FirstSetupDialog(QDialog):
    """
    Kullanıcı ilk kez giriş yaptığında okul adı, türü ve özelliklerini
    almak için gösterilen kurulum sihirbazı.
    """
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("DEŞTO Soft - İlk Kurulum Sihirbazı")
        self.setModal(True)
        self.setMinimumWidth(500)
        # Kapatma (X) butonunu devre dışı bırak
        self.setWindowFlags(self.windowFlags() & ~Qt.WindowType.WindowCloseButtonHint)
        layout = QVBoxLayout(self)
        # 1. Başlık
        title_label = QLabel("Programa Hoş Geldiniz!")
        subtitle_label = QLabel("Lütfen devam etmeden önce okulunuzun temel bilgilerini yapılandırın.")
        title_label.setStyleSheet("font-size: 18px; font-weight: bold;")
        subtitle_label.setStyleSheet("font-size: 12px;")
        layout.addWidget(title_label)
        layout.addWidget(subtitle_label)
        layout.addSpacing(20)
        # 2. Form Alanları
        form_layout = QFormLayout()
        # Okul Adı
        self.school_name_input = QLineEdit()
        self.school_name_input.setPlaceholderText("Örn: Gaziantep Ticaret Meslek Lisesi")
        form_layout.addRow("Okul Adı:", self.school_name_input)
        # Okul Kademesi
        self.level_selector = QComboBox()
        self.level_selector.addItems(["Lütfen Seçiniz...", "Ortaöğretim (Lise)", "Ortaokul", "İlkokul"])
        form_layout.addRow("Okul Kademesi:", self.level_selector)
        # Okul Türü
        self.type_selector = QComboBox()
        form_layout.addRow("Okul Türü:", self.type_selector)
        self.num_periods_spin = QSpinBox()
        self.num_periods_spin.setRange(5, 16) # Min 5, Max 16 saat
        self.num_periods_spin.setValue(10) # Varsayılan 10 saat
        form_layout.addRow("Günlük Toplam Ders Saati:", self.num_periods_spin)
        # --- YENİ: Özel Okul Türü ---
        self.type_other_input = QLineEdit()
        self.type_other_input.setPlaceholderText("Lütfen okul türünü buraya yazın...")
        form_layout.addRow("Diğer Okul Türü:", self.type_other_input)
        # Etiketi (label) al (gizlemek/göstermek için)
        self.type_other_label = form_layout.labelForField(self.type_other_input) 
        # Alan Grubu (Dinamik)
        self.field_group_label = QLabel("Okulun Alan Grubu:")
        self.field_group_selector = QComboBox()
        form_layout.addRow(self.field_group_label, self.field_group_selector)
        # --- YENİ: Özel Alan Grubu ---
        self.field_other_input = QLineEdit()
        self.field_other_input.setPlaceholderText("Lütfen alan grubunu buraya yazın...")
        form_layout.addRow("Diğer Alan Grubu:", self.field_other_input)
        # Etiketi (label) al
        self.field_other_label = form_layout.labelForField(self.field_other_input)
        # Okul Özellikleri (Checkbox)
        self.features_layout = QVBoxLayout()
        self.check_pansiyon = QCheckBox("Okulda Pansiyon (Yurt) bulunmaktadır.")
        self.check_ozel_egitim = QCheckBox("Okulda Özel Eğitim Sınıfı vardır.")
        self.check_tasimali = QCheckBox("Okulumuz Taşımalı Eğitim Merkezidir.")
        self.check_staj = QCheckBox("Okulda İşletmelerde Beceri Eğitimi (Staj) uygulanmaktadır.")
        self.check_atolye = QCheckBox("Okulda Atölye / Laboratuvar / Özel Derslik kısıtlaması uygulanacak.")
        self.features_layout.addWidget(self.check_pansiyon)
        self.features_layout.addWidget(self.check_ozel_egitim)
        self.features_layout.addWidget(self.check_tasimali)
        self.features_layout.addWidget(self.check_staj)
        self.features_layout.addWidget(self.check_atolye)
        form_layout.addRow("Okul Özellikleri:", self.features_layout)
        layout.addLayout(form_layout)
        # Hata Etiketi
        self.error_label = QLabel("")
        self.error_label.setStyleSheet("color: red;")
        self.error_label.hide()
        layout.addWidget(self.error_label)
        # Butonlar
        self.save_button = QPushButton("Kurulumu Tamamla ve Başla")
        self.save_button.setStyleSheet("font-size: 14px; padding: 8px;")
        self.save_button.clicked.connect(self.accept)
        layout.addWidget(self.save_button, 0, Qt.AlignmentFlag.AlignCenter)
        # Sinyal-Slot bağlantıları
        self.level_selector.currentIndexChanged.connect(self.on_level_changed)
        self.type_selector.currentIndexChanged.connect(self.on_type_changed)
        self.field_group_selector.currentIndexChanged.connect(self.on_field_changed) # <<< YENİ SİNYAL
        # Başlangıçta dinamik alanları gizle
        self.on_level_changed(0) # Başlangıçta Okul Türü'nü gizle/boşalt
        # --- YENİ: Başlangıçta gizle ---
        self.field_other_input.hide()
        self.field_other_label.hide()
        self.type_other_input.hide()
        self.type_other_label.hide()
        # Ana pencereden (parent) stil ayarlarını al
        if parent and hasattr(parent, 'visual_settings'):
            try:
                # Arka planı ayarla
                bg_color = parent.visual_settings.get('AppContainer', {}).get('MainWindow', {}).get('background-color', '#D9E6F2FF')
                self.setStyleSheet(f"QDialog {{ background-color: {bg_color}; }}")
                self.setStyleSheet(f"""
                        QDialog {{
                            background-color: {bg_color};
                        }}
                        QLabel {{
                            color: #000000; /* Etiket rengini SİYAH yap */
                            font-weight: bold; /* Etiketleri OKUNAKLI olması için KALIN yap */
                        }}
                        QCheckBox {{
                            color: #000000; /* Onay kutusu metnini SİYAH yap */
                        }}
                    """)
                # Diğer widget'lara stil ver
                apply_styles_from_config(self.school_name_input, ['LoginPanel', 'InputFields'], parent.visual_settings)
                apply_styles_from_config(self.level_selector, ['ProgramSayfasi', 'ComboBox'], parent.visual_settings)
                apply_styles_from_config(self.type_selector, ['ProgramSayfasi', 'ComboBox'], parent.visual_settings)
                apply_styles_from_config(self.field_group_selector, ['ProgramSayfasi', 'ComboBox'], parent.visual_settings)
                apply_styles_from_config(self.save_button, {"base": "StandartButon.base", "renk_temasi": "Yesil"}, parent.visual_settings)
                # --- YENİ: Yeni giriş alanlarını stilize et ---
                apply_styles_from_config(self.type_other_input, ['LoginPanel', 'InputFields'], parent.visual_settings)
                apply_styles_from_config(self.field_other_input, ['LoginPanel', 'InputFields'], parent.visual_settings)
            except Exception as e:
                print(f"İlk kurulum paneli stillenirken hata: {e}")
    def on_level_changed(self, index):
        self.type_selector.clear()
        # --- KADEMELERE GÖRE AYARLAMA ---
        if index == 0: # "Lütfen Seçiniz..."
            self.type_selector.addItem("Önce Kademeyi Seçin...", "")
            self.type_selector.setEnabled(False)
        elif index == 1: # "Ortaöğretim (Lise)"
            self.type_selector.setEnabled(True)
            self.type_selector.addItem("Lütfen Lise Türünü Seçiniz...", "")
            self.type_selector.addItem("Anadolu Lisesi (Genel)", "anadolu_lisesi.json")
            self.type_selector.addItem("Fen Lisesi", "fen_lisesi.json")
            self.type_selector.addItem("Sosyal Bilimler Lisesi", "sosyal_bilimler_lisesi.json")
            self.type_selector.addItem("Anadolu İmam Hatip Lisesi", "anadolu_imam_hatip_lisesi.json")
            self.type_selector.addItem("Güzel Sanatlar Lisesi", "guzel_sanatlar_lisesi.json")
            self.type_selector.addItem("Spor Lisesi", "spor_lisesi.json")
            self.type_selector.addItem("Mesleki ve Teknik Anadolu Lisesi (MTAL)", "mtal")
            self.type_selector.addItem("Diğer Lise Türü...", "other_type")
        elif index == 2: # "Ortaokul"
            self.type_selector.setEnabled(True)
            self.type_selector.addItem("Lütfen Ortaokul Türünü Seçiniz...", "")
            self.type_selector.addItem("Ortaokul (Genel)", "ortaokul.json")
            self.type_selector.addItem("İmam Hatip Ortaokulu", "imam_hatip_ortaokulu.json")
            self.type_selector.addItem("Diğer Ortaokul Türü...", "other_type")
        elif index == 3: # "İlkokul"
            self.type_selector.setEnabled(True)
            self.type_selector.addItem("İlkokul (Genel)", "ilkokul.json")
        # --- Okul Öncesi (index == 4) bloğu kaldırıldı ---
        self.on_type_changed(0) # Tür seçiciyi sıfırla
    def on_type_changed(self, index):
        data = self.type_selector.currentData()
        # Önce tüm dinamik alanları gizle
        self.field_group_label.hide()
        self.field_group_selector.hide()
        self.field_other_input.hide()
        self.field_other_label.hide()
        self.type_other_input.hide()
        self.type_other_label.hide()
        if data == "mtal":
            # MTAL seçildi -> Alan grubunu göster
            self.field_group_label.show()
            self.field_group_selector.show()
            self.field_group_selector.clear()
            self.field_group_selector.addItem("Lütfen Alan Grubunu Seçiniz...", "")
            self.field_group_selector.addItem("Ticaret ve Hizmet Grubu (Muhasebe, Adalet, Büro vb.)", "mtal_ticaret_grubu.json")
            self.field_group_selector.addItem("Endüstriyel Alanlar Grubu (Elektrik, Makine, Motor vb.)", "mtal_endustri_grubu.json")
            self.field_group_selector.addItem("Sağlık Hizmetleri Alanı", "mtal_saglik_hizmetleri.json")
            self.field_group_selector.addItem("Konaklama ve Seyahat Hizmetleri (Turizm)", "mtal_konaklama_seyahat.json")
            self.field_group_selector.addItem("Gıda Teknolojisi Alanı", "mtal_gida_teknolojisi.json")
            self.field_group_selector.addItem("Tarım Teknolojileri Alanı", "mtal_tarim_teknolojileri.json")
            self.field_group_selector.addItem("Denizcilik Alanı", "mtal_denizcilik.json")
            self.field_group_selector.addItem("Diğer Alan Grubu...", "other_field") # <<< YENİ SATIR
        elif data == "other_type":
            # Diğer Okul Türü seçildi -> Özel tür girişini göster
            self.type_other_label.show()
            self.type_other_input.show()
    def on_field_changed(self, index):
        """Alan Grubu seçicisi değiştiğinde tetiklenir."""
        if not hasattr(self, 'field_group_selector'): return # Başlangıçta hata vermemesi için
        data = self.field_group_selector.currentData()
        if data == "other_field":
            self.field_other_label.show()
            self.field_other_input.show()
        else:
            self.field_other_label.hide()
            self.field_other_input.hide()
    def get_setup_data(self):
        """
        Kullanıcının seçimlerini doğrular ve bir sözlük olarak döndürür.
        Hata varsa None döndürür.
        (v2 - Özel girişleri destekler)
        """
        self.error_label.hide()
        school_name = self.school_name_input.text().strip()
        if not school_name:
            self.error_label.setText("Okul Adı boş bırakılamaz.")
            self.error_label.show()
            return None
        num_periods = self.num_periods_spin.value()
        # 1. Aşama: Veri JSON dosyasını ve özel isimleri belirle
        json_file_key = ""
        custom_type_name = ""
        custom_field_name = ""
        type_data = self.type_selector.currentData()
        if type_data == "other_type":
            custom_type_name = self.type_other_input.text().strip()
            if not custom_type_name:
                self.error_label.setText("Lütfen 'Diğer Okul Türü' alanını doldurun.")
                self.error_label.show()
                return None
            json_file_key = "custom" # Özel anahtar
        elif type_data == "mtal":
            field_data = self.field_group_selector.currentData()
            if not field_data:
                self.error_label.setText("MTAL seçildi, lütfen bir Alan Grubu seçin.")
                self.error_label.show()
                return None
            if field_data == "other_field":
                custom_field_name = self.field_other_input.text().strip()
                if not custom_field_name:
                    self.error_label.setText("Lütfen 'Diğer Alan Grubu' alanını doldurun.")
                    self.error_label.show()
                    return None
                json_file_key = "custom" # Özel anahtar
            else:
                json_file_key = field_data # "mtal_ticaret_grubu.json"
        elif type_data:
            json_file_key = type_data # "anadolu_lisesi.json"
        else:
            self.error_label.setText("Lütfen geçerli bir Okul Türü seçin.")
            self.error_label.show()
            return None
        # 2. Aşama: Seçilen özellikleri topla
        features = {
            "has_pansiyon": self.check_pansiyon.isChecked(),
            "has_ozel_egitim": self.check_ozel_egitim.isChecked(),
            "has_tasimali": self.check_tasimali.isChecked(),
            "has_staj": self.check_staj.isChecked(),
            "has_atolye": self.check_atolye.isChecked()
        }
        return {
            "school_name": school_name,
            "json_data_file": json_file_key,
            "custom_type_name": custom_type_name,
            "custom_field_name": custom_field_name,
            "num_periods": num_periods,
            "features": features
        }
    def closeEvent(self, event):
        """Dialog kapatılırken widget'ı temizle"""
        self.deleteLater()
        super().closeEvent(event)
class YurtSettingsDialog(QDialog):
    """
    Yurt Nöbet (Belletmenlik) programı için ayarları yapılandıran diyalog penceresi.
    """
    def __init__(self, current_settings: dict, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Yurt Nöbet Ayarları")
        self.setModal(True)
        self.setMinimumWidth(400)
        layout = QVBoxLayout(self)
        form_layout = QFormLayout()
        # 1. Hafta İçi Öğretmen Sayısı
        self.hafta_ici_count_spin = QSpinBox()
        self.hafta_ici_count_spin.setRange(1, 10)
        self.hafta_ici_count_spin.setValue(current_settings.get("hafta_ici_sayisi", 2))
        form_layout.addRow("Hafta İçi Günlük Belletmen Sayısı:", self.hafta_ici_count_spin)
        # 2. Hafta Sonu Öğretmen Sayısı
        self.hafta_sonu_count_spin = QSpinBox()
        self.hafta_sonu_count_spin.setRange(1, 10)
        self.hafta_sonu_count_spin.setValue(current_settings.get("hafta_sonu_sayisi", 3))
        form_layout.addRow("Hafta Sonu Günlük Belletmen Sayısı:", self.hafta_sonu_count_spin)
        # 3. Dinlenme Günü Sayısı
        self.min_dinlenme_spin = QSpinBox()
        self.min_dinlenme_spin.setRange(1, 30)
        self.min_dinlenme_spin.setValue(current_settings.get("min_dinlenme_gunu", 7))
        self.min_dinlenme_spin.setToolTip("Bir öğretmene nöbet yazıldıktan sonra, tekrar nöbet yazılması için geçmesi gereken minimum gün sayısı.")
        form_layout.addRow("Minimum Dinlenme Günü:", self.min_dinlenme_spin)
        layout.addLayout(form_layout)
        # Butonlar
        button_box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        button_box.accepted.connect(self.accept)
        button_box.rejected.connect(self.reject)
        layout.addWidget(button_box)
        # --- Stil Uygulaması ---
        if parent and hasattr(parent, 'visual_settings'):
            try:
                bg_color = parent.visual_settings.get('AppContainer', {}).get('MainWindow', {}).get('background-color', '#FFFFFF')
                self.setStyleSheet(f"""
                    QDialog {{ background-color: {bg_color}; }}
                    QLabel {{ color: black; font-weight: bold; }}
                """)
                # SpinBox'lara ComboBox stili uygula
                apply_styles_from_config(self.hafta_ici_count_spin, ['ProgramSayfasi', 'ComboBox'], parent.visual_settings)
                apply_styles_from_config(self.hafta_sonu_count_spin, ['ProgramSayfasi', 'ComboBox'], parent.visual_settings)
                apply_styles_from_config(self.min_dinlenme_spin, ['ProgramSayfasi', 'ComboBox'], parent.visual_settings)
                # OK/Cancel butonlarına stil uygula
                ok_btn = button_box.button(QDialogButtonBox.StandardButton.Ok)
                cancel_btn = button_box.button(QDialogButtonBox.StandardButton.Cancel)
                apply_styles_from_config(ok_btn, {"base": "StandartButon.base", "renk_temasi": "Mavi"}, parent.visual_settings)
                apply_styles_from_config(cancel_btn, {"base": "StandartButon.base", "renk_temasi": "Kirmizi"}, parent.visual_settings)
            except Exception as e:
                print(f"YurtSettingsDialog stillenirken hata: {e}")
    def get_settings(self) -> dict:
        """Kullanıcının seçtiği ayarları bir sözlük olarak döndürür."""
        return {
            "hafta_ici_sayisi": self.hafta_ici_count_spin.value(),
            "hafta_sonu_sayisi": self.hafta_sonu_count_spin.value(),
            "min_dinlenme_gunu": self.min_dinlenme_spin.value()
        }
    def closeEvent(self, event):
        """Dialog kapatılırken widget'ı temizle"""
        self.deleteLater()
        super().closeEvent(event)
# Stajyer Ekle/Düzenle Diyalog Penceresi ---
class StajyerDialog(QDialog):
    """ Yeni stajyer eklemek veya mevcut stajyeri düzenlemek için diyalog. """
    def __init__(self, stajyer: StajyerOgrenci = None, parent=None):
        super().__init__(parent)
        self.stajyer = stajyer
        self.setWindowTitle("Stajyer Öğrenci Düzenle" if stajyer else "Yeni Stajyer Öğrenci Ekle")
        self.setMinimumWidth(400)
        layout = QFormLayout(self)
        self.ad_input = QLineEdit(stajyer.ad if stajyer else "")
        self.soyad_input = QLineEdit(stajyer.soyad if stajyer else "")
        self.tck_no_input = QLineEdit(stajyer.tck_no if stajyer else "")
        self.meslek_kodu_input = QLineEdit(stajyer.meslek_kodu if stajyer else "")
        self.ucret_input = QSpinBox() # Ücret için SpinBox kullanalım
        self.ucret_input.setRange(0, 99999)
        self.ucret_input.setValue(int(stajyer.ucret) if stajyer else 0)
        self.ucret_input.setSuffix(" TL")
        self.prim_gunu_input = QSpinBox()
        self.prim_gunu_input.setRange(0, 30)
        self.prim_gunu_input.setValue(stajyer.prim_gunu if stajyer else 0)
        # Diğer opsiyonel alanlar (Şimdilik basit tutuldu, istenirse eklenebilir)
        # self.ise_giris_input = QLineEdit(stajyer.ise_giris_ggaa if stajyer else "")
        # self.eksik_gun_input = QSpinBox()
        # self.eksik_gun_nedeni_input = QLineEdit(stajyer.eksik_gun_nedeni if stajyer else "")
        layout.addRow("Adı:", self.ad_input)
        layout.addRow("Soyadı:", self.soyad_input)
        layout.addRow("TC Kimlik No:", self.tck_no_input)
        layout.addRow("Meslek Kodu:", self.meslek_kodu_input)
        layout.addRow("Ücret (PEK):", self.ucret_input)
        layout.addRow("Prim Günü:", self.prim_gunu_input)
        self.error_label = QLabel("")
        self.error_label.setStyleSheet("color: red;")
        layout.addRow(self.error_label)
        self.error_label.hide()
        button_box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        button_box.accepted.connect(self.accept)
        button_box.rejected.connect(self.reject)
        layout.addWidget(button_box)
        # Stilizasyon
        if parent and hasattr(parent, 'visual_settings'):
            try:
                vs = parent.visual_settings
                bg_color = vs.get('AppContainer', {}).get('MainWindow', {}).get('background-color', '#FFFFFF')
                self.setStyleSheet(f"""
                    QDialog {{ background-color: {bg_color}; }}
                    QLabel {{ color: black; font-weight: bold; }}
                """)
                # Input'ları stilize et
                apply_styles_from_config(self.ad_input, ['LoginPanel', 'InputFields'], vs)
                apply_styles_from_config(self.soyad_input, ['LoginPanel', 'InputFields'], vs)
                apply_styles_from_config(self.tck_no_input, ['LoginPanel', 'InputFields'], vs)
                apply_styles_from_config(self.meslek_kodu_input, ['LoginPanel', 'InputFields'], vs)
                apply_styles_from_config(self.ucret_input, ['ProgramSayfasi', 'ComboBox'], vs) # SpinBox'a ComboBox stili
                apply_styles_from_config(self.prim_gunu_input, ['ProgramSayfasi', 'ComboBox'], vs)
                # Butonları stilize et
                ok_btn = button_box.button(QDialogButtonBox.StandardButton.Ok)
                cancel_btn = button_box.button(QDialogButtonBox.StandardButton.Cancel)
                apply_styles_from_config(ok_btn, {"base": "StandartButon.base", "renk_temasi": "Mavi"}, vs)
                apply_styles_from_config(cancel_btn, {"base": "StandartButon.base", "renk_temasi": "Kirmizi"}, vs)
            except Exception as e:
                print(f"StajyerDialog stillenirken hata: {e}")
    def get_data(self) -> Optional[dict]:
        """ Girdileri doğrular ve bir sözlük olarak döndürür. """
        self.error_label.hide()
        ad = self.ad_input.text().strip()
        soyad = self.soyad_input.text().strip()
        tck_no = self.tck_no_input.text().strip()
        if not ad or not soyad or not tck_no:
            self.show_error("Ad, Soyad ve TC Kimlik No alanları zorunludur.")
            return None
        if not tck_no.isdigit() or len(tck_no) != 11:
            self.show_error("TC Kimlik No 11 haneli bir sayı olmalıdır.")
            return None
        # Mevcut stajyer verilerini al (eğer düzenleme modundaysa)
        # veya yeni stajyer için varsayılanları al
        if self.stajyer:
            data = self.stajyer.to_dict()
        else:
            # Yeni kayıt için varsayılan değerler
            data = {
                "ad": "", "soyad": "", "tck_no": "", "meslek_kodu": "",
                "ucret": 0.0, "prim_gunu": 0, "ise_giris_ggaa": "",
                "isten_cikis_ggaa": "", "eksik_gun": 0,
                "eksik_gun_nedeni": "", "isten_cikis_nedeni": ""
            }
        # Sadece bu formda olan verileri güncelle
        data.update({
            "ad": ad,
            "soyad": soyad,
            "tck_no": tck_no,
            "meslek_kodu": self.meslek_kodu_input.text().strip(),
            "ucret": float(self.ucret_input.value()),
            "prim_gunu": self.prim_gunu_input.value()
        })
        return data
    def show_error(self, msg):
        self.error_label.setText(msg)
        self.error_label.show()
    def closeEvent(self, event):
        """Dialog kapatılırken widget'ı temizle"""
        self.deleteLater()
        super().closeEvent(event)
# --- YENİ EKLENEN LİSANS FONKSİYONLARI ---
def get_persistent_path(filename):
    """ .exe'nin yanına veya dev modunda .py'nin yanına dosya yolu döndürür. """
    if getattr(sys, 'frozen', False):
        # .exe olarak çalışıyorsa (PyInstaller)
        base_path = os.path.dirname(sys.executable)
    else:
        # .py olarak çalışıyorsa
        base_path = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base_path, filename)
def simple_encrypt(text):
    """
    Basit XOR şifreleme ile metni şifreler.
    Lisans tarihini gizlemek için kullanılır.
    """
    key = "DESTOSOFT_LISANS_KEY_v2_2025_SECRET"
    encrypted = ''.join(chr(ord(c) ^ ord(key[i % len(key)])) for i, c in enumerate(text))
    return base64.b64encode(encrypted.encode('latin1')).decode()
def simple_decrypt(encrypted_text):
    """
    XOR şifrelenmiş metni çözer.
    """
    try:
        key = "DESTOSOFT_LISANS_KEY_v2_2025_SECRET"
        decoded = base64.b64decode(encrypted_text).decode('latin1')
        return ''.join(chr(ord(c) ^ ord(key[i % len(key)])) for i, c in enumerate(decoded))
    except Exception as e:
        print(f"Şifre çözme hatası: {e}")
        return None
def get_secure_hardware_hash():
    """
    Bilgisayarın Anakart, CPU ve Disk seri numaralarını birleştirip
    SHA256 ile hash'ler. (MAC'ten çok daha güvenlidir).
    """
    try:
        c = wmi.WMI()
        # 1. Anakart Seri Numarası
        mb_serial = ""
        try:
            mb_serial = c.Win32_BaseBoard()[0].SerialNumber.strip()
        except Exception:
            mb_serial = "DESTOSOFT_MB_ERROR" # Hata olursa varsayılan
        # 2. İşlemci ID'si
        cpu_id = ""
        try:
            cpu_id = c.Win32_Processor()[0].ProcessorId.strip()
        except Exception:
            cpu_id = "DESTOSOFT_CPU_ERROR"
        # 3. (Ana) Disk Sürücüsü Seri Numarası
        disk_serial = ""
        try:
            # Genellikle C: sürücüsünü içeren fiziksel diski bulmaya çalışır
            for drive in c.Win32_DiskDrive():
                if drive.SerialNumber:
                    disk_serial = drive.SerialNumber.strip()
                    break # İlk bulunan seri numarasını al
            if not disk_serial:
                 disk_serial = "DESTOSOFT_DISK_ERROR"
        except Exception:
            disk_serial = "DESTOSOFT_DISK_ERROR" # Hata olursa varsayılan
        # Toplanan ID'leri loglayalım (sadece hata ayıklama için, isterseniz silebilirsiniz)
        print(f"Lisans ID'leri: MB={mb_serial}, CPU={cpu_id}, DISK={disk_serial}")
        if mb_serial == "DESTOSOFT_MB_ERROR" and cpu_id == "DESTOSOFT_CPU_ERROR":
            # WMI hiç çalışmıyorsa, eski yönteme (UUID) dön
            print("WMI okuması başarısız, MAC/UUID yöntemine dönülüyor...")
            mac_num = uuid.getnode()
            final_id = str(mac_num)
        else:
            # ID'leri birleştir
            final_id = f"{mb_serial}-{cpu_id}-{disk_serial}"
        # Salt (tuz) ekle ve hash'le
        salted_id = final_id + "DESTOSOFT_DERS_PROGRAMI_LISANS_SALT_v1" 
        return hashlib.sha256(salted_id.encode('utf-8')).hexdigest()
    except Exception as e:
        print(f"KRİTİK HATA: Donanım kimliği alınamadı: {e}")
        # WMI kütüphanesi yüklenmemişse (örn: pip install wmi yapılmadıysa)
        # burası çalışır. Güvenlik için programın çökmesini sağlayalım.
        raise e # Hata fırlat
# --- Geliştirici Anahtarı Ayarları (Bunlar aynı kalıyor) ---
DEV_KEY_FILE = "dev_override.key"
DEV_SECRET_KEY = "DESTOSOFT_DEV_BYPASS_KEY_v1.0_GIZLI"
def check_license(app):
    """
    Programın lisansını kontrol eder (Donanım + Tarih Kontrolü).
    Kontroller:
    1. Geliştirici bypass key kontrolü
    2. Donanım hash kontrolü (MB + CPU + Disk)
    3. Lisans bitiş tarihi kontrolü
    """
    # --- 1. ADIM: GELİŞTİRİCİ BYPASS KONTROLÜ ---
    try:
        dev_key_path = get_persistent_path(DEV_KEY_FILE)
        if os.path.exists(dev_key_path):
            with open(dev_key_path, "r", encoding="utf-8") as f:
                key_in_file = f.read().strip()
            if key_in_file == DEV_SECRET_KEY:
                print("--- GELİŞTİRİCİ MODU AKTİF: Lisans kontrolü atlandı. ---")
                return True 
    except Exception as e:
        print(f"UYARI: Geliştirici anahtar dosyası okunamadı (Normal devam): {e}")
    # --- 2. ADIM: DOSYA YOLLARI ---
    license_file = get_persistent_path("lisans.dat")
    expiry_file = get_persistent_path("lisans_exp.dat")
    # --- 3. ADIM: DONANIM HASH'İNİ AL ---
    try:
        current_hash = get_secure_hardware_hash() 
        print(f"Mevcut Donanım Hash: {current_hash}")
    except Exception as e:
        QMessageBox.critical(None, "Kritik Hata", 
            f"Donanım kimliği okunamadı. Program açılamıyor.\n\n" +
            f"(wmi kütüphanesi eksik olabilir)\n\nHata: {e}")
        return False
    # --- 4. ADIM: İLK ÇALIŞTIRMA KONTROLÜ ---
    if not os.path.exists(license_file):
        # İLK ÇALIŞTIRMA - Yeni lisans oluştur
        try:
            # TEST İÇİN: 275 gün (SONRA 365 YAPILACAK!)
            LICENSE_DAYS = 275  # <-- BURASI ÖNEMLİ!
            expiry_date = datetime.now() + timedelta(days=LICENSE_DAYS)
            expiry_iso = expiry_date.isoformat()
            # 1. Donanım hash'ini kaydet
            with open(license_file, "w", encoding="utf-8") as f:
                f.write(current_hash)
            # 2. Bitiş tarihini şifrele ve kaydet
            encrypted_date = simple_encrypt(expiry_iso)
            with open(expiry_file, "w", encoding="utf-8") as f:
                f.write(encrypted_date)
            # Başarılı mesajı
            QMessageBox.information(None, "✅ Lisans Etkinleştirildi", 
                f"Program bu bilgisayara başarıyla lisanslandı!\n\n" +
                f"📅 Lisans Süresi: {LICENSE_DAYS} gün\n" +
                f"📅 Bitiş Tarihi: {expiry_date.strftime('%d.%m.%Y')}\n\n" +
                f"Program şimdi başlayacak.")
            print(f"✅ Yeni lisans oluşturuldu. Bitiş: {expiry_date}")
            return True
        except Exception as e:
            QMessageBox.critical(None, "❌ Hata", 
                f"Lisans dosyası oluşturulamadı.\n\n" +
                f"Lütfen programı yönetici olarak çalıştırmayı deneyin.\n\nHata: {e}")
            return False
    # --- 5. ADIM: MEVCUT LİSANSI KONTROL ET ---
    else:
        try:
            # 5.1. Donanım Hash Kontrolü
            with open(license_file, "r", encoding="utf-8") as f:
                saved_hash = f.read().strip()
            print(f"Kayıtlı Donanım Hash: {saved_hash}")
            if current_hash != saved_hash:
                QMessageBox.critical(None, "🔒 Lisans Hatası", 
                    "Bu program başka bir bilgisayara lisanslanmıştır.\n\n" +
                    "Program kopyalanamaz veya başka bir bilgisayarda çalıştırılamaz.\n\n" +
                    "Yeni lisans için: support@dersprogrami.com")
                return False
            # 5.2. Tarih Kontrolü
            if not os.path.exists(expiry_file):
                # Eski lisans - tarih bilgisi yok
                # Geriye dönük uyumluluk: Şimdi tarih ekle
                LICENSE_DAYS = 275  # TEST İÇİN
                expiry_date = datetime.now() + timedelta(days=LICENSE_DAYS)
                expiry_iso = expiry_date.isoformat()
                encrypted_date = simple_encrypt(expiry_iso)
                with open(expiry_file, "w", encoding="utf-8") as f:
                    f.write(encrypted_date)
                print(f"⚠️ Eski lisansa tarih eklendi ({LICENSE_DAYS} gün).")
                return True
            # Tarihi oku ve çöz
            with open(expiry_file, "r", encoding="utf-8") as f:
                encrypted_date = f.read().strip()
            decrypted_iso = simple_decrypt(encrypted_date)
            if not decrypted_iso:
                QMessageBox.critical(None, "❌ Lisans Hatası", 
                    "Lisans tarih bilgisi okunamadı.\n\n" +
                    "Dosya bozulmuş olabilir.\n\n" +
                    "Destek: support@dersprogrami.com")
                return False
            expiry_date = datetime.fromisoformat(decrypted_iso)
            today = datetime.now()
            days_left = (expiry_date - today).days
            print(f"📅 Lisans Bitiş: {expiry_date.strftime('%d.%m.%Y')} ({days_left} gün kaldı)")
            # 5.3. Süre Kontrolü
            if days_left < 0:
                # LİSANS SÜRESİ DOLMUŞ
                QMessageBox.critical(None, "❌ Lisans Süresi Doldu", 
                    f"Lisansınız {abs(days_left)} gün önce sona erdi!\n\n" +
                    f"Bitiş Tarihi: {expiry_date.strftime('%d.%m.%Y')}\n\n" +
                    f"Lisansınızı yenilemek için:\n" +
                    f"📧 E-posta: support@dersprogrami.com\n" +
                    f"📞 Telefon: 0555 123 45 67")
                return False
            elif days_left <= 7:
                # ACİL UYARI - 7 gün veya daha az kaldı
                QMessageBox.warning(None, "🚨 ACİL: Lisans Uyarısı", 
                    f"Lisansınız {days_left} gün sonra sona erecek!\n\n" +
                    f"Bitiş Tarihi: {expiry_date.strftime('%d.%m.%Y')}\n\n" +
                    f"Lütfen ACİLEN lisansınızı yenileyin:\n" +
                    f"📧 support@dersprogrami.com\n" +
                    f"📞 0555 123 45 67\n\n" +
                    f"Program şimdi açılacak ancak {days_left} gün sonra çalışmayacaktır.")
            elif days_left <= 30:
                # NORMAL UYARI - 30 gün veya daha az kaldı
                QMessageBox.warning(None, "⚠️ Lisans Uyarısı", 
                    f"Lisansınız {days_left} gün sonra sona erecek.\n\n" +
                    f"Bitiş Tarihi: {expiry_date.strftime('%d.%m.%Y')}\n\n" +
                    f"Lisansınızı yenilemek için:\n" +
                    f"📧 support@dersprogrami.com")
            # Lisans geçerli
            return True
        except Exception as e:
            QMessageBox.critical(None, "❌ Lisans Okuma Hatası", 
                f"Lisans dosyası okunamadı.\n\n" +
                f"Dosya bozulmuş olabilir.\n\nHata: {e}")
            return False
class MainWindow(QMainWindow):
    PAGE_WIDTH = 900
    PAGE_HEIGHT = 1272
    def show_themed_messagebox(self, icon_type, title, text, 
                               informative_text="", 
                               buttons=QMessageBox.StandardButton.Ok, 
                               default_button=QMessageBox.StandardButton.NoButton):
        """
        Mevcut visual_settings.json temasını kullanarak stilize edilmiş bir 
        QMessageBox gösterir ve seçilen butonu döndürür.
        (GÜNCELLENMİŞ v3 - Temayı 'MessageBox' anahtarından okur)
        """
        msg_box = QMessageBox(self)
        msg_box.setWindowTitle(title)
        msg_box.setText(f"<b>{text}</b>") 
        if informative_text:
            msg_box.setInformativeText(informative_text)
        # 1. İkonu Ayarla (Aynı)
        if icon_type == 'information':
            msg_box.setIcon(QMessageBox.Icon.Information)
        elif icon_type == 'warning':
            msg_box.setIcon(QMessageBox.Icon.Warning)
        elif icon_type == 'critical':
            msg_box.setIcon(QMessageBox.Icon.Critical)
        elif icon_type == 'question':
            msg_box.setIcon(QMessageBox.Icon.Question)
        msg_box.setStandardButtons(buttons)
        if default_button != QMessageBox.StandardButton.NoButton:
            msg_box.setDefaultButton(default_button)
        # 2. visual_settings.json'dan RENKLERİ ÇEK (GÜNCELLENMİŞ BLOK)
        try:
            # --- YENİ KOD: Renkleri 'AppContainer' yerine 'MessageBox' bölümünden al ---
            msg_box_theme = self.visual_settings.get('MessageBox', {})
            # Arkaplanı, başlığı ve metin rengini JSON'dan al (veya okunaklı varsayılanlar ata)
            bg_color = msg_box_theme.get('background-color', '#FFFFFF') # Varsayılan: Beyaz
            title_color = msg_box_theme.get('title-color', '#000000')    # Varsayılan: Siyah
            info_color = msg_box_theme.get('info-color', '#333333')     # Varsayılan: Koyu Gri
            # --- YENİ KOD SONU ---
            # Buton Stilleri (Bu kısım aynı kalabilir)
            btn_base = self.visual_settings.get('StandartButon', {}).get('base', {})
            btn_colors = self.visual_settings.get('StandartButon', {}).get('renkler', {})
            btn_text_color = btn_base.get('color', '#FFFFFF') # Varsayılan: Beyaz
            ok_colors = btn_colors.get('Mavi', {})
            ok_bg = ok_colors.get('background-color', '#0078D7') # Varsayılan: Windows Mavisi
            ok_bg_hover = ok_colors.get('background-color-hover', '#005A9E')
            cancel_colors = btn_colors.get('Kirmizi', {})
            cancel_bg = cancel_colors.get('background-color', '#D83B01') # Varsayılan: Windows Kırmızısı
            cancel_bg_hover = cancel_colors.get('background-color-hover', '#A82C00')
            btn_default_bg = ok_bg 
            btn_padding = btn_base.get('padding', '8px 12px')
            btn_radius = btn_base.get('radius', 8)
            btn_font_weight = btn_base.get('font-weight', 'bold')
            # 3. QSS Stilini Oluştur (GÜNCELLENMİŞ)
            qss = f"""
                QMessageBox {{
                    background-color: {bg_color};
                }}
                /* Tüm etiketler için varsayılan rengi 'info_color' yap */
                QMessageBox QLabel {{
                    color: {info_color};
                    background-color: transparent;
                }}
                /* Sadece Başlık (Ana Metin) için 'title_color' kullan */
                QMessageBox QLabel#qt_msgbox_label {{
                    color: {title_color}; 
                    font-size: 14px;
                    font-weight: bold;
                }}
                /* Bilgi Metni (Alt Metin) için 'info_color' kullan (garanti olsun) */
                QMessageBox QLabel#qt_msgbox_info_label {{
                    color: {info_color}; 
                    font-size: 12px;
                }}
                QPushButton {{
                    color: {btn_text_color};
                    font-weight: {btn_font_weight};
                    border-radius: {btn_radius}px;
                    padding: {btn_padding};
                    min-width: 80px;
                    background-color: {btn_default_bg}; 
                }}
                /* Ok, Yes, Save, Apply vb. "olumlu" butonlar */
                QPushButton[standardButton="2048"],  /* Ok */
                QPushButton[standardButton="8192"],  /* Yes */
                QPushButton[standardButton="2097152"], /* Save */
                QPushButton[standardButton="33554432"] /* Apply */
                {{
                    background-color: {ok_bg};
                }}
                QPushButton[standardButton="2048"]:hover,
                QPushButton[standardButton="8192"]:hover,
                QPushButton[standardButton="2097152"]:hover,
                QPushButton[standardButton="33554432"]:hover
                {{
                    background-color: {ok_bg_hover};
                }}
                /* Cancel, No, Abort, Discard vb. "olumsuz" butonlar */
                QPushButton[standardButton="4194304"], /* Cancel */
                QPushButton[standardButton="16384"],  /* No */
                QPushButton[standardButton="262144"], /* Abort */
                QPushButton[standardButton="8388608"]  /* Discard */
                {{
                    background-color: {cancel_bg};
                }}
                QPushButton[standardButton="4194304"]:hover,
                QPushButton[standardButton="16384"]:hover,
                QPushButton[standardButton="262144"]:hover,
                QPushButton[standardButton="8388608"]:hover
                {{
                    background-color: {cancel_bg_hover};
                }}
            """
            msg_box.setStyleSheet(qss)
        except Exception as e:
            print(f"UYARI: QMessageBox stili yüklenemedi: {e}")
        # 4. Kutuyu çalıştır ve sonucunu döndür
        return msg_box.exec()
    def __init__(self):
        super().__init__()
        # --- TÜRKÇE SIRALAMA İÇİN YEREL AYARLAR ---
        try:
            locale.setlocale(locale.LC_ALL, 'tr_TR.UTF-8')
        except locale.Error:
            print("Uyarı: 'tr_TR.UTF-8' yerel ayarı bulunamadı. Sıralama varsayılan olarak çalışabilir.")
        self.setObjectName("MainWindow")
        # --- TEMEL DEĞİŞKENLER (VERİ OLMADAN) ---
        self.teachers_original, self.teachers_temp = [], []
        self.courses_original, self.courses_temp = [], []
        self.classes_original, self.classes_temp = [], []
        self.admins_original, self.admins_temp = [], []
        self.classrooms_original, self.classrooms_temp = [], []
        self.classrooms_temp_map = {}
        self.derslik_save_btn = None
        self.users_data: List[Dict[str, str]] = []
        self.is_logged_in = False
        self.current_username: Optional[str] = None
        self.common_course_cache: Optional[Dict[int, Set[str]]] = None
        # Kullanıcıya özel yolları tutacak değişkenler
        self.db_path: Optional[str] = None
        self.settings_path: Optional[str] = None
        self.solution_path: Optional[str] = None
        self.duty_settings_path: Optional[str] = None
        self.duty_assign_path: Optional[str] = None
        self.yurt_schedule_path: Optional[str] = None # <<< YURT NÖBETİ DEĞİŞKENİ
        self.teachers_temp_map = {}
        self.courses_temp_map = {}
        self.classes_temp_map = {}
        self.clipboard_lesson = None
        self.solution_by_class, self.solution_by_teacher = {}, {}
        self.is_dragging_constraint, self.drag_paint_mode = False, None
        self.new_teacher_id_counter, self.new_course_id_counter, self.new_class_id_counter, self.new_admin_id_counter = 0, 0, 0, 0
        self.new_classroom_id_counter = 0
        self.duty_first_start_date: Optional[datetime] = None
        self.duty_manager = DutyScheduleManager() 
        self.current_daily_duty_schedule: Dict[int, Dict[str, List[str]]] = {}
        self.current_duty_schedule_dates: Tuple[Optional[str], Optional[str]] = (None, None)
        self.duty_admin_assignments: Dict[int, int] = {i: -1 for i in range(5)}
        self.yurt_schedule_data: Dict[str, Dict[str, List[str]]] = {} # <<< YURT NÖBETİ DEĞİŞKENİ
        self.single_teacher_warnings = {}  # {"FİZİK": True, "KİMYA": False}
        self.gunduz_nobet_title_label = QLabel("Nöbet Programı")
        self.yurt_nobet_title_label = QLabel("Nöbet Programı")
        self.class_schedule_title_label = QLabel("HAFTALIK SINIF DERS PROGRAMI")
        self.teacher_schedule_title_label = QLabel("HAFTALIK ÖĞRETMEN DERS PROGRAMI")
        # --- SADECE KULLANICI VERİLERİNİ YÜKLE (BU ORTAK) ---
        self._load_users_data()
        # --- YENİ DÜZELTME: ANA STİL ŞABLONUNU GİRİŞ EKRANI İÇİN YÜKLE ---
        self.visual_settings = {} # Önce boş başlat
        try:
            # Ana stil dosyasını yükle (visual_settings.json)
            with open(resource_path('visual_settings.json'), 'r', encoding='utf-8') as f:
                self.visual_settings = json.load(f)
        except Exception as e:
            # Hata durumunda bile programın açılması için boş bir sözlükle devam et
            self.visual_settings = {}          
        # --- YENİ: Zamanlama Ayarları (Varsayılan) ---
        # Artık visual_settings yüklü olduğu için buradan okuyabiliriz
        schedule_cfg = self.visual_settings.get("ScheduleSettings", {})
        self.num_schedule_days = schedule_cfg.get("num_days", 5)
        self.num_schedule_periods = schedule_cfg.get("num_periods", 10)
        self.period_times_list = schedule_cfg.get("PeriodTimes", [])
        # Varsayılan saat listesi (eğer JSON'da yoksa veya eksikse)
        default_times = [
            ["08:00", "08:40"], ["08:50", "09:30"], ["09:40", "10:20"], ["10:30", "11:10"], ["11:20", "12:00"],
            ["12:40", "13:20"], ["13:30", "14:10"], ["14:20", "15:00"], ["15:10", "15:50"], ["16:00", "16:40"],
            ["16:50", "17:30"], ["17:40", "18:20"], ["18:30", "19:10"], ["19:20", "20:00"], ["20:10", "20:50"], ["21:00", "21:40"]
        ]
        # Ayarlanan periyot sayısına göre saat listesini ayarla
        if len(self.period_times_list) < self.num_schedule_periods:
             print("UYARI: 'PeriodTimes' eksik, varsayılan saatler kullanılıyor.")
             # Gerekli sayıda varsayılan saati al
             self.period_times_list = default_times[:self.num_schedule_periods]
        else:
             # JSON'dan gelen listeyi, mevcut periyot sayısına göre kısalt
             self.period_times_list = self.period_times_list[:self.num_schedule_periods]
        self.scheduler_logic = ChainDisplacementScheduler(
            num_days=self.num_schedule_days,
            num_periods=self.num_schedule_periods
        )
        self._load_saved_schedule()
        # Derslik/Atölye kısıtlamasının aktif olup olmadığını beyne bildir
        features = self.visual_settings.get("OkulOzellikleri", {})
        self.scheduler_logic.has_atolye = features.get("has_atolye", False)
        # --- Pencere Ayarları ve Arka Plan ---
        self.setWindowTitle('Deşto Soft - Ders Dağıtım Programı')
        self.setGeometry(100, 50, 1280, 720) 
        self.background_pixmap = QPixmap(resource_path("images/background2.png"))
        self.setStyleSheet(f"""
            QToolTip {{
                color: #000000;
                background-color: #FFFFE1;
                border: 1px solid black;
                border-radius: 3px;
                padding: 4px;
            }}
        """)
        # --- Kısıtlama Renkleri ve Delegate (Varsayılan) ---
        # Artık visual_settings yüklü olduğu için buradan okuyabiliriz
        tablo_renkleri = self.visual_settings.get('Kisitlamalar', {}).get('TabloRenkleri', {})
        self.unavailability_color = QColor(tablo_renkleri.get('OgretmenMusaitDegil', "#FFCCCC"))
        self.class_constraint_color = QColor(tablo_renkleri.get('SinifKapali', '#FFE0B2'))
        self.locked_lesson_color = QColor(tablo_renkleri.get('DersKilitli', "#C8E6C9"))
        self.koordinatorluk_color = QColor(tablo_renkleri.get('Koordinatorluk', "#BBDEFB")) # Koyu Mavi (Yarı Şeffaf)
        self.staj_gunu_color = QColor(tablo_renkleri.get('StajGunu', "#E1BEE7")) # Mor (Yarı Şeffaf)
        self.constraint_delegate = ConstraintDelegate(self)
        # --- Ana Arayüz Widget'larını Oluştur (Aynı) ---
        self.main_menu_page = QWidget()
        self.icon_container_widget = QWidget(self.main_menu_page)
        self.icon_container_widget.setObjectName("icon_container_widget_ID")
        # DİKKAT: Arayüzü oluştururken __init__ içinde yüklenen ana stili kullanır
        self.setup_main_menu_layout() 
        self._setup_main_menu_icons() 
        self.main_app_page = self.create_main_app_page() 
        self.central_widget = QWidget()
        self.setCentralWidget(self.central_widget)
        self.main_layout = QVBoxLayout(self.central_widget)
        self.main_layout.setContentsMargins(0, 0, 0, 0)
        self.stack = QStackedWidget()
        self.main_layout.addWidget(self.stack)
        self.app_scroll_area = QScrollArea()
        self.app_scroll_area.setWidgetResizable(True)
        self.app_scroll_area.setWidget(self.main_app_page)
        self.main_app_page.setMinimumSize(1100, 700) 
        self.stack.addWidget(self.main_menu_page)
        self.stack.addWidget(self.app_scroll_area)
    def _add_user(self):
        """ Yeni kullanıcı ekleme dialogunu açar ve kullanıcıyı ekler. """
        dialog = UserDialog(self)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            data = dialog.get_data()
            if data:
                username = data["username"]
                password = data["password"]
                # Kullanıcı adı zaten var mı diye kontrol et
                if any(u.get("kullanici_adi") == username for u in self.users_data):
                    self.show_themed_messagebox('warning', "Hata", f"'{username}' kullanıcı adı zaten mevcut.")
                    return
                # Şifreyi hash'le
                password_hash = hashlib.sha256(password.encode('utf-8')).hexdigest()
                # Yeni kullanıcıyı listeye ekle
                self.users_data.append({"kullanici_adi": username, "sifre_hash": password_hash})
                # Değişikliği JSON dosyasına kaydet
                if self._save_users_data():
                    self._update_user_list()
                    self.show_themed_messagebox('information', "Başarılı", f"Kullanıcı '{username}' eklendi.")
    def _change_password(self):
        """ Seçili kullanıcının şifresini değiştirme dialogunu açar. """
        selected_item = self.user_list_widget.currentItem()
        if not selected_item:
            self.show_themed_messagebox('warning', "Uyarı", "Lütfen şifresini değiştirmek istediğiniz kullanıcıyı seçin.")
            return
        username = selected_item.data(Qt.ItemDataRole.UserRole)
        dialog = ChangePasswordDialog(username, self)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            new_password = dialog.get_password()
            if new_password:
                new_hash = hashlib.sha256(new_password.encode('utf-8')).hexdigest()
                # Kullanıcıyı bul ve hash'ini güncelle
                user_found = False
                for user in self.users_data:
                    if user.get("kullanici_adi") == username:
                        user["sifre_hash"] = new_hash
                        user_found = True
                        break
                if user_found:
                    if self._save_users_data():
                        self.show_themed_messagebox('information', "Başarılı", f"'{username}' kullanıcısının şifresi değiştirildi.")
                else:
                    self.show_themed_messagebox('critical', "Hata", "Kullanıcı bulunamadı (bu bir iç hata olabilir).")
    def _delete_user(self):
        """ Seçili kullanıcıyı siler (admin veya son kullanıcı hariç). """
        selected_item = self.user_list_widget.currentItem()
        if not selected_item:
            self.show_themed_messagebox('warning', "Uyarı", "Lütfen silmek istediğiniz kullanıcıyı seçin.") # <<< YENİ
            return
        username = selected_item.data(Qt.ItemDataRole.UserRole)
        # Güvenlik Kontrolleri
        if username == "admin":
            self.show_themed_messagebox('critical', "Silinemez", "'admin' kullanıcısı silinemez.")
            return
        if len(self.users_data) <= 1:
            self.show_themed_messagebox('critical', "Silinemez", "Son kullanıcı silinemez.")
            return
        reply = self.show_themed_messagebox(
            'question',
            "Onay", 
            f"'{username}' kullanıcısını silmek istediğinizden emin misiniz?",
            buttons=QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            default_button=QMessageBox.StandardButton.No
        )
        if reply == QMessageBox.StandardButton.Yes:
            # Kullanıcıyı listeden çıkar
            original_length = len(self.users_data)
            self.users_data = [user for user in self.users_data if user.get("kullanici_adi") != username]
            if len(self.users_data) < original_length:
                if self._save_users_data():
                    self._update_user_list()
                    self.show_themed_messagebox('information', "Başarılı", f"Kullanıcı '{username}' silindi.")
            else:
                self.show_themed_messagebox('critical', "Hata", "Kullanıcı silinemedi (bu bir iç hata olabilir).")
    def _save_visual_settings(self):
        """ self.visual_settings sözlüğünü KULLANICIYA ÖZEL dosyasına kaydeder. """
        if not self.settings_path:
            print("HATA: Ayarlar kaydedilemedi. settings_path ayarlanmamış.")
            return False
        try:
            # filepath'i resource_path'ten değil, self.settings_path'ten al
            with open(self.settings_path, 'w', encoding='utf-8') as f:
                json.dump(self.visual_settings, f, ensure_ascii=False, indent=2)
            print(f"Görsel ayarlar şuraya kaydedildi: '{self.settings_path}'")
            return True
        except Exception as e:
            self.show_themed_messagebox('critical', "Ayar Kayıt Hatası", "Ayarlar kaydedilirken hata oluştu:", informative_text=str(e))
            print(f"HATA: Ayarlar kaydedilirken: {e}")
            return False
    def _save_users_data(self) -> bool:
        """ self.users_data listesini kullanici_giris.json dosyasına kaydeder. """
        try:
            filepath = resource_path('kullanici_giris.json')
            with open(filepath, 'w', encoding='utf-8') as f:
                json.dump(self.users_data, f, ensure_ascii=False, indent=2)
            print(f"Kullanıcı verisi '{filepath}' dosyasına kaydedildi.")
            return True
        except Exception as e:
            self.show_themed_messagebox('critical', "Kayıt Hatası", "Kullanıcı verileri kaydedilirken hata oluştu:", informative_text=str(e))
            print(f"HATA: Kullanıcı verisi kaydedilirken: {e}")
            return False
    def _load_users_data(self):
        """ kullanici_giris.json dosyasındaki kullanıcı listesini okur. """
        try:
            with open(resource_path('kullanici_giris.json'), 'r', encoding='utf-8') as f:
                self.users_data = json.load(f) # Listeyi doğrudan yükle
            if not isinstance(self.users_data, list) or not self.users_data:
                raise ValueError("JSON dosyası boş veya beklenen liste formatında değil.")
            # Her kullanıcının gerekli alanlara sahip olduğunu kontrol et (opsiyonel ama iyi pratik)
            for user in self.users_data:
                if "kullanici_adi" not in user or "sifre_hash" not in user:
                    raise ValueError("JSON içindeki kullanıcı verisi eksik alan içeriyor.")
            print(f"Bilgi: {len(self.users_data)} kullanıcı giriş bilgisi yüklendi.")
        except (FileNotFoundError, json.JSONDecodeError, ValueError, KeyError) as e:
            # QMessageBox.critical(self, "Giriş Hatası", f"Kullanıcı giriş bilgileri okunamadı!\nDosya: kullanici_giris.json\nHata: {e}\n\nUygulama kapatılacak.") # <<< ESKİ
            self.show_themed_messagebox(
                'critical',
                "Giriş Hatası", 
                "Kullanıcı giriş bilgileri okunamadı! Uygulama kapatılacak.", 
                informative_text=f"Dosya: kullanici_giris.json\nHata: {e}"
            ) # <<< YENİ
            self.users_data = [] # Hata durumunda listeyi boşalt
            # Uygulamanın başlangıç bloğunda kapatma kontrolü yapılacak
    def _load_visual_settings(self):
        """
        KULLANICIYA ÖZEL ayar dosyasını (örn: admin_settings.json) yükler.
        Eğer dosya yoksa, ana şablonu (visual_settings.json) kopyalar.
        """
        if not self.settings_path:
            print("HATA: Ayarlar yüklenemedi. self.settings_path ayarlanmamış.")
            self.visual_settings = {} # Boş ayarla
            return
        # Ana stil şablonunun yolu
        master_settings_path = resource_path('visual_settings.json')
        try:
            # 1. ÖNCE: KULLANICIYA ÖZEL ayar dosyasını (örn: admin_settings.json) yüklemeyi dene
            with open(self.settings_path, 'r', encoding='utf-8') as f:
                self.visual_settings = json.load(f)
            print(f"Kullanıcı ayarları yüklendi: {self.settings_path}")
        except FileNotFoundError:
            # 2. KULLANICI DOSYASI BULUNAMADI (YENİ KULLANICI):
            #    Ana (master) stil dosyasını (visual_settings.json) kopyala.
            print(f"UYARI: '{self.settings_path}' bulunamadı. Yeni kullanıcı için ana stil şablonu kopyalanıyor...")
            try:
                # Ana şablonu yükle
                with open(master_settings_path, 'r', encoding='utf-8') as f:
                    self.visual_settings = json.load(f) # Hafızaya ana stili yükle
                print(f"Ana stil şablonu '{master_settings_path}' yüklendi.")
                # Bu yeni kullanıcı için kurulumun tamamlanmadığını işaretle
                self.visual_settings["KurulumTamamlandi"] = False
                self.visual_settings["OkulAdi"] = ""
                # EKSİK OLAN ÖZELLİKLERİ EKLE ---
                self.visual_settings["OkulOzellikleri"] = {
                    "has_pansiyon": False,
                    "has_ozel_egitim": False,
                    "has_tasimali": False,
                    "has_staj": False
                    ,"has_atolye": False
                }
                # Ve bu ayarları KULLANICININ YENİ DOSYASINA (örn: admin_settings.json) kaydet
                self._save_visual_settings()
                print(f"Ana şablon, yeni kullanıcı için şuraya kopyalandı: '{self.settings_path}'")
            except FileNotFoundError:
                # 3. ANA STİL DOSYASI DA BULUNAMADI: (En kötü durum)
                print(f"KRİTİK HATA: Ana stil şablonu '{master_settings_path}' de bulunamadı. Varsayılanlar oluşturuluyor.")
                self.visual_settings = {
                    "KurulumTamamlandi": False, "OkulAdi": "",
                    "OkulOzellikleri": {
                        "has_pansiyon": False,
                        "has_ozel_egitim": False,
                        "has_tasimali": False
                    }
                }
                self._save_visual_settings() # En azından boş ayar dosyasını (örn: admin_settings.json) oluştur
            except Exception as e:
                print(f"Ana stil şablonu '{master_settings_path}' kopyalanırken hata oluştu: {e}")
                self.visual_settings = {} # Hata durumunda boşalt
        except (json.JSONDecodeError) as e:
            # 4. KULLANICI DOSYASI BOZUK:
            print(f"HATA: '{self.settings_path}' dosyası bozuk. {e}. Program varsayılanlarla açılacak.")
            self.show_themed_messagebox('critical', "Ayar Dosyası Bozuk",
                                        f"Ayar dosyanız ({os.path.basename(self.settings_path)}) bozuk.\n"
                                        "Program stil olmadan açılacak. Lütfen yedeği geri yükleyin veya ayarları sıfırlayın.",
                                        informative_text=str(e))
            self.visual_settings = {} # Hata durumunda boşalt
        except Exception as e:
             # 5. Diğer Hatalar
             print(f"UYARI: '{self.settings_path}' dosyası okunamadı. Hata: {e}")
             self.visual_settings = {} # Hata durumunda boşalt
    def _export_duty_to_excel(self):
        """ Güncel günlük nöbet programını Excel'e aktarır. (BAŞLIK VE KURAL EKLENDİ - v2) """
        if not self.current_daily_duty_schedule:
            self.show_themed_messagebox('warning', "Uyarı", "Excel'e aktarılacak oluşturulmuş bir nöbet programı bulunmuyor.")
            return
        # 1. Veri Hazırlama
        schedule_data = self.current_daily_duty_schedule
        start_date_str, end_date_str = self.current_duty_schedule_dates
        locations = sorted(self.duty_manager.locations, key=lambda loc: loc.order)
        days_tr = ["Pazartesi", "Salı", "Çarşamba", "Perşembe", "Cuma"]
        df_data = {}
        location_names = [loc.name for loc in locations]
        df_data["Nöbet Yeri"] = location_names # Bu sütun adı Kural #2 için kullanılacak
        for day_idx, day_name in enumerate(days_tr):
            day_teachers = []
            for loc in locations:
                teachers_list = schedule_data.get(day_idx, {}).get(loc.name, [])
                teachers_text = "\n".join(teachers_list) if teachers_list else "-"
                day_teachers.append(teachers_text)
            df_data[day_name] = day_teachers
        df = pd.DataFrame(df_data)
        # Kural #2: İndeks (Nöbet Yeri) sütununun başlığını ayarla
        df = df.set_index("Nöbet Yeri")
        df.index.name = "NÖBET YERLERİ" # <<< KURAL #2
        admin_row_data = {"NÖBET YERLERİ": "Nöbetçi İdareci"} # <<< KURAL #2
        admin_map = {a.idareci_id: a.ad_soyad for a in self.admins_temp}
        current_admin_assignments = {day: combo.currentData() for day, combo in self.admin_selectors.items()}
        for day_idx, day_name in enumerate(days_tr):
            admin_id = current_admin_assignments.get(day_idx, -1)
            admin_name = admin_map.get(admin_id, "-")
            admin_row_data[day_name] = admin_name
        # 2. Excel Dosyasını Oluştur ve Kaydet
        try:
            timestamp = datetime.now().strftime("%Y%m%d")
            # Tarih formatını (gg-aa-yyyy) dosya adına uygula
            safe_start_date = start_date_str.replace('/', '-') 
            default_filename = resource_path(f"Gunduz_Nobet_Programi_{self.current_username}_{safe_start_date}.xlsx")
            save_path, _ = QFileDialog.getSaveFileName(self, "Excel Dosyasını Kaydet", default_filename, "Excel Dosyaları (*.xlsx)")
            if not save_path: return
            with pd.ExcelWriter(save_path, engine='openpyxl') as writer:
                # --- YENİ BAŞLIKLAR (Kural #1 ve #3) ---
                # Ana tabloyu 4. satırdan başlat
                df.to_excel(writer, sheet_name='Nöbet Programı', index=True, header=True, startrow=3)
                workbook = writer.book
                worksheet = writer.sheets['Nöbet Programı']
                # Stil Tanımları
                title_font = Font(bold=True, name='Calibri', size=14)
                subtitle_font = Font(bold=True, name='Calibri', size=12)
                center_alignment_wrap = Alignment(horizontal='center', vertical='center', wrap_text=True)
                # Kural #1: Ana Başlık (A1)
                full_title_str, _ = self._get_full_duty_title(self.duty_period_selector, is_yurt=False)
                worksheet.merge_cells('A1:F1')
                title_cell = worksheet['A1']
                title_cell.value = full_title_str
                title_cell.font = title_font
                title_cell.alignment = center_alignment_wrap
                # Kural #3: Alt Başlık (A2)
                worksheet.merge_cells('A2:F2')
                subtitle_cell = worksheet['A2']
                subtitle_cell.value = "NÖBETÇİ ÖĞRETMENLER VE NÖBETÇİ İDARECİLER"
                subtitle_cell.font = subtitle_font
                subtitle_cell.alignment = center_alignment_wrap
                # Kural #6: Görseldeki yazıyı (A3) sil (Artık A3 boş veya gün başlığı)
                # (Eski A2'yi siliyoruz, artık Kural #1 ve #3 var)
                # --- BAŞLIK SONU ---
                # --- Stil Ayarları (Başlangıç satırı güncellendi) ---
                thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
                header_font = Font(bold=True, name='Calibri', size=11)
                cell_font = Font(name='Calibri', size=10)
                left_alignment_wrap = Alignment(horizontal='left', vertical='center', wrap_text=True)
                # Not: min_row=4 (gün başlık satırı) oldu
                for r_idx, row in enumerate(worksheet.iter_rows(min_row=4, max_row=worksheet.max_row, min_col=1, max_col=worksheet.max_column), 4):
                    is_header = (r_idx == 4)
                    for c_idx, cell in enumerate(row, 1):
                        cell.border = thin_border
                        cell.font = header_font if is_header else cell_font
                        cell.alignment = left_alignment_wrap if c_idx == 1 else center_alignment_wrap
                header_height = 30; row_height = 60
                worksheet.row_dimensions[4].height = header_height # Gün başlığı satırı
                for i in range(5, worksheet.max_row + 1):
                    worksheet.row_dimensions[i].height = row_height
                worksheet.column_dimensions['A'].width = 25
                for col_letter in ['B', 'C', 'D', 'E', 'F']:
                    worksheet.column_dimensions[col_letter].width = 20
                # İdareci Satırını Ekle
                admin_excel_row = [admin_row_data["NÖBET YERLERİ"]] + [admin_row_data[day] for day in days_tr]
                worksheet.append(admin_excel_row)
                admin_row_idx = worksheet.max_row
                worksheet.row_dimensions[admin_row_idx].height = header_height
                for c_idx, cell in enumerate(worksheet[admin_row_idx], 1):
                    cell.border = thin_border; cell.font = header_font
                    cell.alignment = left_alignment_wrap if c_idx == 1 else center_alignment_wrap
                # --- Kural #4: Bilgilendirme Metni Ekle ---
                worksheet.append([]) # Boş satır ekle
                info_row_idx = worksheet.max_row
                worksheet.merge_cells(f'A{info_row_idx}:F{info_row_idx}')
                info_cell = worksheet[f'A{info_row_idx}']
                info_cell.value = "Yukarıda yazılı günde ve yerde Nöbetçi Öğretmen olarak görevlendirildiniz."
                info_cell.font = Font(name='Calibri', size=11, bold=True, italic=True)
                info_cell.alignment = Alignment(horizontal='center', vertical='center')
                worksheet.row_dimensions[info_row_idx].height = 25
                # --- Kural #4 Sonu ---
                # --- Kural #5: Görevleri Ekle ---
                if hasattr(self, 'teacher_duties_label'):
                    worksheet.append([]) # Boş satır ekle
                    rules_text = self.teacher_duties_label.text().strip()
                    rules_row_idx = worksheet.max_row + 1
                    worksheet.merge_cells(f'A{rules_row_idx}:F{rules_row_idx}')
                    rules_cell = worksheet[f'A{rules_row_idx}']
                    # Metni Markdown'dan temizle
                    rules_text = rules_text.replace("**", "").replace("*", "")
                    rules_cell.value = rules_text
                    rules_cell.font = Font(name='Calibri', size=9, italic=False)
                    rules_cell.alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)
                    line_count = rules_text.count('\n') + 1
                    worksheet.row_dimensions[rules_row_idx].height = max(line_count * 15, 30)
                # --- Kural #5 Sonu ---
            self.show_themed_messagebox('information', "Başarılı", "Nöbet programı başarıyla Excel'e aktarıldı.", informative_text=save_path)
        except Exception as e:
            self.show_themed_messagebox('critical', "Excel Aktarma Hatası", "Excel dosyası oluşturulurken hata oluştu:", informative_text=str(e))
            import traceback
            traceback.print_exc()
    def handle_print_duty_schedule(self):
        """ Nöbet programını A4 yatay formatında QGraphicsScene kullanarak yazdırır. (BAŞLIKLAR EKLENDİ - v2) """
        table_widget = self.monthly_duty_table # Veri alınacak tablo
        if table_widget.rowCount() == 0:
            self.show_themed_messagebox('warning', "Uyarı", "Yazdırılacak nöbet programı bulunmuyor.")
            return
        # --- VERİ HAZIRLAMA (Değişiklik yok) ---
        days_tr = ["Pazartesi", "Salı", "Çarşamba", "Perşembe", "Cuma"]
        num_rows = table_widget.rowCount()
        num_cols = table_widget.columnCount()
        table_data = [['' for _ in range(num_cols)] for _ in range(num_rows)]
        for r in range(num_rows):
            for c in range(num_cols):
                item = table_widget.item(r, c)
                if item: table_data[r][c] = item.text()
        vertical_headers = [table_widget.verticalHeaderItem(r).text() for r in range(num_rows)]
        admin_map = {a.idareci_id: a.ad_soyad for a in self.admins_temp}
        current_admin_assignments = {day: combo.currentData() for day, combo in self.admin_selectors.items()}
        admin_names = [admin_map.get(current_admin_assignments.get(day_idx, -1), "-") for day_idx in range(len(days_tr))]
        # Kural #5: Görev metnini (Markdown'dan temizleyerek) al
        duties_text = "Görev metni yüklenemedi."
        if hasattr(self, 'teacher_duties_label'):
            duties_text = self.teacher_duties_label.text().replace("**", "").replace("*", "")
        # --- VERİ HAZIRLAMA SONU ---
        # --- Sahne ve Yazıcı Ayarları ---
        scene_width = 1272 # A4 Yatay'a benzer bir oran (1272 x 900)
        scene_height = 900 
        margin_pts = 40 # Kenar boşluğunu biraz artıralım
        scene = QGraphicsScene(0, 0, scene_width, scene_height)
        scene.setBackgroundBrush(QBrush(Qt.GlobalColor.white))
        pen = QPen(Qt.GlobalColor.black)
        # --- Font Tanımlamaları ---
        title_font = QFont("Arial", 14, QFont.Weight.Bold)
        subtitle_font = QFont("Arial", 12, QFont.Weight.Bold) # Kural #3 için
        info_font = QFont("Arial", 10, QFont.Weight.Bold, italic=True) # Kural #4 için
        header_font = QFont("Arial", 10, QFont.Weight.Bold)
        location_font = QFont("Arial", 9, QFont.Weight.Bold)
        cell_font = QFont("Arial", 8)
        admin_header_font = QFont("Arial", 9, QFont.Weight.Bold)
        admin_name_font = QFont("Arial", 8)
        duties_font = QFont("Arial", 7) # Kural #5 için
        # --- ÇİZİM İÇİN YARDIMCI FONKSİYONLAR (Değişiklik yok) ---
        def add_centered_text(scene, text, rect, font, color=Qt.GlobalColor.black):
            text_item = scene.addText(text, font); text_item.setDefaultTextColor(color)
            text_rect = text_item.boundingRect()
            text_item.setPos(rect.left() + (rect.width() - text_rect.width()) / 2, rect.top() + (rect.height() - text_rect.height()) / 2)
            return text_item
        def add_wrapped_text(scene, text, rect, font, color=Qt.GlobalColor.black):
            text_item = scene.addText(text, font); text_item.setDefaultTextColor(color)
            text_item.setTextWidth(rect.width()); text_item.setPos(rect.topLeft())
            return text_item
        # --- YENİ KOD BAŞLANGICI: BAŞLIKLARI ÇİZ (Kural #1, #3, #6) ---
        current_y = margin_pts
        # Kural #1: Ana Başlık
        full_title_str, _ = self._get_full_duty_title(self.duty_period_selector, is_yurt=False)
        okul_adi_item = scene.addText(full_title_str, title_font)
        okul_adi_item.setDefaultTextColor(Qt.GlobalColor.black)
        okul_adi_x = (scene_width - okul_adi_item.boundingRect().width()) / 2.0
        okul_adi_item.setPos(okul_adi_x, current_y)
        current_y += 30
        # Kural #3: Alt Başlık
        alt_baslik_str = "NÖBETÇİ ÖĞRETMENLER VE NÖBETÇİ İDARECİLER"
        alt_baslik_item = scene.addText(alt_baslik_str, subtitle_font)
        alt_baslik_item.setDefaultTextColor(Qt.GlobalColor.black)
        alt_baslik_x = (scene_width - alt_baslik_item.boundingRect().width()) / 2.0
        alt_baslik_item.setPos(alt_baslik_x, current_y)
        current_y += 40 # Tablo ile başlık arasına boşluk koy
        # --- TABLO BOYUTLARI VE KONUMLARI ---
        header_height = 35; admin_row_height = 25; location_col_width = 150; row_height = 40; vertical_spacing = 10
        draw_width = scene_width - (2 * margin_pts);
        day_col_width = (draw_width - location_col_width) / num_cols if num_cols > 0 else 0
        table_total_width = location_col_width + (day_col_width * num_cols)
        table_x = margin_pts + (draw_width - table_total_width) / 2
        # YENİ KOD: 'table_y' artık 'current_y'den başlamalı
        table_y = current_y 
        # --- TABLO BAŞLIĞINI (GÜNLER) ÇİZ ---
        current_x = table_x + location_col_width
        for c, day_name in enumerate(days_tr):
            cell_rect = QRectF(current_x, table_y, day_col_width, header_height)
            scene.addRect(cell_rect, pen); add_centered_text(scene, day_name, cell_rect, header_font)
            current_x += day_col_width
        # Kural #2: Sol Üst Köşe
        location_header_rect = QRectF(table_x, table_y, location_col_width, header_height)
        scene.addRect(location_header_rect, pen)
        self.add_centered_text(scene, "NÖBET YERLERİ", location_header_rect, header_font) # <<< DEĞİŞİKLİK
        # --- TABLO İÇERİĞİNİ VE YER BAŞLIKLARINI ÇİZ (Değişiklik yok) ---
        current_y = table_y + header_height
        for r in range(num_rows):
            location_rect = QRectF(table_x, current_y, location_col_width, row_height)
            scene.addRect(location_rect, pen); self.add_centered_text(scene, vertical_headers[r], location_rect, location_font) # <<< DEĞİŞİKLİK
            current_x = table_x + location_col_width
            for c in range(num_cols):
                cell_rect = QRectF(current_x, current_y, day_col_width, row_height)
                scene.addRect(cell_rect, pen); self.add_wrapped_text(scene, table_data[r][c], cell_rect.adjusted(5, 5, -5, -5), cell_font) # <<< DEĞİŞİKLİK
                current_x += day_col_width
            current_y += row_height
        # --- İDARECİ SATIRINI ÇİZ (Değişiklik yok) ---
        admin_header_rect = QRectF(table_x, current_y, location_col_width, admin_row_height)
        scene.addRect(admin_header_rect, pen); self.add_centered_text(scene, "Nöbetçi İdareci", admin_header_rect, admin_header_font) # <<< DEĞİŞİKLİK
        current_x = table_x + location_col_width
        for c in range(num_cols):
            cell_rect = QRectF(current_x, current_y, day_col_width, admin_row_height)
            scene.addRect(cell_rect, pen); self.add_centered_text(scene, admin_names[c], cell_rect, admin_name_font) # <<< DEĞİŞİKLİK
            current_x += day_col_width
        current_y += admin_row_height
        # --- Kural #4: Bilgilendirme Metni Ekle ---
        current_y += vertical_spacing
        info_text = "Yukarıda yazılı günde ve yerde Nöbetçi Öğretmen olarak görevlendirildiniz."
        info_rect = QRectF(table_x, current_y, table_total_width, 25) # Yükseklik 25
        self.add_centered_text(scene, info_text, info_rect, info_font) # <<< DEĞİŞİKLİK
        current_y += 25 # Yükseklik kadar artır
        # --- Kural #4 Sonu ---
        # --- GÖREV METNİNİ ÇİZ (Kural #5) ---
        duties_y = current_y + vertical_spacing
        duties_available_height = scene_height - margin_pts - duties_y
        if duties_available_height > 10:
            duties_rect = QRectF(table_x, duties_y, table_total_width, duties_available_height)
            self.add_wrapped_text(scene, duties_text, duties_rect, duties_font)
        # --- Sahneyi Yazdır ---
        self.handle_print_scene(scene, QPageLayout.Orientation.Landscape)
    def _generate_class_schedule_scene(self, class_id_override=None):
        """
        Belirtilen sınıf ID'si için bir QGraphicsScene oluşturur ve DÖNDÜRÜR.
        (v4 - Toplam Ders Sayısı Düzeltildi)
        """
        class_id = class_id_override if class_id_override is not None else self.schedule_class_selector.currentData()
        if not class_id or class_id == -1:
            if class_id_override is None:
                 self.show_themed_messagebox('warning', "Uyarı", "Lütfen yazdırmak için bir sınıf seçin.")
            return QGraphicsScene(0, 0, self.PAGE_WIDTH, self.PAGE_HEIGHT)
        try:
            # --- VERİ ALMA ---
            try:
                sinif_obj = next(c for c in self.classes_temp if c.sinif_id == class_id)
            except StopIteration:
                sinif_obj_ad = f"Sınıf ID: {class_id} (Silinmiş)"
                guidance_teacher_name = "[Bilinmiyor]"
            else:
                sinif_obj_ad = str(sinif_obj)
                guidance_teacher_name = database.get_guidance_teacher_for_class(class_id) or "[Belirtilmemiş]"
            all_courses_lookup = {c.ders_id: c for c in self.courses_temp}
            all_teachers_lookup = {t.ogretmen_id: t for t in self.teachers_temp}
            schedule_grid = self.scheduler_logic.solution_by_class_temp.get(class_id)
            # --- VERİ ALMA SONU ---
            layout_settings = self.visual_settings.get('SayfaDuzeni', {})
            scene_width = self.PAGE_WIDTH
            scene_height = self.PAGE_HEIGHT
            # --- YATAY ORTALAMA İÇİN KENAR BOŞLUKLARI ---
            sol_kenar_bosluk = 40
            sag_kenar_bosluk = 40
            kullanilabilir_genislik = scene_width - sol_kenar_bosluk - sag_kenar_bosluk
            baslik_y_pos = layout_settings.get('baslik_Y_Pos', 30)
            basliklar_arasi_bosluk = layout_settings.get('basliklar_Arasi_Bosluk', 25)
            bilgi_paneli_y_offset = layout_settings.get('bilgiPaneli_Y_Offset', baslik_y_pos + basliklar_arasi_bosluk * 2 + 10)
            bilgi_paneli_icerik_dikey_bosluk = layout_settings.get('bilgiPaneli_Icerik_Dikey_Bosluk', 20)
            ana_tablo_y_offset = layout_settings.get('anaTablo_Y_Offset', bilgi_paneli_y_offset + bilgi_paneli_icerik_dikey_bosluk * 2 + 15)
            ana_tablo_baslik_yuksekligi = layout_settings.get('anaTablo_Baslik_Yuksekligi', 45)
            ana_tablo_satir_yuksekligi = layout_settings.get('anaTablo_Satir_Yuksekligi', 38)
            tablo_toplamders_arasi_bosluk = layout_settings.get('tablo_ToplamDers_Arasi_Bosluk', 10)
            toplamders_lejant_arasi_bosluk = layout_settings.get('toplamDers_Lejant_Arasi_Bosluk', 10)
            imza_alttan_bosluk = layout_settings.get('imza_Alttan_Bosluk', 60)
            scene = QGraphicsScene(0, 0, scene_width, scene_height)
            scene.setBackgroundBrush(QBrush(Qt.GlobalColor.white))
            pen = QPen(Qt.GlobalColor.black)
            # --- Font Tanımlamaları ---
            title_font = QFont("Arial", 12, QFont.Weight.Bold)
            subtitle_font = QFont("Arial", 11)
            info_font = QFont("Arial", 10, QFont.Weight.Bold)
            signature_font = QFont("Arial", 10)
            header_font = QFont("Arial", 8, QFont.Weight.Bold)
            cell_font = QFont("Arial", 7)
            legend_header_font = QFont("Arial", 7, QFont.Weight.Bold)
            legend_cell_font = QFont("Arial", 7)
            header_font_bold = QFont("Arial", 8, QFont.Weight.Bold)
            # --- Başlık ve Bilgi Paneli Çizimi ---
            y_pos = baslik_y_pos
            okul_adi_str = self.visual_settings.get("OkulAdi", "OKUL ADI GİRİLMEDİ").upper()
            okul_adi_item = scene.addText(okul_adi_str, title_font)
            okul_adi_item.setDefaultTextColor(Qt.GlobalColor.black)
            okul_adi_x = sol_kenar_bosluk + (kullanilabilir_genislik - okul_adi_item.boundingRect().width()) / 2.0
            okul_adi_item.setPos(okul_adi_x, y_pos)
            y_pos += basliklar_arasi_bosluk
            sayfa_basligi_item = scene.addText("HAFTALIK SINIF DERS PROGRAMI", subtitle_font)
            sayfa_basligi_item.setDefaultTextColor(Qt.GlobalColor.black)
            sayfa_basligi_x = sol_kenar_bosluk + (kullanilabilir_genislik - sayfa_basligi_item.boundingRect().width()) / 2.0
            sayfa_basligi_item.setPos(sayfa_basligi_x, y_pos)
            y_pos = bilgi_paneli_y_offset
            sinif_adi_item = scene.addText(f"Sınıfın Adı : {sinif_obj_ad}", info_font)
            sinif_adi_item.setDefaultTextColor(Qt.GlobalColor.black)
            sinif_adi_item.setPos(sol_kenar_bosluk, y_pos)
            current_date = date.today().strftime("%d/%m/%Y")
            tarih_item = scene.addText(f"Tarih : {current_date}", info_font)
            tarih_item.setDefaultTextColor(Qt.GlobalColor.black)
            tarih_item.setPos(scene_width - sag_kenar_bosluk - tarih_item.boundingRect().width(), y_pos)
            y_pos += bilgi_paneli_icerik_dikey_bosluk
            sinif_rh_item = scene.addText(f"Sınıf Rehber Öğretmeni : {guidance_teacher_name}", info_font)
            sinif_rh_item.setDefaultTextColor(Qt.GlobalColor.black)
            sinif_rh_item.setPos(sol_kenar_bosluk, y_pos)
            # --- Ana Program Çizelgesi Çizimi ---
            table_x = sol_kenar_bosluk
            table_y = ana_tablo_y_offset
            table_w = kullanilabilir_genislik
            header_h = ana_tablo_baslik_yuksekligi
            row_h = ana_tablo_satir_yuksekligi
            num_days = self.num_schedule_days
            num_periods = self.num_schedule_periods
            gunler_base = ["PZTS", "SALI", "ÇARŞ", "PERŞ", "CUMA", "CMTS", "PAZR"]
            gunler = gunler_base[:num_days]
            saatler_raw_full = self.period_times_list
            saatler_raw = saatler_raw_full[:num_periods]
            saatler_data = [(i + 1, start, end) for i, (start, end) in enumerate(saatler_raw)]
            gun_sutun_genisligi = 50
            ders_sutun_genisligi = (table_w - gun_sutun_genisligi) / num_periods if num_periods > 0 else 0
            col_widths = [gun_sutun_genisligi] + [ders_sutun_genisligi] * num_periods
            current_x = table_x
            scene.addRect(current_x, table_y, col_widths[0], header_h, pen)
            gun_baslik_item = scene.addText("GÜN", header_font_bold)
            gun_baslik_item.setDefaultTextColor(Qt.GlobalColor.black)
            gun_baslik_y = table_y + (header_h - gun_baslik_item.boundingRect().height()) / 2
            gun_baslik_x = current_x + (col_widths[0] - gun_baslik_item.boundingRect().width()) / 2
            gun_baslik_item.setPos(gun_baslik_x, gun_baslik_y)
            current_x += col_widths[0]
            for i, (num, start, end) in enumerate(saatler_data):
                col_index = i + 1; col_width = col_widths[col_index]
                scene.addRect(current_x, table_y, col_width, header_h, pen)
                line_height = 11; padding_top = 4
                num_item = scene.addText(str(num), header_font_bold); num_item.setDefaultTextColor(Qt.GlobalColor.black)
                num_x = current_x + (col_width - num_item.boundingRect().width()) / 2; num_y = table_y + padding_top
                num_item.setPos(num_x, num_y)
                start_item = scene.addText(start, header_font); start_item.setDefaultTextColor(Qt.GlobalColor.black)
                start_x = current_x + (col_width - start_item.boundingRect().width()) / 2; start_y = num_y + line_height
                start_item.setPos(start_x, start_y)
                end_item = scene.addText(end, header_font); end_item.setDefaultTextColor(Qt.GlobalColor.black)
                end_x = current_x + (col_width - end_item.boundingRect().width()) / 2; end_y = start_y + line_height
                end_item.setPos(end_x, end_y)
                current_x += col_width
            num_days_in_schedule = len(gunler)
            if schedule_grid:
                for r in range(num_days_in_schedule):
                    current_y_row = table_y + header_h + (r * row_h)
                    current_x = table_x
                    scene.addRect(current_x, current_y_row, col_widths[0], row_h, pen)
                    gun_item = scene.addText(gunler[r], header_font)
                    gun_item.setDefaultTextColor(Qt.GlobalColor.black)
                    text_rect = gun_item.boundingRect(); new_x = current_x + (col_widths[0] - text_rect.width()) / 2.0; new_y = current_y_row + (row_h - text_rect.height()) / 2.0
                    gun_item.setPos(new_x, new_y)
                    current_x += col_widths[0]
                    for c in range(num_periods):
                        scene.addRect(current_x, current_y_row, col_widths[c+1], row_h, pen)
                        entries = schedule_grid.get(r, {}).get(c, []) if schedule_grid else []
                        if entries:
                            first_entry = entries[0]; ders = all_courses_lookup.get(first_entry.course_id); ders_kisaltma = ders.kisaltma if ders else "???"
                            teacher_surnames = []
                            for entry in entries:
                                ogretmen = all_teachers_lookup.get(entry.teacher_id)
                                if ogretmen:
                                    try: teacher_surnames.append(ogretmen.ad_soyad.split(' ')[-1])
                                    except IndexError: teacher_surnames.append(ogretmen.ad_soyad)
                            if len(teacher_surnames) == 1: cell_text = f"{ders_kisaltma}\n{teacher_surnames[0]}"
                            elif len(teacher_surnames) == 2: cell_text = f"{ders_kisaltma}\n{teacher_surnames[0]}\n{teacher_surnames[1]}"
                            else: cell_text = f"{ders_kisaltma}\n{','.join(sorted(teacher_surnames))}"
                            cell_item = scene.addText(cell_text, cell_font)
                            cell_item.setDefaultTextColor(Qt.GlobalColor.black)
                            new_x = current_x + 5; new_y = current_y_row + 5
                            cell_item.setPos(new_x, new_y)
                        current_x += col_widths[c+1]
            else: 
                for r in range(num_days_in_schedule):
                    current_y_row = table_y + header_h + (r * row_h)
                    current_x = table_x
                    scene.addRect(current_x, current_y_row, col_widths[0], row_h, pen)
                    gun_item = scene.addText(gunler[r], header_font); gun_item.setDefaultTextColor(Qt.GlobalColor.black)
                    text_rect = gun_item.boundingRect(); new_x = current_x + (col_widths[0] - text_rect.width()) / 2.0; new_y = current_y_row + (row_h - text_rect.height()) / 2.0
                    gun_item.setPos(new_x, new_y)
                    current_x += col_widths[0]
                    for c in range(num_periods):
                        scene.addRect(current_x, current_y_row, col_widths[c+1], row_h, pen)
                        current_x += col_widths[c+1]
            current_y = table_y + header_h + (num_days_in_schedule * row_h) + tablo_toplamders_arasi_bosluk
            # --- YENİ YÖNTEM: Veritabanından Doğru Sayıyı Al ---
            try:
                assigned_courses_for_print = database.get_courses_for_class(class_id)
                total_lessons_db = sum(c.haftalik_saat for c in assigned_courses_for_print)
            except:
                total_lessons_db = 0
            # total_lessons yerine total_lessons_db değişkenini kullan
            total_ders_item = scene.addText(f"TOPLAM DERS SAATİ: {total_lessons_db}", info_font)
            total_ders_item.setDefaultTextColor(Qt.GlobalColor.black)
            total_ders_item.setPos(table_x, current_y)
            legend_data = self.get_legend_data_for_class(class_id)
            if legend_data:
                legend_y = current_y + toplamders_lejant_arasi_bosluk
                legend_row_h = 20; legend_w = table_w; legend_x = table_x
                legend_col_widths = [legend_w * 0.5, legend_w * 0.1, legend_w * 0.4]
                current_x = legend_x
                headers = ["DERSİN ADI", "H.D.S.", "ÖĞRETMENİN ADI"]
                for i, header_text in enumerate(headers):
                    scene.addRect(current_x, legend_y, legend_col_widths[i], legend_row_h, pen)
                    text_item = scene.addText(header_text, legend_header_font); text_item.setDefaultTextColor(Qt.GlobalColor.black)
                    text_item.setPos(current_x + 5, legend_y + 4)
                    current_x += legend_col_widths[i]
                max_legend_rows = 18
                for r, data in enumerate(legend_data[:max_legend_rows]):
                    current_y_row = legend_y + ((r + 1) * legend_row_h)
                    current_x = legend_x
                    scene.addRect(current_x, current_y_row, legend_col_widths[0], legend_row_h, pen)
                    text_item = scene.addText(data["ders_bilgi"], legend_cell_font); text_item.setDefaultTextColor(Qt.GlobalColor.black)
                    text_item.setPos(current_x + 5, current_y_row + 4)
                    current_x += legend_col_widths[0]
                    scene.addRect(current_x, current_y_row, legend_col_widths[1], legend_row_h, pen)
                    text_item = scene.addText(str(data["hds"]), legend_cell_font); text_item.setDefaultTextColor(Qt.GlobalColor.black)
                    hds_x = current_x + (legend_col_widths[1] - text_item.boundingRect().width()) / 2
                    text_item.setPos(hds_x, current_y_row + 4)
                    current_x += legend_col_widths[1]
                    scene.addRect(current_x, current_y_row, legend_col_widths[2], legend_row_h, pen)
                    text_item = scene.addText(data["ogretmenler"], legend_cell_font); text_item.setDefaultTextColor(Qt.GlobalColor.black)
                    text_item.setPos(current_x + 5, current_y_row + 4)
                current_y = legend_y + ((len(legend_data[:max_legend_rows]) + 1) * legend_row_h)
            imza_y = scene_height - imza_alttan_bosluk
            yardimci_adi = self.class_sig_yardimci_selector.currentText()
            mudur_adi = self.class_sig_mudur_selector.currentText()
            if yardimci_adi == "[İdareci Seçiniz]": yardimci_adi = ""
            if mudur_adi == "[İdareci Seçiniz]": mudur_adi = ""
            m_yardimcisi_item = scene.addText(f"{yardimci_adi}\nMüdür Yardımcısı", signature_font)
            m_yardimcisi_item.setDefaultTextColor(Qt.GlobalColor.black)
            m_yardimcisi_item.setPos(sol_kenar_bosluk + 10, imza_y)
            mudur_item = scene.addText(f"{mudur_adi}\nOkul Müdürü", signature_font)
            mudur_item.setDefaultTextColor(Qt.GlobalColor.black)
            mudur_item.setPos(scene_width - sag_kenar_bosluk - mudur_item.boundingRect().width() - 10, imza_y)
            return scene
        except StopIteration as e: 
            if class_id_override is None:
                 self.show_themed_messagebox('critical', "Hata (StopIteration)", f"Seçilen sınıf ID'si ({class_id}) 'classes_temp' listesinde bulunamadı.", informative_text=str(e))
            return QGraphicsScene(0, 0, self.PAGE_WIDTH, self.PAGE_HEIGHT)
        except Exception as e:
            if class_id_override is None:
                 self.show_themed_messagebox('critical', "Hata", "Yazdırma verileri hazırlanırken hata:", informative_text=str(e))
            import traceback
            traceback.print_exc()
            return QGraphicsScene(0, 0, self.PAGE_WIDTH, self.PAGE_HEIGHT)
    def handle_print_class_schedule(self):
        """
        SADECE seçili olan sınıfın programını yazdırır.
        (v2 - 2x Büyütme Testi için Özel Yazdırma Mantığı içerir)
        """
        class_id = self.schedule_class_selector.currentData()
        if not class_id or class_id == -1:
             self.show_themed_messagebox('warning', "Uyarı", "Lütfen yazdırmak için bir sınıf seçin.")
             return
        # 1. Sahneyi normal şekilde oluştur (Kenar boşlukları 40px olarak ayarlandı)
        scene = self._generate_class_schedule_scene(class_id)
        if not scene:
            return
        # 2. Yazıcıyı Ayarla (handle_print_scene'den kopyalandı)
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        page_size = QPageSize(QPageSize.PageSizeId.A4)
        printer.setPageSize(page_size)
        printer.setPageOrientation(QPageLayout.Orientation.Portrait)
        margin_mm = 10
        printer.setPageMargins(QMarginsF(margin_mm, margin_mm, margin_mm, margin_mm), QPageLayout.Unit.Millimeter)
        preview_dialog = QPrintPreviewDialog(printer, self)
        # 3. Özel Boyutlandırma ile Yazdırma Fonksiyonu
        def paint_requested_TEST(p): # p = printer objesi
            painter = QPainter()
            if painter.begin(p):
                try:
                    target_rect = p.pageRect(QPrinter.Unit.Point)
                    source_rect = scene.sceneRect() # 900 x 1272
                    if source_rect.width() <= 0 or source_rect.height() <= 0:
                        painter.end()
                        return
                    # --- 2X BÜYÜTME TESTİ BURADA ---
                    # Normal ölçek (sayfaya sığdır)
                    x_scale_normal = target_rect.width() / source_rect.width()
                    # Test ölçeği (normalin 2 katı)
                    scale_factor = x_scale_normal * 1.7
                    # Yeni ölçeğe göre yatayda ortala
                    target_x = (target_rect.width() - source_rect.width() * scale_factor) / 2.0
                    # Dikeyde üste yasla
                    target_y = 0.0 
                    # --- TEST SONU ---
                    painter.save()
                    painter.translate(target_rect.left(), target_rect.top())
                    painter.translate(target_x, target_y)
                    painter.scale(scale_factor, scale_factor)
                    scene.render(painter) 
                    painter.restore()
                except Exception as e:
                    print(f"HATA: 2x Test yazdırma sırasında: {e}")
                    import traceback
                    traceback.print_exc()
                finally:
                    if painter.isActive(): 
                        painter.end()
            else:
                print("HATA: paint_requested_TEST içinde painter başlatılamadı!")
        preview_dialog.paintRequested.connect(paint_requested_TEST)
        preview_dialog.setWindowState(Qt.WindowState.WindowMaximized)
        preview_dialog.exec()
    def handle_print_ALL_class_schedules(self):
        """TÜM sınıfların programlarını (her biri ayrı sayfada) yazdırır."""
        # Yazdırılacak sınıf ID'lerini al
        all_class_ids = sorted(list(self.scheduler_logic.solution_by_class_temp.keys()))
        if not all_class_ids:
            self.show_themed_messagebox('warning', "Uyarı", "Yazdırılacak program verisi bulunamadı.")
            return
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        page_size = QPageSize(QPageSize.PageSizeId.A4)
        printer.setPageSize(page_size)
        printer.setPageOrientation(QPageLayout.Orientation.Portrait)
        margin_mm = 10
        printer.setPageMargins(QMarginsF(margin_mm, margin_mm, margin_mm, margin_mm), QPageLayout.Unit.Millimeter)
        preview_dialog = QPrintPreviewDialog(printer, self)
        def paint_requested_handler(p): # p = printer
            painter = QPainter()
            if not painter.begin(p):
                print("HATA: Toplu sınıf yazdırma için QPainter başlatılamadı!")
                return
            try:
                for i, class_id in enumerate(all_class_ids):
                    if i > 0:
                        p.newPage()
                    # 1. O sınıf için sahneyi YENİ yardımcı fonksiyondan oluştur
                    scene = self._generate_class_schedule_scene(class_id)
                    # 2. Sahneyi QPainter'a render et
                    target_rect = p.pageRect(QPrinter.Unit.Point)
                    source_rect = scene.sceneRect()
                    if source_rect.width() <= 0 or source_rect.height() <= 0: continue
                    # 3. YATAY ORTALA (GENİŞLİĞE SIĞDIR) VE ÜSTE YASLA
                    x_scale = target_rect.width() / source_rect.width()
                    scale_factor = x_scale * 1.7
                    target_x = (target_rect.width() - source_rect.width() * scale_factor) / 2.0
                    target_y = 0.0 # Üste yasla
                    # --- DÜZELTME SONU ---
                    painter.save()
                    painter.translate(target_rect.left(), target_rect.top())
                    painter.translate(target_x, target_y)
                    painter.scale(scale_factor, scale_factor)
                    scene.render(painter)
                    painter.restore()
            except Exception as e:
                print(f"HATA: Toplu sınıf yazdırma sırasında: {e}")
                import traceback
                traceback.print_exc()
            finally:
                if painter.isActive():
                    painter.end()
        preview_dialog.paintRequested.connect(paint_requested_handler)
        preview_dialog.setWindowState(Qt.WindowState.WindowMaximized)
        preview_dialog.exec()
    # YENİ FONKSİYON 3: Tüm Öğretmenleri Toplu Yazdırma
    def handle_print_ALL_teacher_schedules(self):
        """
        TÜM öğretmenlerin programlarını (her biri ayrı A4 sayfada, TEK KOPYA) yazdırır.
        """
        all_teacher_ids = sorted(list(self.scheduler_logic.solution_by_teacher_temp.keys()))
        if not all_teacher_ids:
            self.show_themed_messagebox('warning', "Uyarı", "Yazdırılacak program verisi bulunamadı.")
            return
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        page_size = QPageSize(QPageSize.PageSizeId.A4) # DOĞRU YAZIM
        printer.setPageSize(page_size)
        printer.setPageOrientation(QPageLayout.Orientation.Portrait)
        margin_mm = 10
        printer.setPageMargins(QMarginsF(margin_mm, margin_mm, margin_mm, margin_mm), QPageLayout.Unit.Millimeter)
        preview_dialog = QPrintPreviewDialog(printer, self)
        def paint_requested_handler(p): # p = printer
            painter = QPainter()
            if not painter.begin(p):
                print("HATA: Toplu öğretmen yazdırma için QPainter başlatılamadı!")
                return
            try:
                for i, teacher_id in enumerate(all_teacher_ids):
                    if i > 0:
                        p.newPage()
                    scene = self._generate_teacher_schedule_scene_DOUBLE(teacher_id)
                    target_rect = p.pageRect(QPrinter.Unit.Point)
                    source_rect = scene.sceneRect()
                    if source_rect.width() <= 0 or source_rect.height() <= 0: continue
                    # --- YATAY/DİKEY SIĞDIRMA DÜZELTMESİ (İsteğinize Göre) ---
                    x_scale = target_rect.width() / source_rect.width()
                    scale_factor = x_scale * 1.7 # Genişliğe sığdır ve 1.7x büyüt
                    target_x = (target_rect.width() - source_rect.width() * scale_factor) / 2.0
                    target_y = 0.0 # Üste yasla
                    # --- DÜZELTME SONU ---
                    painter.save()
                    painter.translate(target_rect.left(), target_rect.top())
                    painter.translate(target_x, target_y)
                    painter.scale(scale_factor, scale_factor)
                    scene.render(painter)
                    painter.restore()
            except Exception as e:
                print(f"HATA: Toplu öğretmen yazdırma sırasında: {e}")
            finally:
                if painter.isActive():
                    painter.end()
        preview_dialog.paintRequested.connect(paint_requested_handler)
        preview_dialog.setWindowState(Qt.WindowState.WindowMaximized)
        preview_dialog.exec()
    def handle_print_MASTER_SCHEDULE_HTML(self):        
            print("=" * 70)
            print("HTML Ana Tablo Yazdırma - v7 FINAL")
            print("=" * 70)
            # ========================================================================
            # MANUEL AYARLANIR PARAMETRELER
            # ========================================================================
            # --- Sayfa Ayarları ---
            PAGE_MARGIN_MM = 3  # Sayfa kenar boşlukları (milimetre)
            DAYS_PER_PAGE = 2   # Her sayfada kaç gün gösterilecek
            TEACHERS_PER_TABLE = 10 # Her tabloda (ve sayfada) kaç öğretmen olacak
            # --- Font Ayarları ---
            FONT_FAMILY = "Arial"
            TITLE_FONT_SIZE = 14  # Sayfa başlığı (pt)
            DAY_HEADER_FONT_SIZE = 11  # Gün başlıkları (pt)
            PERIOD_HEADER_FONT_SIZE = 8  # Ders saati numaraları (pt)
            TEACHER_NAME_FONT_SIZE = 8  # Öğretmen isimleri (pt)
            LESSON_FONT_SIZE = 7  # Ders hücreleri (pt)
            # --- Hücre Boyutları ---
            TEACHER_COLUMN_WIDTH = 120  # Öğretmen sütunu genişliği (px)
            PERIOD_COLUMN_WIDTH = 40  # Her ders saati sütunu genişliği (px)
            HEADER_ROW_HEIGHT = 30  # Gün başlık satırı yüksekliği (px)
            PERIOD_HEADER_HEIGHT = 25  # Ders saati başlık yüksekliği (px)
            LESSON_CELL_HEIGHT = 35  # Ders hücresi yüksekliği (px)
            # --- Padding ve Spacing ---
            CELL_PADDING_VERTICAL = 2  # Hücre dikey padding (px)
            CELL_PADDING_HORIZONTAL = 3  # Hücre yatay padding (px)
            TABLE_SPACING = 15  # Tablolar arası boşluk (px)
            # --- Renkler (Hex formatında) ---
            BACKGROUND_COLOR = "#FFFFFF"
            TEXT_COLOR = "#000000"
            TABLE_BORDER_COLOR = "#333333"
            DAY_HEADER_BG = "#A0A0A0"
            DAY_HEADER_TEXT = "#000000"
            PERIOD_HEADER_BG = "#D0D0D0"
            PERIOD_HEADER_TEXT = "#000000"
            TEACHER_CELL_BG = "#F5F5F5"
            TEACHER_CELL_TEXT = "#000000"
            LESSON_CELL_BG = "#FFFFFF"
            LESSON_CELL_TEXT = "#000000"
            EMPTY_CELL_BG = "#FAFAFA"
            # --- Kenarlık Kalınlığı ---
            TABLE_BORDER_WIDTH = 1  # px
            # ========================================================================
            # VERİ TOPLAMA
            # ========================================================================
            try:
                # self'ten verileri al
                all_teachers = sorted(self.teachers_temp, key=lambda t: t.ad_soyad)
                if not all_teachers:
                    self.show_themed_messagebox('warning', "Uyarı", "Programda hiç öğretmen bulunamadı.")
                    return
                schedule_data = self.scheduler_logic.solution_by_teacher_temp
                if not schedule_data:
                    self.show_themed_messagebox('warning', "Uyarı", 
                                            "Görüntülenecek oluşturulmuş bir ders programı bulunmuyor.")
                    return
                class_map = self.classes_temp_map
                course_map = self.courses_temp_map
                num_days = self.num_schedule_days
                num_periods = self.num_schedule_periods
                days_tr_full = ["Pazartesi", "Salı", "Çarşamba", "Perşembe", "Cuma", "Cumartesi", "Pazar"]
                days_tr = days_tr_full[:num_days]
                print(f"📊 Öğretmen sayısı: {len(all_teachers)}")
                print(f"📅 Gün sayısı: {num_days}")
                print(f"⏰ Ders saati sayısı: {num_periods}")
                print(f"📄 Sayfa başına gün sayısı: {DAYS_PER_PAGE}")
            except AttributeError as e:
                # self.xxx gibi bir özellik eksikse bu hata oluşur
                self.show_themed_messagebox('critical', "Veri Eksik Hatası", 
                                        "Yazdırma için gerekli veriler (örn: self.teachers_temp) bulunamadı:", 
                                        informative_text=str(e))
                traceback.print_exc()
                return
            except Exception as e:
                self.show_themed_messagebox('critical', "Veri Toplama Hatası", 
                                        "Yazdırma için veriler toplanırken bir hata oluştu:", 
                                        informative_text=str(e))
                traceback.print_exc()
                return
            # ========================================================================
            # HTML OLUŞTURMA
            # ========================================================================
            html = f"""<!DOCTYPE html>
    <html>
    <head>
        <meta charset="UTF-8">
        <title>Ana Ders Programı</title>
        <style>
            /* ============================================================
            SAYFA AYARLARI
            ============================================================ */
            @page {{
                size: A4 landscape;
                margin: {PAGE_MARGIN_MM}mm;
            }}
            * {{
                margin: 0;
                padding: 0;
                box-sizing: border-box;
            }}
            body {{
                font-family: '{FONT_FAMILY}', sans-serif;
                color: {TEXT_COLOR};
                background-color: {BACKGROUND_COLOR};
            }}
            /* ============================================================
            SAYFA BAŞLIĞI
            ============================================================ */
            .page-title {{
                text-align: center;
                font-size: {TITLE_FONT_SIZE}pt;
                font-weight: bold;
                color: {TEXT_COLOR};
                margin-bottom: {TABLE_SPACING}px;
                padding: 5px;
            }}
            /* ============================================================
            TABLO GENEL AYARLARI
            ============================================================ */
            table {{
                border-collapse: collapse;
                width: 100%;
                margin-bottom: {TABLE_SPACING}px;
                background-color: {BACKGROUND_COLOR};
                table-layout: fixed;  /* Sabit düzen */
            }}
            table, th, td {{
                border: {TABLE_BORDER_WIDTH}px solid {TABLE_BORDER_COLOR};
            }}
            /* ============================================================
            BAŞLIK HÜCRELERİ
            ============================================================ */
            th {{
                font-weight: bold;
                padding: {CELL_PADDING_VERTICAL}px {CELL_PADDING_HORIZONTAL}px;
                text-align: center;
                vertical-align: middle;
            }}
            /* Gün Başlıkları */
            th.day-header {{
                background-color: {DAY_HEADER_BG};
                color: {DAY_HEADER_TEXT};
                font-size: {DAY_HEADER_FONT_SIZE}pt;
                height: {HEADER_ROW_HEIGHT}px;
            }}
            /* Ders Saati Numaraları */
            th.period-header {{
                background-color: {PERIOD_HEADER_BG};
                color: {PERIOD_HEADER_TEXT};
                font-size: {PERIOD_HEADER_FONT_SIZE}pt;
                height: {PERIOD_HEADER_HEIGHT}px;
                width: {PERIOD_COLUMN_WIDTH}px;
            }}
            /* ============================================================
            VERİ HÜCRELERİ
            ============================================================ */
            td {{
                padding: {CELL_PADDING_VERTICAL}px {CELL_PADDING_HORIZONTAL}px;
                text-align: center;
                vertical-align: middle;
            }}
            /* Öğretmen İsmi Hücresi */
            td.teacher-name {{
                text-align: left;
                padding-left: 5px;
                padding-right: 5px;
                font-weight: bold;
                background-color: {TEACHER_CELL_BG};
                color: {TEACHER_CELL_TEXT};
                font-size: {TEACHER_NAME_FONT_SIZE}pt;
                width: {TEACHER_COLUMN_WIDTH}px;
                height: {LESSON_CELL_HEIGHT}px;
                line-height: 1.2;  /* Satır aralığı */
                word-wrap: break-word;  /* Uzun kelimeler bölünsün */
                overflow-wrap: break-word;
            }}
            /* Ders Hücresi */
            td.lesson-cell {{
                font-size: {LESSON_FONT_SIZE}pt;
                color: {LESSON_CELL_TEXT};
                background-color: {LESSON_CELL_BG};
                width: {PERIOD_COLUMN_WIDTH}px;
                height: {LESSON_CELL_HEIGHT}px;
                line-height: 1.3;  /* Satır aralığı */
                word-wrap: break-word;  /* Uzun içerik bölünsün */
                overflow-wrap: break-word;
                white-space: normal;  /* İçerik sarılabilir */
            }}
            /* Boş Hücre */
            td.empty-cell {{
                background-color: {EMPTY_CELL_BG};
            }}
            /* ============================================================
            SAYFA KESME AYARLARI
            ============================================================ */
            .page-break {{
                page-break-before: always;
            }}
            /* Yazdırma için özel ayarlar */
            @media print {{
                body {{
                    background-color: {BACKGROUND_COLOR};
                }}
                table {{
                    page-break-inside: auto;
                }}
                tr {{
                    page-break-inside: avoid;
                    page-break-after: auto;
                }}
            }}
        </style>
    </head>
    <body>
    """
            # Sayfa Başlığı
            okul_adi_str = self.visual_settings.get("OkulAdi", "OKUL ADI GİRİLMEDİ").upper()
            html += f'<div class="page-title">{okul_adi_str}<br>HAFTALIK ANA DERS PROGRAMI</div>\n\n'
            # ========================================================================
            # GÜNLERI GRUPLARA AYIR (Her sayfada DAYS_PER_PAGE gün)
            # ========================================================================
            day_groups = []
            for i in range(0, num_days, DAYS_PER_PAGE):
                day_groups.append(days_tr[i:i + DAYS_PER_PAGE])
            print(f"\n📑 Sayfa sayısı: {len(day_groups)}")
            for idx, group in enumerate(day_groups, 1):
                print(f"   Sayfa {idx}: {', '.join(group)}")
            # YENİ BÖLÜM: ÖĞRETMENLERİ GRUPLARA AYIR          
            teacher_groups = []
            for i in range(0, len(all_teachers), TEACHERS_PER_TABLE):
                teacher_groups.append(all_teachers[i:i + TEACHERS_PER_TABLE])
            print(f"🗂️ Öğretmen grupları (sayfa başına): {len(teacher_groups)}")
            page_counter = 0 # Toplam sayfa sayısını takip etmek için
            # ========================================================================
            # HER GRUP İÇİN BİR TABLO OLUŞTUR
            # ========================================================================
            for group_index, day_group in enumerate(day_groups): # <- Dış döngü
                for teacher_group_index, teacher_group in enumerate(teacher_groups): # <- İç döngü
                    # Yeni sayfa ekle (ilk sayfa hariç)
                    if page_counter > 0: # 'group_index > 0' idi
                        html += '<div class="page-break"></div>\n\n'
                    print(f"\n📋 Sayfa {page_counter + 1} oluşturuluyor (Günler: {', '.join(day_group)}, Öğretmen Grubu: {teacher_group_index + 1})")
                    # --- TABLO BAŞLANGIÇ ---
                    html += '<table>\n'
                    html += '<thead>\n'
                    # --- BAŞLIK SATIRI 1: GÜN BAŞLIKLARI ---
                    html += '<tr>\n'
                    html += '<th rowspan="2" class="teacher-name">Öğretmen<br>Adı Soyadı</th>\n'
                    for day_name in day_group:
                        html += f'<th colspan="{num_periods}" class="day-header">{day_name}</th>\n'
                    html += '</tr>\n'
                    # --- BAŞLIK SATIRI 2: DERS SAATİ NUMARALARI ---
                    html += '<tr>\n'
                    for _ in day_group:
                        for period_num in range(1, num_periods + 1):
                            html += f'<th class="period-header">{period_num}</th>\n'
                    html += '</tr>\n'
                    html += '</thead>\n'
                    # --- TABLO GÖVDESİ: ÖĞRETMEN SATIRLARI ---
                    html += '<tbody>\n'
                    for teacher in teacher_group: # 'all_teachers' idi
                        html += '<tr>\n'
                        # Öğretmen İsmi (İki satır: Ad / Soyad)
                        name_parts = teacher.ad_soyad.split()
                        if len(name_parts) >= 2:
                            # İlk kelime ad, kalanı soyad
                            first_name = name_parts[0]
                            last_name = ' '.join(name_parts[1:])
                            teacher_display = f"{first_name}<br>{last_name}"
                        else:
                            # Tek kelimeyse olduğu gibi göster
                            teacher_display = teacher.ad_soyad
                        html += f'<td class="teacher-name">{teacher_display}</td>\n'
                        # Öğretmen programını al
                        teacher_schedule = schedule_data.get(teacher.ogretmen_id, {})
                        # Her gün için hücreleri doldur
                        for day_name in day_group:
                            # Günün indeksini bul
                            day_idx = days_tr_full.index(day_name)
                            day_data = teacher_schedule.get(day_idx, {})
                            # Her ders saati için hücre oluştur
                            for period_idx in range(num_periods):
                                entry = day_data.get(period_idx)
                                if entry:
                                    # Ders varsa: İki satır (Sınıf / Ders)
                                    class_obj = class_map.get(entry.class_id)
                                    course_obj = course_map.get(entry.course_id)
                                    if class_obj and course_obj:
                                        class_name = str(class_obj)
                                        course_abbr = course_obj.kisaltma
                                        # İki satırlı format
                                        cell_content = f"{class_name}<br>{course_abbr}"
                                        html += f'<td class="lesson-cell">{cell_content}</td>\n'
                                    else:
                                        html += '<td class="lesson-cell">???<br>???</td>\n'
                                else:
                                    # Ders yoksa: Boş hücre
                                    html += '<td class="lesson-cell empty-cell"></td>\n'
                        html += '</tr>\n'
                    html += '</tbody>\n'
                    html += '</table>\n\n'
                    print(f"   ✅ Sayfa {page_counter + 1} tamamlandı")
                    page_counter += 1 # Sayfa sayacını artır
            # HTML Sonlandır
            html += """
    </body>
    </html>
    """
            print(f"\n✅ HTML oluşturuldu. Toplam boyut: {len(html):,} karakter")
            # ========================================================================
            # DEBUG: HTML DOSYASINI KAYDET
            # ========================================================================
            try:
                debug_html_path = resource_path("debug_master_schedule_v7.html")
                with open(debug_html_path, "w", encoding="utf-8") as f:
                    f.write(html)
                print(f"🐛 DEBUG: HTML dosyası kaydedildi: {debug_html_path}")
                print("   💡 Bu dosyayı bir tarayıcıda açarak içeriği kontrol edebilirsiniz.")
            except Exception as e:
                print(f"⚠️  DEBUG: HTML dosyası kaydedilemedi: {e}")
            # ========================================================================
            # YAZICIYA GÖNDER
            # ========================================================================
            try:
                print("\n🖨️  Yazdırma işlemi başlatılıyor...")
                # Yazıcı ayarları
                printer = QPrinter(QPrinter.PrinterMode.HighResolution)
                printer.setPageSize(QPageSize(QPageSize.PageSizeId.A4))
                printer.setPageOrientation(QPageLayout.Orientation.Landscape)
                printer.setPageMargins(
                    QMarginsF(PAGE_MARGIN_MM, PAGE_MARGIN_MM, PAGE_MARGIN_MM, PAGE_MARGIN_MM), 
                    QPageLayout.Unit.Millimeter
                )
                # QTextDocument oluştur
                document = QTextDocument()
                document.setDefaultFont(QFont(FONT_FAMILY, LESSON_FONT_SIZE))
                document.setHtml(html)
                # Sayfa boyutunu ayarla
                page_rect = printer.pageRect(QPrinter.Unit.Point)
                document.setPageSize(page_rect.size())
                document.setTextWidth(page_rect.width())
                # Sayfa sayısını kontrol et
                page_count = document.pageCount()
                print(f"📄 QTextDocument sayfa sayısı: {page_count}")
                if page_count == 0:
                    print("❌ HATA: Belge boş görünüyor!")
                    self.show_themed_messagebox('warning', "Uyarı", 
                                            "Belge oluşturulamadı. Lütfen debug HTML dosyasını kontrol edin.")
                    return
                # Yazdırma önizlemesi
                # 'self' parametresi, preview_dialog'un ana pencereye ait olmasını sağlar
                preview_dialog = QPrintPreviewDialog(printer, self) 
                def print_document(printer_obj):
                    """QTextDocument'ı yazıcıya yazdır"""
                    print("   🖨️  Belge yazıcıya gönderiliyor...")
                    document.print_(printer_obj)
                    print("   ✅ Yazdırma tamamlandı")
                preview_dialog.paintRequested.connect(print_document)
                preview_dialog.setWindowState(Qt.WindowState.WindowMaximized)
                preview_dialog.setWindowTitle("Ana Ders Programı - Yazdırma Önizleme")
                print("   👁️  Önizleme penceresi açılıyor...\n")
                preview_dialog.exec()
                print("=" * 70)
                print("✅ İşlem başarıyla tamamlandı!")
                print("=" * 70)
            except Exception as e:
                print("\n❌ HATA: Yazdırma işlemi sırasında bir sorun oluştu")
                print("=" * 70)
                self.show_themed_messagebox('critical', "HTML Yazdırma Hatası", 
                                        "Ana tablo yazdırılırken bir hata oluştu:", 
                                        informative_text=str(e))
                traceback.print_exc()
    # YENİ FONKSİYON 4: (Yardımcı Fonksiyon - Öğretmen Tek Kopya)
    def _generate_teacher_schedule_scene_SINGLE(self, teacher_id):
        """
        Öğretmen programını A4 sayfasına TEK NÜSHA olarak çizer ve sahneyi döndürür.
        (v2 - Yatayda ortalama düzeltmesi eklendi)
        """
        try:
            teacher_obj = next(t for t in self.teachers_temp if t.ogretmen_id == teacher_id)
            all_classes_lookup = {c.sinif_id: c for c in self.classes_temp}
            schedule_grid = self.scheduler_logic.solution_by_teacher_temp.get(teacher_id)
        except StopIteration:
             return QGraphicsScene(0, 0, self.PAGE_WIDTH, self.PAGE_HEIGHT)
        except Exception as e:
             return QGraphicsScene(0, 0, self.PAGE_WIDTH, self.PAGE_HEIGHT)
        page_width = self.PAGE_WIDTH
        page_height = self.PAGE_HEIGHT
        scene = QGraphicsScene(0, 0, page_width, page_height)
        scene.setBackgroundBrush(QBrush(Qt.GlobalColor.white))
        pen = QPen(Qt.GlobalColor.black)
        # --- YATAY ORTALAMA DÜZELTMESİ ---
        scene_margin = 40 # 10 veya 40
        # draw_schedule_on_scene iç fonksiyonunu buraya taşıyalım
        def draw_schedule_on_scene(y_offset):
            title_font = QFont(); title_font.setPointSize(12); title_font.setBold(True)
            subtitle_font = QFont(); subtitle_font.setPointSize(11)
            info_font = QFont(); info_font.setPointSize(10); info_font.setBold(True)
            signature_font = QFont(); signature_font.setPointSize(10)
            header_font = QFont(); header_font.setPointSize(8); header_font.setBold(True)
            cell_font = QFont(); cell_font.setPointSize(8)
            header_font_bold = QFont("Arial", 8, QFont.Weight.Bold)
            current_y = y_offset + 30
            okul_adi_str = self.visual_settings.get("OkulAdi", "OKUL ADI GİRİLMEDİ").upper()
            okul_adi = scene.addText(okul_adi_str, title_font)
            okul_adi.setDefaultTextColor(Qt.GlobalColor.black)
            okul_adi.setPos((page_width - okul_adi.boundingRect().width()) / 2, current_y)
            current_y += 30
            alt_baslik = scene.addText("HAFTALIK ÖĞRETMEN DERS PROGRAMI", subtitle_font)
            alt_baslik.setDefaultTextColor(Qt.GlobalColor.black)
            alt_baslik.setPos((page_width - alt_baslik.boundingRect().width()) / 2, current_y)
            current_y += 40
            # --- YATAY ORTALAMA DÜZELTMESİ (scene_margin kullanıldı) ---
            ogretmen_adi = scene.addText(f"Adı Soyadı           : {teacher_obj.ad_soyad}", info_font)
            ogretmen_adi.setDefaultTextColor(Qt.GlobalColor.black)
            ogretmen_adi.setPos(scene_margin, current_y) # ESKİ: 10
            current_date = date.today().strftime("%d.%m.%Y")
            tarih_item = scene.addText(f"Tarih : {current_date}", info_font)
            tarih_item.setDefaultTextColor(Qt.GlobalColor.black)
            tarih_item.setPos(page_width - scene_margin - tarih_item.boundingRect().width(), current_y) # ESKİ: page_width - 10
            current_y += 20
            guidance_class = database.get_guidance_class_for_teacher(teacher_id) or "[Yok]"
            rehberlik_adi = scene.addText(f"Sınıf Rehber Öğrt. : {guidance_class}", info_font)
            rehberlik_adi.setDefaultTextColor(Qt.GlobalColor.black)
            rehberlik_adi.setPos(scene_margin, current_y) # ESKİ: 10
            nobet_text = ": [Nöbet modülünden alınacak]"
            nobet_item = scene.addText(f"Nöbet Günü&Yeri {nobet_text}", info_font)
            nobet_item.setDefaultTextColor(Qt.GlobalColor.black)
            nobet_item.setPos(page_width - scene_margin - nobet_item.boundingRect().width(), current_y) # ESKİ: page_width - 10
            # --- DÜZELTME SONU ---
            # Tabloyu çiz
            table_x = scene_margin # ESKİ: 10
            table_y = current_y + 30
            table_w = page_width - (2 * scene_margin) # ESKİ: page_width - 20
            header_h, row_h = 45, 38
            # ... (Dinamik Gün/Saat kodları aynı kalıyor) ...
            num_days = self.num_schedule_days
            num_periods = self.num_schedule_periods
            gunler_base = ["PZTS", "SALI", "ÇARŞ", "PERŞ", "CUMA", "CMTS", "PAZR"]
            gunler = gunler_base[:num_days]
            saatler_raw_full = [
                ("08:00", "08:40"), ("08:50", "09:30"), ("09:40", "10:20"), ("10:30", "11:10"), ("11:20", "12:00"),
                ("12:40", "13:20"), ("13:30", "14:10"), ("14:20", "15:00"), ("15:10", "15:50"), ("16:00", "16:40"),
                ("16:50", "17:30"), ("17:40", "18:20"), ("18:30", "19:10"), ("19:20", "20:00"), ("20:10", "20:50"), ("21:00", "21:40")
            ]
            saatler_raw = saatler_raw_full[:num_periods]
            saatler_data = [(i + 1, start, end) for i, (start, end) in enumerate(saatler_raw)]
            col_widths = [60] + [(table_w - 60) / len(saatler_data)] * len(saatler_data)
            # ... (Tablo başlıkları ve içerik çizimi aynı, table_x'e göre konumlanıyorlar) ...
            current_x = table_x
            scene.addRect(current_x, table_y, col_widths[0], header_h, pen)
            gun_baslik_item = scene.addText("GÜN", header_font_bold)
            gun_baslik_item.setDefaultTextColor(Qt.GlobalColor.black)
            gun_baslik_y = table_y + (header_h - gun_baslik_item.boundingRect().height()) / 2
            gun_baslik_x = current_x + (col_widths[0] - gun_baslik_item.boundingRect().width()) / 2
            gun_baslik_item.setPos(gun_baslik_x, gun_baslik_y)
            current_x += col_widths[0]
            for i, (num, start, end) in enumerate(saatler_data):
                 # ... (saat başlıklarının çizimi aynı) ...
                 col_index = i + 1; col_width = col_widths[col_index]; scene.addRect(current_x, table_y, col_width, header_h, pen)
                 line_height = 11; padding_top = 2
                 num_item = scene.addText(str(num), header_font_bold); num_item.setDefaultTextColor(Qt.GlobalColor.black)
                 num_x = current_x + (col_width - num_item.boundingRect().width()) / 2; num_y = table_y + padding_top
                 num_item.setPos(num_x, num_y)
                 start_item = scene.addText(start, header_font); start_item.setDefaultTextColor(Qt.GlobalColor.black)
                 start_x = current_x + (col_width - start_item.boundingRect().width()) / 2; start_y = num_y + line_height
                 start_item.setPos(start_x, start_y)
                 end_item = scene.addText(end, header_font); end_item.setDefaultTextColor(Qt.GlobalColor.black)
                 end_x = current_x + (col_width - end_item.boundingRect().width()) / 2; end_y = start_y + line_height
                 end_item.setPos(end_x, end_y)
                 current_x += col_width
            if schedule_grid:
                for r in range(len(gunler)):
                    current_y_row = table_y + header_h + (r * row_h)
                    scene.addRect(table_x, current_y_row, col_widths[0], row_h, pen)
                    gun_item = scene.addText(gunler[r], header_font); gun_item.setDefaultTextColor(Qt.GlobalColor.black)
                    gun_y = current_y_row + (row_h - gun_item.boundingRect().height()) / 2
                    gun_x = table_x + (col_widths[0] - gun_item.boundingRect().width()) / 2
                    gun_item.setPos(gun_x, gun_y)
                    for c in range(len(saatler_data)):
                        current_x_col = table_x + sum(col_widths[:c+1])
                        scene.addRect(current_x_col, current_y_row, col_widths[c+1], row_h, pen)
                        entry = schedule_grid.get(r, {}).get(c)
                        if entry:
                            sinif = all_classes_lookup.get(entry.class_id)
                            if sinif:
                                cell_text = f"{str(sinif)}\n{entry.course_abbr}"
                                cell_item = scene.addText(cell_text, cell_font); cell_item.setDefaultTextColor(Qt.GlobalColor.black)
                                new_x = current_x_col + 5; new_y = current_y_row + 5
                                cell_item.setPos(new_x, new_y)
            total_lessons = 0
            if schedule_grid:
                for day_idx, period_data in schedule_grid.items(): total_lessons += len(period_data)
            summary_y = table_y + header_h + (len(gunler) * row_h) + 15
            # --- YATAY ORTALAMA DÜZELTMESİ (scene_margin kullanıldı) ---
            total_ders_item = scene.addText(f"TOPLAM DERS SAYISI : {total_lessons}", info_font)
            total_ders_item.setDefaultTextColor(Qt.GlobalColor.black)
            total_ders_x = page_width - scene_margin - total_ders_item.boundingRect().width() # ESKİ: page_width - 10
            total_ders_item.setPos(total_ders_x, summary_y)
            # --- İMZA BÖLÜMÜ (Sayfanın altına alındı) ---
            imza_y = page_height - 80
            yardimci_adi = self.teacher_sig_yardimci_selector.currentText()
            mudur_adi = self.teacher_sig_mudur_selector.currentText()
            if yardimci_adi == "[İdareci Seçiniz]": yardimci_adi = ""
            if mudur_adi == "[İdareci Seçiniz]": mudur_adi = ""
            m_yardimcisi = scene.addText(f"{yardimci_adi}\nMüdür Yardımcısı", signature_font)
            m_yardimcisi.setDefaultTextColor(Qt.GlobalColor.black)
            m_yardimcisi.setPos(scene_margin, imza_y) # ESKİ: 10
            mudur = scene.addText(f"{mudur_adi}\nOkul Müdürü", signature_font)
            mudur.setDefaultTextColor(Qt.GlobalColor.black)
            mudur.setPos(page_width - scene_margin - mudur.boundingRect().width(), imza_y) # ESKİ: page_width - 10
            # --- DÜZELTME SONU ---
        draw_schedule_on_scene(0)
        return scene
    def _generate_teacher_schedule_scene_DOUBLE(self, teacher_id_override=None):
        """
        Öğretmen programını A4 sayfasına ÇİFT NÜSHA (birebir aynı) olarak çizer ve sahneyi döndürür.
        (v2 - Yatay ortalama ve 'birebir aynı' içerik için düzeltildi)
        """
        # 1. ID'yi al
        teacher_id = teacher_id_override if teacher_id_override is not None else self.schedule_teacher_selector.currentData()
        if not teacher_id or teacher_id == -1:
            if teacher_id_override is None: # Sadece tekli yazdırmada uyar
                 self.show_themed_messagebox('warning', "Uyarı", "Lütfen yazdırmak için bir öğretmen seçin.")
            return QGraphicsScene(0, 0, self.PAGE_WIDTH, self.PAGE_HEIGHT)
        # 2. Veri çekmeyi 'try' bloğuna al
        try:
            try:
                teacher_obj = next(t for t in self.teachers_temp if t.ogretmen_id == teacher_id)
            except StopIteration:
                # Eğer öğretmen 'temp' listesinde yoksa (silinmiş ama programı kalmışsa)
                # en azından ID ile devam et, adını "Bilinmiyor" yap
                teacher_obj_ad = f"Öğretmen ID: {teacher_id} (Bulunamadı)"
                guidance_class = "[Bilinmiyor]"
            else:
                teacher_obj_ad = teacher_obj.ad_soyad
                guidance_class = database.get_guidance_class_for_teacher(teacher_id) or "[Yok]"
            all_classes_lookup = {c.sinif_id: c for c in self.classes_temp}
            schedule_grid = self.scheduler_logic.solution_by_teacher_temp.get(teacher_id)
            page_width = self.PAGE_WIDTH
            page_height = self.PAGE_HEIGHT
            scene = QGraphicsScene(0, 0, page_width, page_height)
            scene.setBackgroundBrush(QBrush(Qt.GlobalColor.white))
            pen = QPen(Qt.GlobalColor.black)
            # --- YATAY ORTALAMA (DÜŞEY SINIRLAR) İÇİN KENAR BOŞLUKLARI ---
            scene_margin = 40
            # --- DÜZELTME SONU ---
            # 3. 'draw_schedule_on_scene' fonksiyonunu (birebir aynı içerik için) tanımla
            def draw_schedule_on_scene(y_offset):
                """Sayfanın belirtilen dikey pozisyonuna bir program nüshası çizer."""
                title_font = QFont(); title_font.setPointSize(12); title_font.setBold(True)
                subtitle_font = QFont(); subtitle_font.setPointSize(11)
                info_font = QFont(); info_font.setPointSize(10); info_font.setBold(True)
                signature_font = QFont(); signature_font.setPointSize(10)
                header_font = QFont(); header_font.setPointSize(8); header_font.setBold(True)
                cell_font = QFont(); cell_font.setPointSize(8)
                header_font_bold = QFont("Arial", 8, QFont.Weight.Bold)
                current_y = y_offset + 30
                okul_adi_str = self.visual_settings.get("OkulAdi", "OKUL ADI GİRİLMEDİ").upper()
                okul_adi = scene.addText(okul_adi_str, title_font)
                okul_adi.setDefaultTextColor(Qt.GlobalColor.black)
                okul_adi.setPos((page_width - okul_adi.boundingRect().width()) / 2, current_y)
                current_y += 30
                alt_baslik = scene.addText("HAFTALIK ÖĞRETMEN DERS PROGRAMI", subtitle_font)
                alt_baslik.setDefaultTextColor(Qt.GlobalColor.black)
                alt_baslik.setPos((page_width - alt_baslik.boundingRect().width()) / 2, current_y)
                current_y += 40
                # Bilgi Alanı (scene_margin'a göre hizalı)
                ogretmen_adi = scene.addText(f"Adı Soyadı           : {teacher_obj_ad}", info_font)
                ogretmen_adi.setDefaultTextColor(Qt.GlobalColor.black)
                ogretmen_adi.setPos(scene_margin, current_y)
                current_date = date.today().strftime("%d.%m.%Y")
                tarih_item = scene.addText(f"Tarih : {current_date}", info_font)
                tarih_item.setDefaultTextColor(Qt.GlobalColor.black)
                tarih_item.setPos(page_width - scene_margin - tarih_item.boundingRect().width(), current_y)
                current_y += 20
                rehberlik_adi = scene.addText(f"Sınıf Rehber Öğrt. : {guidance_class}", info_font)
                rehberlik_adi.setDefaultTextColor(Qt.GlobalColor.black)
                rehberlik_adi.setPos(scene_margin, current_y)
                nobet_text = ": [Nöbet modülünden alınacak]" # Placeholder
                nobet_item = scene.addText(f"Nöbet Günü&Yeri {nobet_text}", info_font)
                nobet_item.setDefaultTextColor(Qt.GlobalColor.black)
                nobet_x = page_width - scene_margin - nobet_item.boundingRect().width()
                nobet_item.setPos(nobet_x, current_y)
                # Tabloyu çiz (scene_margin'a göre hizalı)
                table_x = scene_margin
                table_y = current_y + 30
                table_w = page_width - (2 * scene_margin)
                header_h, row_h = 45, 38
                num_days = self.num_schedule_days
                num_periods = self.num_schedule_periods
                gunler_base = ["PZTS", "SALI", "ÇARŞ", "PERŞ", "CUMA", "CMTS", "PAZR"]
                gunler = gunler_base[:num_days]
                saatler_raw_full = self.period_times_list
                saatler_raw = saatler_raw_full[:num_periods]
                saatler_data = [(i + 1, start, end) for i, (start, end) in enumerate(saatler_raw)]
                col_widths = [60] + [(table_w - 60) / len(saatler_data)] * len(saatler_data)
                current_x = table_x
                scene.addRect(current_x, table_y, col_widths[0], header_h, pen)
                gun_baslik_item = scene.addText("GÜN", header_font_bold)
                gun_baslik_item.setDefaultTextColor(Qt.GlobalColor.black)
                gun_baslik_y = table_y + (header_h - gun_baslik_item.boundingRect().height()) / 2
                gun_baslik_x = current_x + (col_widths[0] - gun_baslik_item.boundingRect().width()) / 2
                gun_baslik_item.setPos(gun_baslik_x, gun_baslik_y)
                current_x += col_widths[0]
                for i, (num, start, end) in enumerate(saatler_data):
                     col_index = i + 1; col_width = col_widths[col_index]
                     scene.addRect(current_x, table_y, col_width, header_h, pen)
                     line_height = 11; padding_top = 2
                     num_item = scene.addText(str(num), header_font_bold); num_item.setDefaultTextColor(Qt.GlobalColor.black)
                     num_x = current_x + (col_width - num_item.boundingRect().width()) / 2; num_y = table_y + padding_top
                     num_item.setPos(num_x, num_y)
                     start_item = scene.addText(start, header_font); start_item.setDefaultTextColor(Qt.GlobalColor.black)
                     start_x = current_x + (col_width - start_item.boundingRect().width()) / 2; start_y = num_y + line_height
                     start_item.setPos(start_x, start_y)
                     end_item = scene.addText(end, header_font); end_item.setDefaultTextColor(Qt.GlobalColor.black)
                     end_x = current_x + (col_width - end_item.boundingRect().width()) / 2; end_y = start_y + line_height
                     end_item.setPos(end_x, end_y)
                     current_x += col_width
                # İçerik
                total_lessons_in_copy = 0 # Sadece bu kopyadaki ders sayısı
                if schedule_grid:
                    for r in range(len(gunler)):
                        current_y_row = table_y + header_h + (r * row_h)
                        scene.addRect(table_x, current_y_row, col_widths[0], row_h, pen)
                        gun_item = scene.addText(gunler[r], header_font)
                        gun_item.setDefaultTextColor(Qt.GlobalColor.black)
                        gun_y = current_y_row + (row_h - gun_item.boundingRect().height()) / 2
                        gun_x = table_x + (col_widths[0] - gun_item.boundingRect().width()) / 2
                        gun_item.setPos(gun_x, gun_y)
                        for c in range(len(saatler_data)):
                            current_x_col = table_x + sum(col_widths[:c+1])
                            scene.addRect(current_x_col, current_y_row, col_widths[c+1], row_h, pen)
                            entry = schedule_grid.get(r, {}).get(c)
                            if entry:
                                total_lessons_in_copy += 1 # Dersi say
                                sinif = all_classes_lookup.get(entry.class_id)
                                if sinif:
                                    cell_text = f"{str(sinif)}\n{entry.course_abbr}"
                                    cell_item = scene.addText(cell_text, cell_font)
                                    cell_item.setDefaultTextColor(Qt.GlobalColor.black)
                                    new_x = current_x_col + 5
                                    new_y = current_y_row + 5
                                    cell_item.setPos(new_x, new_y)
                else: # schedule_grid yoksa (programı yoksa) boş tabloyu çiz
                    for r in range(len(gunler)):
                        current_y_row = table_y + header_h + (r * row_h)
                        scene.addRect(table_x, current_y_row, col_widths[0], row_h, pen)
                        gun_item = scene.addText(gunler[r], header_font); gun_item.setDefaultTextColor(Qt.GlobalColor.black)
                        gun_y = current_y_row + (row_h - gun_item.boundingRect().height()) / 2
                        gun_x = table_x + (col_widths[0] - gun_item.boundingRect().width()) / 2
                        gun_item.setPos(gun_x, gun_y)
                        for c in range(len(saatler_data)):
                            current_x_col = table_x + sum(col_widths[:c+1])
                            scene.addRect(current_x_col, current_y_row, col_widths[c+1], row_h, pen)
                # Toplam Ders Sayısı
                summary_y = table_y + header_h + (len(gunler) * row_h) + 15
                total_ders_item = scene.addText(f"TOPLAM DERS SAYISI : {total_lessons_in_copy}", info_font)
                total_ders_item.setDefaultTextColor(Qt.GlobalColor.black)
                total_ders_x = page_width - scene_margin - total_ders_item.boundingRect().width()
                total_ders_item.setPos(total_ders_x, summary_y)
                # --- İMZA BÖLÜMÜ (İsteğinizle BİREBİR AYNI) ---
                imza_y = y_offset + (page_height / 2) - 120
                yardimci_adi = self.teacher_sig_yardimci_selector.currentText()
                mudur_adi = self.teacher_sig_mudur_selector.currentText()
                if yardimci_adi == "[İdareci Seçiniz]": yardimci_adi = ""
                if mudur_adi == "[İdareci Seçiniz]": mudur_adi = ""
                m_yardimcisi = scene.addText(f"{yardimci_adi}\nMüdür Yardımcısı", signature_font)
                m_yardimcisi.setDefaultTextColor(Qt.GlobalColor.black)
                m_yardimcisi.setPos(scene_margin, imza_y) # Hizalandı
                teslim_font = QFont(); teslim_font.setPointSize(8)
                teslim_metni = scene.addText("Bir nüshasını elden teslim aldım.", teslim_font)
                teslim_metni.setDefaultTextColor(Qt.GlobalColor.black)
                teslim_x = (page_width - teslim_metni.boundingRect().width()) / 2
                teslim_y = imza_y
                teslim_metni.setPos(teslim_x, teslim_y)
                ogretmen_imza = scene.addText(f"{teacher_obj_ad}\nÖğretmen", signature_font)
                ogretmen_imza.setDefaultTextColor(Qt.GlobalColor.black)
                ogretmen_x = (page_width - ogretmen_imza.boundingRect().width()) / 2
                ogretmen_y = teslim_y + 15
                ogretmen_imza.setPos(ogretmen_x, ogretmen_y)            
                mudur = scene.addText(f"{mudur_adi}\nOkul Müdürü", signature_font)
                mudur.setDefaultTextColor(Qt.GlobalColor.black)
                mudur.setPos(page_width - scene_margin - mudur.boundingRect().width(), imza_y) # Hizalandı
            # 4. Çift kopya için fonksiyonu iki kez çağır
            draw_schedule_on_scene(0) # Üst kopya
            scene.addLine(0, page_height / 2, page_width, page_height / 2, pen) # Ayırıcı çizgi
            draw_schedule_on_scene(page_height / 2) # Alt kopya
            return scene # Sahneyi döndür
        # 5. Ana try...except bloğu (Düzeltilmiş)
        except StopIteration as e:
            if teacher_id_override is None:
                 self.show_themed_messagebox('critical', "Hata (StopIteration)", f"Seçilen öğretmen ID'si ({teacher_id}) 'teachers_temp' listesinde bulunamadı.", informative_text=str(e))
            return QGraphicsScene(0, 0, self.PAGE_WIDTH, self.PAGE_HEIGHT)
        except Exception as e:
            if teacher_id_override is None:
                 self.show_themed_messagebox('critical', "Hata", "Öğretmen yazdırma verileri hazırlanırken hata:", informative_text=str(e))
            import traceback
            traceback.print_exc()
            return QGraphicsScene(0, 0, self.PAGE_WIDTH, self.PAGE_HEIGHT)
    def handle_print_teacher_schedule(self):
        """SADECE seçili olan öğretmenin programını (çift nüsha) yazdırır."""
        teacher_id = self.schedule_teacher_selector.currentData()
        if not teacher_id or teacher_id == -1:
            self.show_themed_messagebox('warning', "Uyarı", "Lütfen yazdırmak için bir öğretmen seçin.")
            return
        # 1. Sahneyi YENİ yardımcı fonksiyondan (ÇİFT KOPYA) oluştur
        scene = self._generate_teacher_schedule_scene_DOUBLE(teacher_id)
        # 2. Sahneyi yazdır
        if scene:
            # handle_print_scene artık yatay ortalama ve üste yaslamayı yapıyor
            self.handle_print_scene(scene, QPageLayout.Orientation.Portrait)
    def handle_print_scene(self, scene, orientation=QPageLayout.Orientation.Portrait):
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        page_size = QPageSize(QPageSize.PageSizeId.A4)
        printer.setPageSize(page_size)
        printer.setPageOrientation(orientation)
        margin_mm = 10
        printer.setPageMargins(QMarginsF(margin_mm, margin_mm, margin_mm, margin_mm), QPageLayout.Unit.Millimeter)
        preview_dialog = QPrintPreviewDialog(printer, self)
        def paint_requested_scene(p): # p = printer objesi
            painter = QPainter()
            if painter.begin(p):
                try:
                    target_rect = p.pageRect(QPrinter.Unit.Point)
                    source_rect = scene.sceneRect()
                    if source_rect.width() <= 0 or source_rect.height() <= 0:
                        painter.end()
                        return
                    # --- YATAY/DİKEY SIĞDIRMA DÜZELTMESİ (İsteğinize Göre) ---
                    # 1. Genişliğe sığdır (scale_factor = x_scale)
                    x_scale = target_rect.width() / source_rect.width()
                    scale_factor = x_scale * 1.7 # Genişliğe sığdır ve 1.7x büyüt
                    # 2. Yatayda ortala (target_x)
                    target_x = (target_rect.width() - source_rect.width() * scale_factor) / 2.0
                    # 3. Dikeyde üste yasla (target_y = 0.0)
                    target_y = 0.0 
                    # --- DÜZELTME SONU ---
                    painter.save()
                    painter.translate(target_rect.left(), target_rect.top())
                    painter.translate(target_x, target_y)
                    painter.scale(scale_factor, scale_factor)
                    scene.render(painter) 
                    painter.restore()
                except Exception as e:
                    print(f"HATA: Yazdırma sırasında sahne render edilirken istisna: {e}")
                    import traceback
                    traceback.print_exc()
                finally:
                    if painter.isActive(): 
                        painter.end()
            else:
                print("HATA: paint_requested_scene içinde painter başlatılamadı!")
        preview_dialog.paintRequested.connect(paint_requested_scene)
        preview_dialog.setWindowState(Qt.WindowState.WindowMaximized)
        preview_dialog.exec()
    def _get_common_courses_from_json(self) -> Dict[int, Set[str]]:
        """
        (GÜNCELLENMİŞ v5 - Esnek JSON Okuma)
        Kullanıcının 'visual_settings.json' dosyasında kayıtlı olan
        'json_data_file' anahtarını bulur, o JSON'u okur ve ortak dersleri
        seviyeye göre gruplayan bir sözlük döndürür.
        Örn: {9: {"Matematik", "Türk Dili..."}, 10: {"Matematik", ...}}
        """
        # 1. Önbelleği kontrol et
        if self.common_course_cache is not None:
            print("Bilgi: Ortak dersler önbellekten okundu.")
            return self.common_course_cache
        print("Bilgi: Ortak dersler JSON dosyasından okunuyor...")
        json_file_key = self.visual_settings.get("json_data_file")
        if not json_file_key or json_file_key == "custom":
            print("HATA: visual_settings içinde 'json_data_file' anahtarı bulunamadı veya 'custom' olarak ayarlı.")
            self.common_course_cache = {} # Hata durumunda boş önbellek
            return self.common_course_cache
        common_courses_by_level: Dict[int, Set[str]] = {}
        try:
            with open(resource_path(json_file_key), 'r', encoding='utf-8') as f:
                data = json.load(f)
            # 2. İşlenecek ders listesini ve türünü belirle (GÜNCELLENMİŞ MANTIK)
            ders_listesi_kaynagi = [] # (ders_data, is_common_flag)
            okul_turu_str = data.get("okul_turu", "").strip().upper()
            dersler_list = data.get("dersler")
            alanlar_dict = data.get("alanlar")
            if isinstance(dersler_list, list):
                # "dersler" anahtarı bulundu (Anadolu, Fen, İlkokul, Ortaokul vb.)
                print(f"'{okul_turu_str}' JSON'u ('dersler' listesi) işleniyor...")
                for ders_data in dersler_list:
                    ders_listesi_kaynagi.append( (ders_data, True) ) # Hepsini ortak kabul et
            elif isinstance(alanlar_dict, dict):
                # "alanlar" anahtarı bulundu (MTAL)
                print(f"'{okul_turu_str}' JSON'u ('alanlar' sözlüğü) işleniyor...")
                for alan_adi, alan_dersleri in alanlar_dict.items():
                    is_common_field = "ORTAK" in alan_adi.strip().upper() or "GENEL" in alan_adi.strip().upper()
                    print(f"DEBUG: Alan adı: '{alan_adi}' -> is_common: {is_common_field}")  # YENİ SATIR
                    for ders_data in alan_dersleri:
                        ders_listesi_kaynagi.append( (ders_data, is_common_field) )
            else:
                print(f"UYARI: JSON dosyasında 'dersler' (liste) veya 'alanlar' (sözlük) anahtarı bulunamadı: {json_file_key}")
            # --- YENİ MANTIK SONU ---
            if not ders_listesi_kaynagi:
                raise ValueError("JSON dosyasında 'dersler' veya 'alanlar' anahtarı bulunamadı/boş.")
            # 3. Dersleri işle ve sözlüğü doldur
            for ders_data, is_common in ders_listesi_kaynagi:
                ders_adi = ders_data.get("ders_adi")
                if not is_common or not ders_adi:
                    continue # Sadece ortak dersleri ve adı olanları işle
                seviyeler_bulundu = False
                seviyeler_dict = ders_data.get("saatler", {})
                if isinstance(seviyeler_dict, dict) and seviyeler_dict:
                    for seviye_str in seviyeler_dict.keys():
                        try:
                            seviye_int = int(seviye_str)
                            if seviye_int > 0:
                                if seviye_int not in common_courses_by_level:
                                    common_courses_by_level[seviye_int] = set()
                                common_courses_by_level[seviye_int].add(ders_adi)
                                seviyeler_bulundu = True
                        except (ValueError, TypeError): pass
                if not seviyeler_bulundu:
                    seviyeler_list = ders_data.get("seviye", [])
                    if isinstance(seviyeler_list, int): seviyeler_list = [seviyeler_list]
                    for seviye in seviyeler_list:
                         if isinstance(seviye, int) and seviye > 0:
                            if seviye not in common_courses_by_level:
                                common_courses_by_level[seviye] = set()
                            common_courses_by_level[seviye].add(ders_adi)
        except Exception as e:
            print(f"HATA: Ortak dersler JSON'dan okunurken: {e}")
            self.show_themed_messagebox('critical', "Ortak Ders Okuma Hatası",
                                        f"'{json_file_key}' okunurken bir hata oluştu.",
                                        informative_text=str(e))
            self.common_course_cache = {} # Hata durumunda boş
            return self.common_course_cache
        print(f"JSON'dan {len(common_courses_by_level)} seviye için ortak ders listesi oluşturuldu.")
        self.common_course_cache = common_courses_by_level
        return self.common_course_cache
    def assign_common_courses_handler(self):
        """VERİTABANINDAN ortak dersleri okur ve TÜM sınıflara atar."""
        reply = self.show_themed_messagebox(
            'question',
            'Onay',
            "Bu işlem, tüm sınıflara veritabanında tanımlı ortak dersleri atayacaktır.\n\n" +
            "• 9. Sınıflar → 14 ders\n" +
            "• 10. Sınıflar → 15 ders\n" +
            "• 11. Sınıflar → 12 ders\n" +
            "• 12. Sınıflar → 5 ders\n\n" +
            "Mevcut atamalar korunacaktır. Devam etmek istiyor musunuz?",
            buttons=QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            default_button=QMessageBox.StandardButton.No
        )
        if reply == QMessageBox.StandardButton.No:
            return
        try:
            # Veritabanındaki tüm dersleri AD'a göre haritala
            all_courses_map = {c.ders_adi.upper(): c.ders_id for c in self.courses_temp}
            all_classes = database.get_all_classes()
            atama_sayaci = 0
            atanan_seviyeler = {9: 0, 10: 0, 11: 0, 12: 0}
            # Her sınıfı işle
            for sinif in all_classes:
                # O sınıfın seviyesine ait ortak ders ID'lerini veritabanından al
                common_course_ids = database.get_common_course_ids_for_level(sinif.seviye)
                for ders_id in common_course_ids:
                    # Atamayı yap
                    database.add_course_to_class(sinif.sinif_id, ders_id)
                    atama_sayaci += 1
                if common_course_ids:
                    atanan_seviyeler[sinif.seviye] += 1
            # Özet rapor
            rapor = f"✅ Ortak ders atama işlemi tamamlandı!\n\n"
            rapor += f"📊 TOPLAM ATAMA: {atama_sayaci} ders-sınıf eşleştirmesi\n\n"
            rapor += "📋 SEVİYE BAZINDA:\n"
            for seviye, sayi in sorted(atanan_seviyeler.items()):
                if sayi > 0:
                    rapor += f"   • {seviye}. Sınıf: {sayi} sınıfa atandı\n"
            self.show_themed_messagebox('information', "Başarılı", rapor)
            self.update_assignment_lists()
        except Exception as e:
            self.show_themed_messagebox('critical', "Hata", 
                "Ortak dersler atanırken bir hata oluştu:", 
                informative_text=str(e))
            import traceback
            traceback.print_exc()
    def assign_common_courses_to_selected_class_handler(self):
        """ (YENİ v4) JSON'u okur ve SEÇİLİ sınıfa ortak dersleri atar. """
        class_id = self.assign_class_selector.currentData()
        class_name = self.assign_class_selector.currentText()
        if class_id is None or class_id == -1:
            self.show_themed_messagebox('warning', "Uyarı", "Lütfen önce bir sınıf seçin.")
            return
        try:
            # 1. Sınıfın seviyesini al
            sinif_obj = next((c for c in self.classes_temp if c.sinif_id == class_id), None)
            if not sinif_obj:
                raise ValueError(f"ID'si {class_id} olan sınıf bulunamadı.")
            sinif_seviyesi = sinif_obj.seviye
            # 2. Ortak ders haritasını JSON'dan al (Seviye -> Set[Ders Adı])
            common_courses_by_level = self._get_common_courses_from_json()
            if not common_courses_by_level:
                self.show_themed_messagebox('warning', "İşlem Durdu", "Okul türünüz için ('json_data_file') tanımlanmış ortak ders bulunamadı.")
                return
            # 3. Sadece bu sınıfın seviyesine ait ortak ders ADLARI'nı al
            common_course_names = common_courses_by_level.get(sinif_seviyesi, set())
            if not common_course_names:
                 self.show_themed_messagebox('information', "Bilgi", f"{sinif_seviyesi}. seviye için tanımlanmış ortak ders bulunamadı.")
                 return
            # 4. Veritabanındaki tüm dersleri AD'a göre haritala (Ad -> ID)
            all_courses_map = {c.ders_adi.lower(): c.ders_id for c in self.courses_temp}
            atama_sayaci = 0
            for ders_adi in common_course_names:
                ders_id = all_courses_map.get(ders_adi.lower())
                if ders_id:
                    database.add_course_to_class(class_id, ders_id)
                    atama_sayaci += 1
                else:
                    print(f"UYARI: Ortak ders '{ders_adi}' veritabanında bulunamadı, atlanıyor.")
            self.show_themed_messagebox('information', "Başarılı", f"'{class_name}' sınıfı için ortak ders atama tamamlandı.\n"
                                                     f"Toplam {atama_sayaci} atama yapıldı/kontrol edildi.")
            self.update_assignment_lists()
        except Exception as e:
            self.show_themed_messagebox('critical', "Hata", "Seçili sınıfa ders atanırken bir hata oluştu:", informative_text=str(e))
            import traceback
            traceback.print_exc()    
    def clear_assignments_for_selected_class(self):
        class_id = self.assign_class_selector.currentData()
        class_name = self.assign_class_selector.currentText()
        if class_id == -1 or class_id is None:
            self.show_themed_messagebox('warning', "Uyarı", "Lütfen önce bir sınıf seçin.") # <<< YENİ
            return
        reply = self.show_themed_messagebox(
            'question',
            'Onay', 
            f"'{class_name}' sınıfına atanmış TÜM dersleri silmek istediğinizden emin misiniz?",
            buttons=QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No, 
            default_button=QMessageBox.StandardButton.No
        )
        if reply == QMessageBox.StandardButton.Yes:
            database.clear_courses_for_class(class_id)
            self.show_themed_messagebox('information', "Başarılı", f"'{class_name}' sınıfının ders atamaları temizlendi.") # <<< YENİ
            self.update_assignment_lists()
    def clear_all_assignments(self):
        reply = self.show_themed_messagebox(
            'question',
            'ÇOK ÖNEMLİ UYARI', 
            "TÜM sınıflara atanmış TÜM dersleri silmek istediğinizden emin misiniz?\n\nBu işlem geri alınamaz!",
            buttons=QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No, 
            default_button=QMessageBox.StandardButton.No
        )
        if reply == QMessageBox.StandardButton.Yes:
            database.clear_all_course_assignments()
            self.show_themed_messagebox('information', "Başarılı", "Tüm ders atamaları veritabanından başarıyla temizlendi.") # <<< YENİ
            self.update_assignment_lists()
    def _create_duty_schedule_tab(self):
        """
        Nöbet programı ana sekmesini (artık bir QTabWidget) oluşturur.
        Bu widget "Gündüz Nöbeti" ve "Yurt Nöbeti" alt sekmelerini içerir.
        """
        # Ana nöbet sekmesi artık bir QTabWidget
        self.duty_tab_widget = QTabWidget()
        apply_styles_from_config(self.duty_tab_widget, ['AppContainer', 'TabWidget'], self.visual_settings) # Ana sekme stili
        # 1. Gündüz Nöbeti alt sekmesini oluştur
        self.gunduz_nobet_tab = self._create_gunduz_nobet_subtab()
        self.duty_tab_widget.addTab(self.gunduz_nobet_tab, "Nöbet Programı")
        # 2. Yurt Nöbeti alt sekmesini oluştur (Başlangıçta gizli olabilir)
        self.yurt_nobet_tab = self._create_yurt_nobet_subtab()
        self.yurt_nobet_tab_index = self.duty_tab_widget.addTab(self.yurt_nobet_tab, "Yurt Nöbet (Belletmenlik) Programı")
        # Başlangıçta okul ayarları yüklenene kadar Yurt sekmesini gizle
        self.duty_tab_widget.setTabVisible(self.yurt_nobet_tab_index, False)
        return self.duty_tab_widget
    def _create_gunduz_nobet_subtab(self):
        """
        Eski '_create_duty_schedule_tab' fonksiyonunun içeriğini alır
        ve Gündüz Nöbetleri için bir QWidget oluşturur.
        """
        gunduz_tab_widget = QWidget()
        main_layout = QVBoxLayout(gunduz_tab_widget)
        apply_styles_from_config(self.gunduz_nobet_title_label, ['ProgramSayfasi', 'PageTitle'], self.visual_settings)
        self.gunduz_nobet_title_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        main_layout.addWidget(self.gunduz_nobet_title_label)
        # --- Üst Kontrol Paneli ---
        # (Bu kod sizin 3161 - 3230 satırlarınızdaki kodun aynısıdır)
        top_controls_layout = QHBoxLayout()
        top_controls_layout.addWidget(QLabel("Görüntülenecek Dönem:"))
        self.duty_period_selector = QComboBox()
        self.duty_period_selector.setMinimumWidth(250)
        apply_styles_from_config(self.duty_period_selector, ['ProgramSayfasi', 'ComboBox'], self.visual_settings)
        self.duty_period_selector.currentIndexChanged.connect(self._display_selected_duty_period)
        top_controls_layout.addWidget(self.duty_period_selector)
        top_controls_layout.addStretch(1) 
        manage_buttons_layout = QHBoxLayout()
        locations_btn = QPushButton(" N. Yerleri Yönetimi")
        locations_btn.setIcon(qta.icon('fa5s.map-marker-alt'))
        apply_styles_from_config(locations_btn, {"base": "StandartButon.base", "renk_temasi": "Mavi"}, self.visual_settings)
        locations_btn.clicked.connect(self._open_locations_dialog)
        manage_buttons_layout.addWidget(locations_btn)
        sync_teachers_btn = QPushButton(" Öğrt. Senkronize Et")
        sync_teachers_btn.setIcon(qta.icon('fa5s.sync-alt'))
        apply_styles_from_config(sync_teachers_btn, {"base": "StandartButon.base", "renk_temasi": "Gri"}, self.visual_settings)
        sync_teachers_btn.clicked.connect(self._sync_teachers_and_inform)
        manage_buttons_layout.addWidget(sync_teachers_btn)
        exclude_teachers_btn = QPushButton(" Hariç Tutulanlar")
        exclude_teachers_btn.setIcon(qta.icon('fa5s.user-minus'))
        apply_styles_from_config(exclude_teachers_btn, {"base": "StandartButon.base", "renk_temasi": "Kirmizi"}, self.visual_settings)
        exclude_teachers_btn.clicked.connect(self._open_exclude_teachers_dialog)
        manage_buttons_layout.addWidget(exclude_teachers_btn)
        generate_btn = QPushButton(" Program Oluştur")
        generate_btn.setIcon(qta.icon('fa5s.cogs'))
        apply_styles_from_config(generate_btn, {"base": "StandartButon.base", "renk_temasi": "Yesil"}, self.visual_settings)
        generate_btn.clicked.connect(self._open_generation_dialog) # <<< DİKKAT: BU FONKSİYONUN ADINI DEĞİŞTİRDİM
        manage_buttons_layout.addWidget(generate_btn)
        export_btn = QPushButton(" Excel'e Aktar")
        export_btn.setIcon(qta.icon('fa5s.file-excel'))
        apply_styles_from_config(export_btn, {"base": "StandartButon.base", "renk_temasi": "Gri"}, self.visual_settings)
        export_btn.clicked.connect(self._export_duty_to_excel)
        export_btn.setEnabled(bool(self.duty_manager.schedules)) 
        self.duty_export_button = export_btn
        manage_buttons_layout.addWidget(export_btn)
        print_duty_btn = QPushButton(" Yazdır")
        print_duty_btn.setIcon(qta.icon('fa5s.print'))
        apply_styles_from_config(print_duty_btn, {"base": "StandartButon.base", "renk_temasi": "Gri"}, self.visual_settings)
        print_duty_btn.clicked.connect(self.handle_print_duty_schedule)
        manage_buttons_layout.addWidget(print_duty_btn)
        top_controls_layout.addLayout(manage_buttons_layout)
        main_layout.addLayout(top_controls_layout)
        # --- Üst Kontrol Paneli Sonu ---
        # --- Ana Nöbet Tablosu ---
        self.monthly_duty_table = QTableWidget()
        self.monthly_duty_table.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.monthly_duty_table.customContextMenuRequested.connect(self._show_gunduz_duty_context_menu)
        apply_styles_from_config(self.monthly_duty_table, ['ProgramSayfasi', 'ScheduleTable'], self.visual_settings)
        self.monthly_duty_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        main_layout.addWidget(self.monthly_duty_table)
        # --- Ana Nöbet Tablosu Sonu ---
        # --- Nöbetçi İdareci Seçimi ---
        admin_selection_group = QGroupBox("Nöbetçi İdareci Atama")
        apply_styles_from_config(admin_selection_group, ['Kisitlamalar', 'Labels'], self.visual_settings)
        admin_layout = QGridLayout(admin_selection_group)
        self.admin_selectors: Dict[int, QComboBox] = {}
        days_of_week = ["Pazartesi", "Salı", "Çarşamba", "Perşembe", "Cuma"]
        for i, day_name in enumerate(days_of_week):
            admin_layout.addWidget(QLabel(f"{day_name}:"), 0, i * 2)
            combo = NoScrollComboBox() 
            apply_styles_from_config(combo, ['ProgramSayfasi', 'ComboBox'], self.visual_settings)
            admin_layout.addWidget(combo, 0, i * 2 + 1)
            self.admin_selectors[i] = combo 
            combo.currentIndexChanged.connect(self._save_duty_assignments_state)
        self._populate_admin_selectors()
        main_layout.addWidget(admin_selection_group)
        # --- Nöbetçi İdareci Seçimi Sonu ---
        # --- Görev ve Sorumluluklar Alanı ---
        duties_group = QGroupBox("Nöbetçi Öğretmenin Görev ve Sorumlulukları")
        apply_styles_from_config(duties_group, ['Kisitlamalar', 'Labels'], self.visual_settings)
        duties_layout = QVBoxLayout(duties_group)
        self.teacher_duties_label = QLabel("Yükleniyor...")
        self.teacher_duties_label.setWordWrap(True)
        self.teacher_duties_label.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        apply_styles_from_config(self.teacher_duties_label, ['ProgramSayfasi', 'InfoLabel'], self.visual_settings) 
        duties_layout.addWidget(self.teacher_duties_label)
        main_layout.addWidget(duties_group)
        # --- Görev ve Sorumluluklar Alanı Sonu ---
        # Başlangıçta dönemi seçiciyi doldur ve ilk dönemi göster
        # Bu fonksiyonlar create_main_app_page'in sonuna taşındı.
        return gunduz_tab_widget
    def _create_yurt_nobet_subtab(self):
        """
        Yurt Nöbet (Belletmenlik) programı için arayüzü oluşturur.
        Sol taraf: Kontroller ve Aylık Takvim
        Sağ taraf: Belletmen Öğretmen Listesi
        """
        yurt_tab_widget = QWidget()
        # Ana layout (Sol: Takvim, Sağ: Öğretmen Listesi)
        main_layout = QHBoxLayout(yurt_tab_widget)
        main_layout.setSpacing(15)
        # --- Sol Taraf: Takvim ve Kontroller ---
        left_layout = QVBoxLayout()
        apply_styles_from_config(self.yurt_nobet_title_label, ['ProgramSayfasi', 'PageTitle'], self.visual_settings)
        self.yurt_nobet_title_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        left_layout.addWidget(self.yurt_nobet_title_label)
        # 1. Kontrol Paneli
        controls_layout = QHBoxLayout()
        controls_layout.addWidget(QLabel("Gösterilecek Dönem:"))
        # Ay Seçici
        self.yurt_month_selector = QComboBox()
        apply_styles_from_config(self.yurt_month_selector, ['ProgramSayfasi', 'ComboBox'], self.visual_settings)
        controls_layout.addWidget(self.yurt_month_selector)
        # Yıl Seçici
        self.yurt_year_spinbox = QSpinBox()
        self.yurt_year_spinbox.setRange(2024, 2040)
        self.yurt_year_spinbox.setValue(datetime.now().year)
        # SpinBox'a ComboBox stili uygulayalım (daha iyi görünür)
        apply_styles_from_config(self.yurt_year_spinbox, ['ProgramSayfasi', 'ComboBox'], self.visual_settings)
        controls_layout.addWidget(self.yurt_year_spinbox)
        controls_layout.addStretch()
        # Butonlar
        self.yurt_settings_btn = QPushButton()
        apply_styles_from_config(self.yurt_settings_btn, {"base": "StandartButon.base", "renk_temasi": "Gri", "icon": "fa5s.cog", "label": " Ayarlar"}, self.visual_settings)
        self.yurt_settings_btn.setToolTip("Yurt nöbeti ayarlarını yap (Örn: Gecelik öğretmen sayısı)")
        self.yurt_settings_btn.clicked.connect(self._open_yurt_settings_dialog)
        # self.yurt_settings_btn.clicked.connect(self._open_yurt_settings_dialog) # <<< Henüz eklenmedi
        self.yurt_generate_btn = QPushButton()
        apply_styles_from_config(self.yurt_generate_btn, {"base": "StandartButon.base", "renk_temasi": "Yesil", "icon": "fa5s.cogs", "label": " Program Oluştur"}, self.visual_settings)
        self.yurt_generate_btn.clicked.connect(self._generate_yurt_schedule)
        self.yurt_export_btn = QPushButton()
        apply_styles_from_config(self.yurt_export_btn, {"base": "StandartButon.base", "renk_temasi": "Mavi", "icon": "fa5s.file-excel", "label": " Excel'e Aktar"}, self.visual_settings)
        self.yurt_export_btn.clicked.connect(self._export_yurt_schedule_to_excel)
        self.yurt_print_btn = QPushButton()
        apply_styles_from_config(self.yurt_print_btn, {"base": "StandartButon.base", "renk_temasi": "Gri", "icon": "fa5s.print", "label": " Yazdır"}, self.visual_settings)
        self.yurt_print_btn.clicked.connect(self._handle_print_yurt_schedule)
        controls_layout.addWidget(self.yurt_settings_btn)
        controls_layout.addWidget(self.yurt_generate_btn)
        controls_layout.addWidget(self.yurt_export_btn)
        controls_layout.addWidget(self.yurt_print_btn)
        left_layout.addLayout(controls_layout)
        # 2. Takvim Tablosu
        self.yurt_calendar_table = QTableWidget()
        self.yurt_calendar_table.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.yurt_calendar_table.customContextMenuRequested.connect(self._show_yurt_duty_context_menu)
        self.yurt_calendar_table.setColumnCount(7)
        self.yurt_calendar_table.setHorizontalHeaderLabels(["Pazartesi", "Salı", "Çarşamba", "Perşembe", "Cuma", "Cumartesi", "Pazar"])
        self.yurt_calendar_table.setRowCount(6) # 6 hafta (max)
        self.yurt_calendar_table.verticalHeader().setVisible(False)
        self.yurt_calendar_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.yurt_calendar_table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        # Stili uygula
        apply_styles_from_config(self.yurt_calendar_table, ['ProgramSayfasi', 'ScheduleTable'], self.visual_settings)
        # Gün başlıklarını esnet
        self.yurt_calendar_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        left_layout.addWidget(self.yurt_calendar_table)
        rules_group = QGroupBox("Belletmen Görevleri")
        apply_styles_from_config(rules_group, ['Kisitlamalar', 'Labels'], self.visual_settings)
        rules_layout = QVBoxLayout(rules_group)
        self.yurt_rules_label = QLabel("Ayarlar'dan kuralları belirleyin...")
        self.yurt_rules_label.setWordWrap(True)
        apply_styles_from_config(self.yurt_rules_label, ['ProgramSayfasi', 'InfoLabel'], self.visual_settings)
        # Kuralların siyah görünmesini garantile
        self.yurt_rules_label.setStyleSheet("color: #333333; font-weight: normal;") 
        rules_layout.addWidget(self.yurt_rules_label)
        left_layout.addWidget(rules_group)
        # --- Sağ Taraf: Belletmen Öğretmen Listesi ---
        right_layout = QVBoxLayout()
        right_layout.setContentsMargins(10, 0, 0, 0) # Sol kenardan ayır
        right_label = QLabel("Belletmen Öğretmenler")
        apply_styles_from_config(right_label, ['VeriYonetimi', 'HeaderLabel'], self.visual_settings)
        self.yurt_teacher_list = QListWidget()
        apply_styles_from_config(self.yurt_teacher_list, ['VeriYonetimi', 'ListWidget'], self.visual_settings)
        self.yurt_sync_btn = QPushButton("Listeyi Yenile")
        apply_styles_from_config(self.yurt_sync_btn, {"base": "StandartButon.base", "renk_temasi": "Gri"}, self.visual_settings)
        right_layout.addWidget(right_label)
        right_layout.addWidget(self.yurt_teacher_list)
        right_layout.addWidget(self.yurt_sync_btn)
        # Ana layout'a ekle
        main_layout.addLayout(left_layout, 5) # Sol taraf 5 birim
        main_layout.addLayout(right_layout, 2) # Sağ taraf 2 birim
        return yurt_tab_widget
    def _populate_yurt_controls(self):
        """Yurt Nöbeti sekmesindeki Ay ve Yıl seçicilerini doldurur."""
        if not hasattr(self, 'yurt_month_selector'):
            return # Arayüz henüz yüklenmemişse çık
        self.yurt_month_selector.blockSignals(True)
        self.yurt_month_selector.clear()
        # Türkçe ay isimleri
        aylar = [
            "Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran",
            "Temmuz", "Ağustos", "Eylül", "Ekim", "Kasım", "Aralık"
        ]
        for i, ay in enumerate(aylar):
            self.yurt_month_selector.addItem(ay, i + 1) # Veri olarak ay numarasını (1-12) sakla
        # Mevcut ayı seç
        current_month_index = datetime.now().month - 1
        self.yurt_month_selector.setCurrentIndex(current_month_index)
        self.yurt_year_spinbox.setValue(datetime.now().year)
        self.yurt_month_selector.blockSignals(False)
        # Sinyalleri bağla (Arayüzü yenilemek için)
        self.yurt_month_selector.currentIndexChanged.connect(self._setup_yurt_calendar_table)
        self.yurt_year_spinbox.valueChanged.connect(self._setup_yurt_calendar_table)
        self.yurt_sync_btn.clicked.connect(self._load_yurt_teacher_list)
    def _load_yurt_teacher_list(self):
        """
        Veri Yönetimi'ndeki öğretmen listesinden 'belletmen_mi == 1'
        olanları filtreler ve Yurt Nöbeti listesine yükler.
        """
        if not hasattr(self, 'yurt_teacher_list'):
            return # Arayüz hazır değil
        self.yurt_teacher_list.clear()
        # Ana hafıza listesinden (teachers_temp) filtrele
        belletmenler = [t for t in self.teachers_temp if t.belletmen_mi == 1]
        if not belletmenler:
            self.yurt_teacher_list.addItem("[Belletmen Öğretmen Yok]")
            return
        sorted_teachers = sorted(belletmenler, key=lambda t: locale.strxfrm(t.ad_soyad))
        for teacher in sorted_teachers:
            item = QListWidgetItem(f"{teacher.ad_soyad} ({teacher.brans})")
            item.setData(Qt.ItemDataRole.UserRole, teacher.ogretmen_id)
            self.yurt_teacher_list.addItem(item)
        print(f"{len(belletmenler)} adet belletmen öğretmen listeye yüklendi.")
    def _setup_yurt_calendar_table(self):
        """
        Seçilen Ay ve Yıla göre yurt nöbet takvimini (QTableWidget)
        hazırlar (Günleri yazar, hücreleri boşaltır).
        """
        if not hasattr(self, 'yurt_calendar_table'):
            return # Arayüz hazır değil
        try:
            yil = self.yurt_year_spinbox.value()
            ay = self.yurt_month_selector.currentData() # 1-12
            if ay is None: return
        except Exception:
            return # Arayüz henüz tam yüklenmemiş olabilir
        table = self.yurt_calendar_table
        table.clearContents() # Sadece içeriği temizle
        # Ayın ilk gününün haftanın hangi günü olduğunu bul (0=Pzt, 6=Paz)
        ilk_gun = date(yil, ay, 1)
        ilk_gun_index = ilk_gun.weekday() 
        # Ayın kaç gün çektiğini bul
        import calendar
        gun_sayisi = calendar.monthrange(yil, ay)[1]
        mevcut_gun = 1
        varsayilan_font = QFont("Arial", 9)
        gun_font = QFont("Arial", 10, QFont.Weight.Bold)
        for r in range(6): # 6 hafta
            for c in range(7): # 7 gün
                item = QTableWidgetItem()
                # Doğru hücreye (ilk günden başlayarak) günleri yaz
                if (r == 0 and c >= ilk_gun_index) or (r > 0 and mevcut_gun <= gun_sayisi):
                    # --- Gün Numarası ---
                    gun_label = QLabel(f"<b>{mevcut_gun}</b>")
                    gun_label.setAlignment(Qt.AlignmentFlag.AlignTop | Qt.AlignmentFlag.AlignHCenter)
                    gun_label.setStyleSheet("background-color: #EFEFEF; color: #333; padding: 2px; border-bottom: 1px solid #CCC;")
                    # --- Nöbetçi Listesi (Şimdilik boş) ---
                    nobetci_listesi = QLabel("-\n-\n-") # 3 satırlık yer tutucu
                    nobetci_listesi.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
                    nobetci_listesi.setWordWrap(True)
                    nobetci_listesi.setStyleSheet("padding-left: 5px;")
                    # Hücre için bir widget ve layout oluştur
                    cell_widget = QWidget()
                    cell_layout = QVBoxLayout(cell_widget)
                    cell_layout.setContentsMargins(0,0,0,0)
                    cell_layout.setSpacing(0)
                    cell_layout.addWidget(gun_label)
                    cell_layout.addWidget(nobetci_listesi, 1) # Esneyen kısım
                    table.setCellWidget(r, c, cell_widget)
                    mevcut_gun += 1
                else:
                    # Ayın dışında kalan (gri) hücreler
                    item.setBackground(QColor("#F8F8F8"))
                    item.setFlags(item.flags() & ~Qt.ItemFlag.ItemIsSelectable)
                    table.setItem(r, c, item)
            table.setRowHeight(r, 100) # Satır yüksekliğini ayarla
        print(f"Yurt Takvimi: {yil}-{ay} için arayüz hazırlandı.")
        self._display_yurt_schedule_on_calendar()
        # self._load_yurt_schedule_data() # Kayıtlı veriyi yükle (bir sonraki adım)
    def _load_yurt_schedule_data(self):
        """Kullanıcıya özel yurt nöbet programını JSON'dan yükler."""
        if not self.yurt_schedule_path:
            print("HATA: Yurt programı yüklenemedi. yurt_schedule_path ayarlanmamış.")
            self.yurt_schedule_data = {}
            return
        try:
            with open(self.yurt_schedule_path, 'r', encoding='utf-8') as f:
                self.yurt_schedule_data = json.load(f)
            print(f"Yurt nöbet programı yüklendi: {self.yurt_schedule_path}")
        except FileNotFoundError:
            print(f"'{self.yurt_schedule_path}' bulunamadı. Boş yurt programı ile başlanıyor.")
            self.yurt_schedule_data = {}
        except Exception as e:
            print(f"Yurt nöbet programı yüklenirken hata oluştu: {e}")
            self.yurt_schedule_data = {}
    def _open_yurt_settings_dialog(self):
        """Yurt Nöbet Ayarları penceresini açar ve ayarları kaydeder."""
        # 1. Mevcut ayarları 'visual_settings'ten oku (varsa)
        #    Varsayılan ayarları burada da tanımla
        varsayilan_ayarlar = {
            "hafta_ici_sayisi": 2,
            "hafta_sonu_sayisi": 3,
            "min_dinlenme_gunu": 7
        }
        current_settings = self.visual_settings.get("YurtNobetAyarlari", varsayilan_ayarlar)
        # 2. Diyalogu aç
        dialog = YurtSettingsDialog(current_settings, self)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            # 3. Yeni ayarları al
            new_settings = dialog.get_settings()
            # 4. 'visual_settings' sözlüğünü güncelle
            self.visual_settings["YurtNobetAyarlari"] = new_settings
            # 5. Ana ayar dosyasını (örn: admin_settings.json) diske kaydet
            if self._save_visual_settings():
                self._update_yurt_rules_label()
                self.show_themed_messagebox('information', "Kaydedildi", "Yurt nöbet ayarları başarıyla kaydedildi.")
            else:
                self.show_themed_messagebox('critical', "Hata", "Ayarlar kaydedilirken bir sorun oluştu.")
    def _save_yurt_schedule_data(self):
        """Kullanıcıya özel yurt nöbet programını JSON'a kaydeder."""
        if not self.yurt_schedule_path:
            print("HATA: Yurt programı kaydedilemedi. yurt_schedule_path ayarlanmamış.")
            return False
        try:
            with open(self.yurt_schedule_path, 'w', encoding='utf-8') as f:
                json.dump(self.yurt_schedule_data, f, ensure_ascii=False, indent=2)
            print(f"Yurt nöbet programı kaydedildi: {self.yurt_schedule_path}")
            return True
        except Exception as e:
            self.show_themed_messagebox('critical', "Kayıt Hatası",
                                        "Yurt nöbet programı kaydedilirken bir hata oluştu:",
                                        informative_text=str(e))
            return False
    def _display_yurt_schedule_on_calendar(self):
        """
        Hafızadaki 'self.yurt_schedule_data' verisini okur ve
        'self.yurt_calendar_table' takvimini bu veriyle doldurur.
        """
        if not hasattr(self, 'yurt_calendar_table'):
            return # Arayüz hazır değil
        print("Mevcut yurt programı takvime yükleniyor...")
        table = self.yurt_calendar_table
        for r in range(table.rowCount()):
            for c in range(table.columnCount()):
                cell_widget = table.cellWidget(r, c)
                if not cell_widget:
                    continue # Bu hücre ayın dışında (gri hücre)
                # Hücredeki etiketleri bul
                gun_label = cell_widget.findChild(QLabel)
                nobetci_listesi = cell_widget.findChildren(QLabel)[-1] # (İkincisi, yani sonuncu olan)
                if not gun_label or not nobetci_listesi:
                    continue
                # Gün numarasını etiketten al (örn: "<b>15</b>")
                try:
                    gun_str = gun_label.text().replace("<b>", "").replace("</b>", "")
                    gun = int(gun_str)
                    yil = self.yurt_year_spinbox.value()
                    ay = self.yurt_month_selector.currentData()
                    # Bu güne ait ISO tarih formatını oluştur (örn: "2025-11-15")
                    tarih_str = f"{yil}-{ay:02d}-{gun:02d}"
                    # Veritabanında bu tarih için kayıt var mı?
                    gun_verisi = self.yurt_schedule_data.get(tarih_str)
                    if gun_verisi:
                        # "Nöbet" anahtarı altındaki isim listesini al (veya diğer anahtarlar)
                        # Şimdilik sadece "Nöbet" olduğunu varsayıyoruz
                        isimler = gun_verisi.get("Nöbet", [])
                        if isimler:
                            nobetci_listesi.setText("\n".join(isimler))
                            nobetci_listesi.setStyleSheet("padding-left: 5px; color: #000000;") # Siyah
                        else:
                            nobetci_listesi.setText("-")
                            nobetci_listesi.setStyleSheet("padding-left: 5px; color: #999999;") # Gri
                    else:
                        # O gün için veri yoksa
                        nobetci_listesi.setText("-")
                        nobetci_listesi.setStyleSheet("padding-left: 5px; color: #999999;") # Gri
                except (ValueError, TypeError):
                    continue # Gün etiketi okunamadı (boş hücre vb.)
    def _generate_yurt_schedule(self):
        """
        Seçili ay/yıl için, ayarlara ve adil dağıtım ilkesine göre
        yeni bir yurt nöbet programı oluşturur. (DÜZELTİLMİŞ VERSİYON)
        """
        print("Yurt nöbet programı oluşturma başlatıldı...")
        # 1. Girdileri Topla
        try:
            yil = self.yurt_year_spinbox.value()
            ay = self.yurt_month_selector.currentData()
            ay_adi = self.yurt_month_selector.currentText()
            # Ayarları al
            ayarlar = self.visual_settings.get("YurtNobetAyarlari", {
                "hafta_ici_sayisi": 2,
                "hafta_sonu_sayisi": 3,
                "min_dinlenme_gunu": 7
            })
            # --- DÜZELTME BURADA BAŞLIYOR ---
            # Belletmen öğretmenleri 'self.teachers_temp_map' yerine
            # DOĞRUDAN GÜNCEL 'self.teachers_temp' listesinden filtreleyerek al.
            belletmenler = [t for t in self.teachers_temp if t.belletmen_mi == 1]
            # (Arayüzdeki 'self.yurt_teacher_list' listesini okumaya gerek kalmadı,
            #  çünkü bu yöntem daha güvenilir ve veri kaynağıyla tutarlıdır.)
            # --- DÜZELTME SONU ---
            if not belletmenler:
                self.show_themed_messagebox('warning', "Eksik Öğretmen", "Nöbet programı oluşturulamadı.\nListede 'Belletmen' olarak işaretlenmiş hiç öğretmen bulunamadı.")
                return
            min_gerekli_ogretmen = max(ayarlar["hafta_ici_sayisi"], ayarlar["hafta_sonu_sayisi"])
            if len(belletmenler) < min_gerekli_ogretmen:
                self.show_themed_messagebox('warning', "Yetersiz Öğretmen", 
                    f"Nöbet programı oluşturulamadı.\nEn az {min_gerekli_ogretmen} belletmen öğretmen gerekli, ancak sadece {len(belletmenler)} öğretmen bulundu.")
                return
        except Exception as e:
            self.show_themed_messagebox('critical', "Hata", "Program oluşturma başlatılamadı:", informative_text=str(e))
            return
        # 2. Onay İste (Aynı)
        reply = self.show_themed_messagebox('question', "Onay",
            f"{yil} {ay_adi} ayı için yeni bir yurt nöbet programı oluşturulacak.\nBu aydaki mevcut nöbet verilerinin üzerine yazılacaktır.\n\nDevam etmek istiyor musunuz?",
            buttons=QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            default_button=QMessageBox.StandardButton.No
        )
        if reply == QMessageBox.StandardButton.No:
            return
        # 3. Algoritmayı Çalıştır (Adil Dağıtım) (Aynı)
        import calendar
        gun_sayisi = calendar.monthrange(yil, ay)[1]
        # Ayın ilk gününü bul
        ay_in_ilk_gunu = date(yil, ay, 1)
        ilk_gun_weekday = ay_in_ilk_gunu.weekday() # 0=Pzt, 5=Cmt, 6=Paz
        baslangic_gunu = 1 # Varsayılan olarak ayın 1'i
        if ilk_gun_weekday == 5: # Cumartesi
            baslangic_gunu = 3 # Ayın 3'ü olan Pazartesi'den başla
        elif ilk_gun_weekday == 6: # Pazar
            baslangic_gunu = 2 # Ayın 2'si olan Pazartesi'den başla
        if baslangic_gunu > 1:
            print(f"Bilgi: Ayın 1'i haftasonu ({ay_in_ilk_gunu.strftime('%A')}). Nöbet programı ayın {baslangic_gunu}'inden (Pazartesi) başlatılacak.")
        last_duty_tracker = {t.ogretmen_id: date.min for t in belletmenler}
        belletmen_map = {t.ogretmen_id: t for t in belletmenler}
        new_schedule_data = {}
        print(f"{yil}-{ay} ayı için {gun_sayisi} gün üzerinden planlama yapılıyor...")
        try:
            for gun in range(baslangic_gunu, gun_sayisi + 1):
                current_date = date(yil, ay, gun)
                weekday = current_date.weekday() # 0=Pzt, 5=Cmt, 6=Paz
                is_weekend = weekday >= 5 
                needed_count = ayarlar["hafta_sonu_sayisi"] if is_weekend else ayarlar["hafta_ici_sayisi"]
                adaylar = []
                for teacher_id, last_duty_date in last_duty_tracker.items():
                    gun_farki = (current_date - last_duty_date).days
                    if gun_farki > ayarlar["min_dinlenme_gunu"]:
                        adaylar.append(teacher_id)
                if len(adaylar) < needed_count:
                    print(f"UYARI: {current_date} için dinlenmiş öğretmen ({len(adaylar)}) sayısı yetersiz ({needed_count}). Kural ihlal edilecek.")
                    sorted_by_rest = sorted(last_duty_tracker.items(), key=lambda item: item[1])
                    secilen_idler = [t_id for t_id, _ in sorted_by_rest[:needed_count]]
                else:
                    aday_ve_tarihleri = [(t_id, last_duty_tracker[t_id]) for t_id in adaylar]
                    sorted_adaylar = sorted(aday_ve_tarihleri, key=lambda item: item[1])
                    secilen_idler = [t_id for t_id, _ in sorted_adaylar[:needed_count]]
                tarih_str = current_date.isoformat()
                secilen_isimler = [belletmen_map[t_id].ad_soyad for t_id in secilen_idler]
                new_schedule_data[tarih_str] = {
                    "Nöbet": sorted(secilen_isimler) 
                }
                for t_id in secilen_idler:
                    last_duty_tracker[t_id] = current_date
        except Exception as e:
            self.show_themed_messagebox('critical', "Algoritma Hatası", "Nöbet programı oluşturulurken beklenmedik bir hata oluştu:", informative_text=str(e))
            import traceback
            traceback.print_exc()
            return
        # 4. Kaydet ve Görüntüle (Aynı)
        self.yurt_schedule_data.update(new_schedule_data)
        if self._save_yurt_schedule_data():
            self.show_themed_messagebox('information', "Başarılı", f"{yil} {ay_adi} ayı yurt nöbet programı başarıyla oluşturuldu ve kaydedildi.")
            self._display_yurt_schedule_on_calendar()
        else:
            self.show_themed_messagebox('warning', "Hata", "Program oluşturuldu ancak diske kaydedilirken bir hata oluştu.")
    def _export_yurt_schedule_to_excel(self):
        """
        Oluşturulmuş yurt nöbet programını (self.yurt_schedule_data) 
        seçili ay/yıla göre formatlı bir Excel takvimine aktarır. (BAŞLIK VE KURAL EKLENDİ - v2)
        """
        print("Yurt nöbet programı Excel'e aktarılıyor...")
        # 1. Gerekli Verileri Al
        try:
            yil = self.yurt_year_spinbox.value()
            ay = self.yurt_month_selector.currentData()
            ay_adi = self.yurt_month_selector.currentText()
            if not self.yurt_schedule_data:
                self.show_themed_messagebox('warning', "Veri Yok", "Dışa aktarılacak oluşturulmuş bir yurt nöbet programı verisi bulunmuyor.")
                return
        except Exception as e:
            self.show_themed_messagebox('critical', "Hata", "Dışa aktarma verileri alınamadı:", informative_text=str(e))
            return
        # 2. Kayıt Yerini Sor
        timestamp = datetime.now().strftime("%Y%m%d")
        default_filename = resource_path(f"Yurt_Nobet_Programi_{self.current_username}_{yil}_{ay_adi}_{timestamp}.xlsx")
        save_path, _ = QFileDialog.getSaveFileName(self, "Excel Dosyasını Kaydet", default_filename, "Excel Dosyaları (*.xlsx)")
        if not save_path: return
        # 3. Excel Çalışma Kitabını Oluştur
        try:
            wb = Workbook()
            ws = wb.active
            ws.title = f"Yurt Nöbeti {ay_adi} {yil}"
            # --- YENİ: BAŞLIKLARI EKLE (Kural #1 ve #3) ---
            title_font = Font(bold=True, name='Calibri', size=14)
            subtitle_font = Font(bold=True, name='Calibri', size=12)
            center_alignment_wrap = Alignment(horizontal='center', vertical='center', wrap_text=True)
            # Kural #1: Ana Başlık (A1)
            full_title_str, _ = self._get_full_duty_title(self.yurt_month_selector, is_yurt=True)
            ws.merge_cells('A1:G1')
            title_cell = ws['A1']
            title_cell.value = full_title_str
            title_cell.font = title_font
            title_cell.alignment = center_alignment_wrap
            # Kural #3: Alt Başlık (A2)
            ws.merge_cells('A2:G2')
            subtitle_cell = ws['A2']
            subtitle_cell.value = "NÖBETÇİ ÖĞRETMENLER VE NÖBETÇİ İDARECİLER" # Yurt için de aynı istendi
            subtitle_cell.font = subtitle_font
            subtitle_cell.alignment = center_alignment_wrap
            ws.row_dimensions[1].height = 25
            ws.row_dimensions[2].height = 20
            # --- BAŞLIK SONU ---
            # 4. Takvim Verisini Oluştur
            month_calendar = calendar.monthcalendar(yil, ay)
            days_tr = ["Pazartesi", "Salı", "Çarşamba", "Perşembe", "Cuma", "Cumartesi", "Pazar"]
            # Başlık satırını 3. SATIRA ekle
            ws.append(days_tr) # Bu A3:G3 hücresine gider
            # 5. Veriyi Excel'e Yaz
            for week in month_calendar:
                excel_row = []
                for day in week:
                    if day == 0:
                        excel_row.append(None) 
                    else:
                        tarih_str = f"{yil}-{ay:02d}-{day:02d}"
                        gun_verisi = self.yurt_schedule_data.get(tarih_str)
                        cell_content = f"{day}\n\n" 
                        if gun_verisi:
                            isimler = gun_verisi.get("Nöbet", [])
                            cell_content += "\n".join(isimler)
                        excel_row.append(cell_content)
                ws.append(excel_row)
            # 6. Excel'i Stillendir
            header_font = Font(bold=True, name='Calibri', size=12)
            header_fill = Border(bottom=Side(style='thick'))
            cell_align = Alignment(horizontal='left', vertical='top', wrap_text=True)
            cell_font = Font(name='Calibri', size=10)
            thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
            weekend_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
            empty_fill = PatternFill(start_color="F8F8F8", end_color="F8F8F8", fill_type="solid")
            for i, col_letter in enumerate("ABCDEFG"):
                ws.column_dimensions[col_letter].width = 25
            ws.row_dimensions[3].height = 30 # Gün adları satırı
            for r in range(4, ws.max_row + 1):
                ws.row_dimensions[r].height = 100 
            for r_idx, row in enumerate(ws.iter_rows(min_row=3, max_row=ws.max_row, min_col=1, max_col=7), 3):
                for c_idx, cell in enumerate(row, 1):
                    if r_idx == 3:
                        cell.font = header_font
                        cell.alignment = center_alignment_wrap
                        cell.border = header_fill
                    else:
                        cell.border = thin_border
                        cell.alignment = cell_align
                        cell.font = cell_font
                        if c_idx == 6 or c_idx == 7:
                            cell.fill = weekend_fill
                        if cell.value is None:
                            cell.fill = empty_fill
            # --- Kural #4: Bilgilendirme Metni Ekle ---
            ws.append([]) # Boş satır ekle
            info_row_idx = ws.max_row
            ws.merge_cells(f'A{info_row_idx}:G{info_row_idx}')
            info_cell = ws[f'A{info_row_idx}'] # <<< DEĞİŞİKLİK (worksheet -> ws)
            info_cell.value = "Yukarıda yazılı günde ve yerde Belletmen Öğretmen olarak görevlendirildiniz."
            info_cell.font = Font(name='Calibri', size=11, bold=True, italic=True)
            info_cell.alignment = Alignment(horizontal='center', vertical='center')
            ws.row_dimensions[info_row_idx].height = 25 # <<< DEĞİŞİKLİK (worksheet -> ws)
            # --- Kural #4 Sonu ---
            # --- Kural #5: Görevleri Ekle ---
            if hasattr(self, 'yurt_rules_label'):
                ws.append([])
                rules_text = self.yurt_rules_label.text().strip()
                # Markdown'dan temizle
                rules_text = rules_text.replace("**", "").replace("*", "")
                rules_row_idx = ws.max_row + 1
                ws.merge_cells(f'A{rules_row_idx}:G{rules_row_idx}')
                rules_cell = ws[f'A{rules_row_idx}'] # <<< DEĞİŞİKLİK
                rules_cell.value = rules_text # Yurt kuralları zaten başlık içeriyor
                rules_cell.font = Font(name='Calibri', size=9, italic=False)
                rules_cell.alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)
                line_count = rules_text.count('\n') + 2
                ws.row_dimensions[rules_row_idx].height = max(line_count * 15, 30) # <<< DEĞİŞİKLİK
            # --- Kural #5 Sonu ---
            # 7. Kaydet ve Bilgilendir
            wb.save(save_path)
            self.show_themed_messagebox('information', "Başarılı",
                                        f"{ay_adi} {yil} ayı yurt nöbet programı başarıyla Excel'e aktarıldı.",
                                        informative_text=save_path)
        except ImportError:
             self.show_themed_messagebox('critical', "Eksik Kütüphane",
                                         "Excel'e aktarmak için 'openpyxl' kütüphanesi gereklidir.\nLütfen terminale 'pip install openpyxl' yazarak kurun.")
        except PermissionError:
             self.show_themed_messagebox('critical', "Erişim Hatası",
                                         f"Dosya kaydedilemedi.\n'{os.path.basename(save_path)}' dosyası başka bir programda açık olabilir.",
                                         informative_text=save_path)
        except Exception as e:
            self.show_themed_messagebox('critical', "Excel Aktarma Hatası",
                                        "Excel dosyası oluşturulurken beklenmedik bir hata oluştu:",
                                        informative_text=str(e))
            import traceback
            traceback.print_exc()
    def _show_gunduz_duty_context_menu(self, pos):
        """ 'Gündüz Nöbeti' tablosunda sağ tık menüsünü gösterir. """
        table = self.monthly_duty_table
        item = table.itemAt(pos)
        if item is None: return
        row = item.row()
        col = item.column()
        # Seçili haftanın index'ini al
        week_index = self.duty_period_selector.currentData()
        if week_index == -1 or week_index >= len(self.duty_manager.weekly_daily_schedules):
            return # Geçersiz hafta
        # Hücre bilgilerini al
        location_name = table.verticalHeaderItem(row).text()
        day_index = col # Sütun index'i (0=Pzt, 1=Salı...)
        # Mevcut öğretmenleri al
        try:
            current_names = self.duty_manager.weekly_daily_schedules[week_index][day_index][location_name]
            # İsimlerden ID'leri bul (daha güvenli)
            current_ids = [t.ogretmen_id for t in self.teachers_temp if t.ad_soyad in current_names]
        except (KeyError, IndexError):
            current_ids = []
            current_names = []
        # Menüyü oluştur
        menu = QMenu(self)
        edit_action = menu.addAction(qta.icon('fa5s.user-edit'), "Nöbetçi Öğretmen(ler)i Düzenle...")
        clear_action = menu.addAction(qta.icon('fa5s.user-minus'), "Nöbetçileri Temizle")
        if not current_names:
            clear_action.setEnabled(False)
        action = menu.exec(table.viewport().mapToGlobal(pos))
        if action == edit_action:
            self._manually_edit_gunduz_duty(week_index, day_index, location_name, current_ids)
        elif action == clear_action:
            self._manually_edit_gunduz_duty(week_index, day_index, location_name, [], is_clearing=True)
    def _manually_edit_gunduz_duty(self, week_index, day_index, location_name, current_ids, is_clearing=False):
        """ 
        'Gündüz Nöbeti' için (Yeni Çift Liste Diyalog) öğretmen seçme penceresini açar ve veriyi günceller.
        """
        new_ids = []
        if not is_clearing:
            # Gündüz nöbeti için hariç tutulmayan TÜM öğretmenleri al (HAVUZ)
            all_available_teachers = [t for t in self.teachers_temp if t.ogretmen_id not in self.duty_manager.excluded_teacher_ids]
            # Yeni diyalog penceresini çağır (Havuz, Mevcut Görevliler)
            dialog = TeacherSelectionDialog(all_available_teachers, current_ids, None, self)
            if not dialog.exec():
                return # İptal edildi
            new_ids = dialog.get_selected_teacher_ids()
        # Veriyi Güncelle (Kalan kod aynı)
        try:
            # ... (kod aynı) ...
            new_names = [self.teachers_temp_map[tid].ad_soyad for tid in new_ids]
            self.duty_manager.weekly_daily_schedules[week_index][day_index][location_name] = sorted(new_names)
            self._save_duty_assignments_state()
            self._display_selected_duty_period()
            self.show_themed_messagebox('information', "Başarılı",
                f"{day_index}. gün, {location_name} nöbeti güncellendi.")
        except Exception as e:
            self.show_themed_messagebox('critical', "Hata", "Nöbet güncellenirken bir hata oluştu:", informative_text=str(e))
    def _get_yurt_date_from_pos(self, table, pos) -> Optional[str]:
        """ Sağ tıklanan hücreden ISO tarihini (örn: 2025-11-10) alır. """
        cell_widget = table.cellWidget(table.rowAt(pos.y()), table.columnAt(pos.x()))
        if not cell_widget:
            return None # Ay dışı (gri) hücre
        try:
            gun_label = cell_widget.findChild(QLabel)
            gun_str = gun_label.text().replace("<b>", "").replace("</b>", "")
            gun = int(gun_str)
            yil = self.yurt_year_spinbox.value()
            ay = self.yurt_month_selector.currentData()
            tarih_str = f"{yil}-{ay:02d}-{gun:02d}"
            return tarih_str
        except (ValueError, TypeError, AttributeError):
            return None # Geçersiz hücre
    def _show_yurt_duty_context_menu(self, pos):
        """ 'Yurt Nöbeti' takviminde sağ tık menüsünü gösterir. """
        table = self.yurt_calendar_table
        tarih_str = self._get_yurt_date_from_pos(table, pos)
        if tarih_str is None:
            return
        # Mevcut öğretmenleri al
        gun_verisi = self.yurt_schedule_data.get(tarih_str, {})
        current_names = gun_verisi.get("Nöbet", [])
        # İsimlerden ID'leri bul (sadece belletmen olanlar arasından)
        current_ids = [t.ogretmen_id for t in self.teachers_temp if t.ad_soyad in current_names and t.belletmen_mi == 1]
        menu = QMenu(self)
        edit_action = menu.addAction(qta.icon('fa5s.user-edit'), f"{tarih_str} Nöbetçilerini Düzenle...")
        clear_action = menu.addAction(qta.icon('fa5s.user-minus'), "Nöbetçileri Temizle")
        if not current_names:
            clear_action.setEnabled(False)
        action = menu.exec(table.viewport().mapToGlobal(pos))
        if action == edit_action:
            self._manually_edit_yurt_duty(tarih_str, current_ids)
        elif action == clear_action:
            self._manually_edit_yurt_duty(tarih_str, [], is_clearing=True)
    def _manually_edit_yurt_duty(self, tarih_str: str, current_ids: List[int], is_clearing=False):
        """ 
        'Yurt Nöbeti' için (Yeni Çift Liste Diyalog) öğretmen seçme penceresini açar ve veriyi günceller.
        """
        new_ids = []
        if not is_clearing:
            # Sadece "Belletmen" olan öğretmenleri al (HAVUZ)
            all_belletmenler = [t for t in self.teachers_temp if t.belletmen_mi == 1]
            if not all_belletmenler:
                self.show_themed_messagebox('warning', "Öğretmen Yok", "Listede 'Belletmen' olarak işaretlenmiş hiç öğretmen bulunamadı.")
                return
            # Yeni diyalog penceresini çağır (Havuz, Mevcut Görevliler)
            dialog = TeacherSelectionDialog(all_belletmenler, current_ids, None, self)
            if not dialog.exec():
                return # İptal edildi
            new_ids = dialog.get_selected_teacher_ids()
        # Veriyi Güncelle (Kalan kod aynı)
        try:
            # ... (kod aynı) ...
            new_names = [self.teachers_temp_map[tid].ad_soyad for tid in new_ids]
            if not new_names:
                if tarih_str in self.yurt_schedule_data:
                    del self.yurt_schedule_data[tarih_str]
            else:
                if tarih_str not in self.yurt_schedule_data:
                    self.yurt_schedule_data[tarih_str] = {}
                self.yurt_schedule_data[tarih_str]["Nöbet"] = sorted(new_names)
            self._save_yurt_schedule_data()
            self._display_yurt_schedule_on_calendar() 
            self.show_themed_messagebox('information', "Başarılı",
                f"{tarih_str} tarihi için yurt nöbeti güncellendi.")
        except Exception as e:
            self.show_themed_messagebox('critical', "Hata", "Nöbet güncellenirken bir hata oluştu:", informative_text=str(e))
    def _handle_print_yurt_schedule(self):
        """ Yurt Nöbeti takvimini (QTableWidget) A4 Dikey olarak yazdırır. (BAŞLIKLAR GÜNCELLENDİ - v2) """
        table_widget = self.yurt_calendar_table
        if table_widget.rowCount() == 0:
            self.show_themed_messagebox('warning', "Uyarı", "Yazdırılacak yurt nöbet programı bulunmuyor.")
            return
        # 1. Verileri Hazırla (GÜNCELLENDİ - Kural #1, #3)
        full_title_str, _ = self._get_full_duty_title(self.yurt_month_selector, is_yurt=True)
        alt_baslik_str = "NÖBETÇİ ÖĞRETMENLER VE NÖBETÇİ İDARECİLER"
        days_tr = [table_widget.horizontalHeaderItem(i).text() for i in range(table_widget.columnCount())]
        num_rows = table_widget.rowCount()
        num_cols = table_widget.columnCount()
        # 2. Sahne ve Yazıcı Ayarları (A4 Dikey: 900 x 1272)
        scene_width = self.PAGE_WIDTH
        scene_height = self.PAGE_HEIGHT
        margin = 40
        scene = QGraphicsScene(0, 0, scene_width, scene_height)
        scene.setBackgroundBrush(QBrush(Qt.GlobalColor.white))
        pen = QPen(Qt.GlobalColor.black)
        # Fontlar
        title_font = QFont("Arial", 12, QFont.Weight.Bold)
        subtitle_font = QFont("Arial", 11, QFont.Weight.Bold) # Kural #3 için
        info_font = QFont("Arial", 10, QFont.Weight.Bold, italic=True) # Kural #4 için
        header_font = QFont("Arial", 10, QFont.Weight.Bold)
        cell_font = QFont("Arial", 8)
        day_num_font = QFont("Arial", 9, QFont.Weight.Bold)
        # 3. Başlıkları Çiz (GÜNCELLENDİ - Kural #1, #3)
        current_y = margin
        title_item = scene.addText(full_title_str, title_font)
        title_item.setDefaultTextColor(Qt.GlobalColor.black)
        title_item.setPos((scene_width - title_item.boundingRect().width()) / 2, current_y)
        current_y += 30
        subtitle_item = scene.addText(alt_baslik_str, subtitle_font)
        subtitle_item.setDefaultTextColor(Qt.GlobalColor.black)
        subtitle_item.setPos((scene_width - subtitle_item.boundingRect().width()) / 2, current_y)
        # 4. Tabloyu Çiz
        current_y += 40
        table_x = margin
        table_width = scene_width - (2 * margin)
        col_width = table_width / num_cols
        header_height = 35
        # Kural #4 ve #5 için altta yer bırak (150px)
        available_table_height = scene_height - current_y - margin - 150 
        row_height = available_table_height / num_rows # Kalan alanı 6 satıra böl
        # Tablo Başlıkları (Günler)
        for c in range(num_cols):
            rect = QRectF(table_x + (c * col_width), current_y, col_width, header_height)
            scene.addRect(rect, pen)
            text_item = scene.addText(days_tr[c], header_font)
            text_item.setDefaultTextColor(Qt.GlobalColor.black)
            text_rect = text_item.boundingRect()
            text_item.setPos(rect.left() + (rect.width() - text_rect.width()) / 2, rect.top() + (rect.height() - text_rect.height()) / 2)
        current_y += header_height
        # Tablo İçeriği
        for r in range(num_rows):
            for c in range(num_cols):
                rect = QRectF(table_x + (c * col_width), current_y, col_width, row_height)
                scene.addRect(rect, pen)
                cell_widget = table_widget.cellWidget(r, c)
                if cell_widget:
                    gun_label = cell_widget.findChild(QLabel)
                    gun_str = gun_label.text().replace("<b>", "").replace("</b>", "")
                    day_item = scene.addText(gun_str, day_num_font)
                    day_item.setDefaultTextColor(Qt.GlobalColor.black)
                    day_item.setPos(rect.left() + (col_width - day_item.boundingRect().width()) / 2, rect.top() + 5)
                    nobetci_listesi = cell_widget.findChildren(QLabel)[-1]
                    nobetci_str = nobetci_listesi.text()
                    if nobetci_str != "-":
                        text_item = scene.addText(nobetci_str, cell_font)
                        text_item.setDefaultTextColor(Qt.GlobalColor.black)
                        text_item.setTextWidth(col_width - 10) # Metnin taşmasını engelle
                        text_item.setPos(rect.left() + 5, rect.top() + 25)
            current_y += row_height
        # 5. Kural #4: Bilgilendirme Metni Ekle
        current_y += 10 # Tablo ile arasında boşluk
        info_text = "Yukarıda yazılı günde ve yerde Belletmen Öğretmen olarak görevlendirildiniz."
        info_rect = QRectF(table_x, current_y, table_width, 25)
        self.add_centered_text(scene, info_text, info_rect, info_font) # <<< DEĞİŞİKLİK
        current_y += 25
        # 6. Kural #5: Kuralları Ekle
        gorevler_text = self._get_belletmen_duties_text()
        # Markdown'dan temizle
        gorevler_text = gorevler_text.replace("**", "").replace("*", "")
        rules_item = QGraphicsTextItem()
        rules_item.setHtml(gorevler_text.replace('\n', '<br>'))
        rules_item.setFont(QFont("Arial", 7)) # Puntoyu biraz küçült
        rules_item.setTextWidth(table_width)
        rules_item.setPos(table_x, current_y + 10)
        scene.addItem(rules_item)
        # 7. Yazdır
        self.handle_print_scene(scene, QPageLayout.Orientation.Portrait)
    def _update_yurt_rules_label(self):
        """ 'Yurt Nöbeti' sekmesindeki kural etiketini JSON verisine göre günceller. """
        if not hasattr(self, 'yurt_rules_label'):
            return
        rules_text = self._get_belletmen_duties_text()
        self.yurt_rules_label.setText(rules_text)
    def _get_belletmen_duties_text(self):
        """ MEB yönetmeliğinden özetlenen belletmen görevlerini döndürür. """
        return (
            "• Öğrencilerin ders dışı eğitim, yeme, içme ve barınma işlerini yürütmek.\n"
            "• Etüt, yemekhane ve yatakhane düzenini sağlamak.\n"
            "• Günlük zaman çizelgesinin (yat, kalk, yemek vb.) uygulanmasını denetlemek.\n"
            "• Öğrencilerin temizlik ve disiplin işlerini takip etmek.\n"
            "• Hasta öğrencilerle ilgilenmek ve durumu idareye bildirmek.\n"
            "• Nöbet raporunu Pansiyon Nöbet Defteri'ne işlemek."
        )
    def _populate_duty_period_selector(self):
        """Nöbet dönemi seçici ComboBox'ını doldurur (YÖNLENDİRİCİ)."""
        self.duty_period_selector.blockSignals(True)
        self.duty_period_selector.clear()
        self.duty_period_selector.addItem("Dönem Seçiniz...", -1)
        schedules = self.duty_manager.weekly_daily_schedules
        if not schedules:
            print("Görüntülenecek nöbet programı bulunamadı.")
            self.duty_period_selector.blockSignals(False)
            return
        # --- YENİ YÖNLENDİRME MANTIĞI ---
        # Program oluşturulurken veya yüklenirken ayarlanan 'current_rotation_mode'
        # değişkenine bakarak hangi fonksiyonu çağıracağına karar ver.
        is_monthly_rotation = "Aylık" in self.duty_manager.current_rotation_mode
        first_start_date = self.duty_first_start_date
        if not first_start_date: # Eğer tarih yoksa, bugünün Pzt'sini varsay
            today = date.today()
            first_start_date = datetime.combine(today - timedelta(days=today.weekday()), datetime.min.time())
        # Yönlendirme:
        if is_monthly_rotation:
            self._populate_duty_period_selector_MONTHLY(schedules, first_start_date)
        else:
            self._populate_duty_period_selector_WEEKLY(schedules, first_start_date)
        # --- MANTIK SONU ---
        self.duty_period_selector.setCurrentIndex(1 if len(schedules) > 0 else 0) 
        self.duty_period_selector.blockSignals(False)
        print(f"Nöbet dönemi seçici, tespit edilen moda göre ({self.duty_manager.current_rotation_mode}) dolduruldu.")
    def _populate_duty_period_selector_WEEKLY(self, schedules, first_start_date):
        """SADECE haftalık rotasyon için combobox'ı doldurur."""
        print("Dönem listesi 'Haftalık' modda dolduruluyor...")
        for i, weekly_schedule in enumerate(schedules):
            # Haftanın başlangıç ve bitiş tarihlerini hesapla
            start_dt = first_start_date + timedelta(weeks=i) if first_start_date else None
            end_dt = start_dt + timedelta(days=4) if start_dt else None
            date_str = f"({start_dt.strftime('%d/%m/%Y')} - {end_dt.strftime('%d/%m/%Y')})" if start_dt else ""
            text = f"Hafta {i + 1} {date_str}"
            self.duty_period_selector.addItem(text, i) # Veri olarak hafta index'ini sakla
    def _populate_duty_period_selector_MONTHLY(self, schedules, first_start_date):
        """SADECE aylık rotasyon için combobox'ı doldurur (Takvim ayına ve 'lookahead' kuralına göre gruplar)."""
        print("Dönem listesi 'Aylık' modda (v2 - Takvim Gruplu) dolduruluyor...")
        aylar = ["", "Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran", "Temmuz", "Ağustos", "Eylül", "Ekim", "Kasım", "Aralık"]
        displayed_month_keys = set() # (Yıl, Ay) tuple'larını tutar
        first_week_index_of_month = -1
        start_date_of_month = None
        for i, weekly_schedule in enumerate(schedules):
            current_week_start_date = first_start_date + timedelta(weeks=i)
            # Bu haftanın hangi "Görünen Ay"a ait olduğunu bul
            display_month_date = current_week_start_date
            # Ayın 1'i bu haftanın içinde mi (Pazartesi'den Pazar'a)?
            sunday_of_this_week = current_week_start_date + timedelta(days=6)
            next_month_date = (current_week_start_date.replace(day=1) + timedelta(days=32)).replace(day=1)
            # Kural: Gelecek ayın 1'i bu haftanın içindeyse (Pazartesi-Pazar)
            if sunday_of_this_week >= next_month_date:
                next_month_weekday = next_month_date.weekday()
                # VE ayın 1'i Çarşamba veya sonrasındaysa, bu hafta bir ÖNCEKİ aya aittir
                if next_month_weekday >= 2: # 2=Çarşamba
                    display_month_date = current_week_start_date - timedelta(days=7) # Bir hafta geriye git (önceki ay)
            month_key = (display_month_date.year, display_month_date.month)
            # Bu ayı daha önce eklemediysek (yeni bir ayın başlangıcı)
            if month_key not in displayed_month_keys:
                # Önceki ayın (varsa) bitiş tarihini ayarla ve listeye ekle
                if start_date_of_month is not None and first_week_index_of_month != -1:
                    last_week_end_date = (first_start_date + timedelta(weeks=i-1)) + timedelta(days=4) # Bir önceki haftanın Cuması
                    date_str = f"({start_date_of_month.strftime('%d/%m/%Y')} - {last_week_end_date.strftime('%d/%m/%Y')})"
                    month_name = aylar[start_date_of_month.month]
                    #year_name = start_date_of_month.year
                    text = f"{month_name} {date_str}"
                    self.duty_period_selector.addItem(text, first_week_index_of_month)
                # Yeni ay için sıfırla
                displayed_month_keys.add(month_key)
                first_week_index_of_month = i
                start_date_of_month = current_week_start_date
        # Döngü bittikten sonra son kalan ayı da ekle
        if start_date_of_month is not None and first_week_index_of_month != -1:
            last_week_end_date = (first_start_date + timedelta(weeks=len(schedules)-1)) + timedelta(days=4) # Son haftanın Cuması
            date_str = f"({start_date_of_month.strftime('%d/%m/%Y')} - {last_week_end_date.strftime('%d/%m/%Y')})"
            month_name = aylar[start_date_of_month.month]
            #year_name = start_date_of_month.year
            text = f"{month_name} {date_str}"
            self.duty_period_selector.addItem(text, first_week_index_of_month)
    def _display_selected_duty_period(self):
        """Seçilen nöbet dönemine ait programı ana tabloda gösterir."""
        selected_index = self.duty_period_selector.currentData()
        table = self.monthly_duty_table
        if selected_index == -1 or selected_index >= len(self.duty_manager.schedules):
            table.clear()
            table.setRowCount(0)
            table.setColumnCount(0)
            print("Geçersiz dönem seçildi veya program yok, tablo temizlendi.")
            return
        schedule = self.duty_manager.schedules[selected_index]
        print(f"Dönem {schedule.week_number} görüntüleniyor...")
        # Tabloyu Ayarla
        locations = sorted(self.duty_manager.locations, key=lambda loc: loc.order)
        days_tr = ["Pazartesi", "Salı", "Çarşamba", "Perşembe", "Cuma"]
        num_rows = len(locations)
        num_cols = len(days_tr)
        table.setRowCount(num_rows)
        table.setColumnCount(num_cols)
        table.setHorizontalHeaderLabels(days_tr)
        # Dikey Başlıklar (Nöbet Yerleri)
        vertical_headers = [loc.name for loc in locations]
        table.setVerticalHeaderLabels(vertical_headers)
        # Hücreleri Doldur
        assignments_by_location: Dict[str, DutyAssignment] = {
            asg.location_id: asg for asg in schedule.assignments
        }
        for r, location in enumerate(locations): # Satırlar = Lokasyonlar
            for c in range(num_cols): # Sütunlar = Günler (0=Pzt, 1=Salı...)
                item = QTableWidgetItem("-") # Varsayılan olarak tire koy
                item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                assignment = assignments_by_location.get(location.id)
                if assignment:
                    # O günkü öğretmenleri al (Gün indeksi 'c' ile eşleşmeli)
                    # Not: Mevcut yapıda atamalar haftalık, yani her gün aynı.
                    # Eğer günlük değişen bir yapı olsaydı, burada 'c' gününe göre filtreleme gerekirdi.
                    teachers_text = "\n".join(assignment.teacher_names) if assignment.teacher_names else "-"
                    item.setText(teachers_text)
                table.setItem(r, c, item)
        # Stil ve Boyutlandırma
        table.resizeColumnsToContents()
        table.resizeRowsToContents()
        table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        table.verticalHeader().setSectionResizeMode(QHeaderView.ResizeMode.ResizeToContents) # İçeriğe sığdır
        # Tabloya tekrar stil uygula (içerik değişince bazen stil kaybolabiliyor)
        apply_styles_from_config(self.monthly_duty_table, ['ProgramSayfasi', 'ScheduleTable'], self.visual_settings)
    def _populate_admin_selectors(self):
        """Nöbetçi idareci seçimi ComboBox'larını doldurur."""
        admins = sorted(self.admins_temp, key=lambda a: locale.strxfrm(a.ad_soyad)) # Ad soyada göre sırala # Ad soyada göre sırala
        for day_index, combo in self.admin_selectors.items():
            combo.blockSignals(True)
            combo.clear()
            combo.addItem("[İdareci Seçiniz]", -1)
            # Sadece Müdür Yardımcılarını ekleyelim (veya tüm idarecileri isterseniz filtreyi kaldırın)
            for admin in admins:
                # if "Müdür Yrd" in admin.unvan: # İsteğe bağlı filtre
                    combo.addItem(admin.ad_soyad, admin.idareci_id)
            combo.setCurrentIndex(0) # Varsayılan olarak "[Seçiniz]" kalsın
            combo.blockSignals(False)
    def _load_teacher_duties(self):
        """ Nöbetçi öğretmenin görevlerini sabit metin olarak etikete yazar. """
        # Sabit görev metni
        duties_text = """
    **Nöbetçi Öğretmenin Bazı Görev ve Sorumlulukları:**
    * Dersler başlamadan önce, ders aralarında, öğle tatilinde ve ders bitiminde okulun bina ve tesisleri ile okul bahçesini gözetlemek.
    * Günlük vakit çizelgesini uygulamak.
    * Isınma, elektrik ve temizlik tesislerinin çalışıp çalışmadığını kontrol etmek, aksaklıkları okul yönetimine bildirmek.
    * Öğrenci davranışlarını izlemek, kurallara uymayanları uyarmak, durumu okul yönetimine bildirmek.
    * Beklenmedik olaylar (kaza, hastalık, yangın vb.) karşısında gerekli tedbirleri almak ve durumu okul yönetimine bildirmek.
    * Nöbeti sonunda "Nöbetçi Öğretmen Defteri"ne nöbet süresince önemli olayları ve aldığı tedbirleri belirten raporu yazmak.
    * Müdürün vereceği diğer görevleri yapmak.
    **Nöbetçi İdarecinin Bazı Görev ve Sorumlulukları:**
    * Günlük eğitimin başlamasından belirli bir süre önce okulda hazır bulunur ve çalışma süresinin bitiminde gerekli kontrolleri yaparak görevini tamamlar.
    * Nöbetçi öğretmenlerin ve personelin görevlerini yapıp yapmadıklarını izlemek, aksaklıkları gidermek.
    * Derslerin zamanında başlayıp bitmesini ve yoklamaların alınmasını sağlamak.
    * Öğrencilerin giriş-çıkışlarını, teneffüslerdeki davranışlarını, sınıfların havalandırılması ve temizliğini kontrol eder.
    * Günlük işleyişi (eğitim, beslenme, temizlik vb.) kontrol ederek Nöbet Defteri'ne işlemek.
    * Öğretmen ve idareciler, Milli Eğitim Bakanlığı Ortaöğretim Kurumları Yönetmeliği ve Öğretmenler Kurulu Toplantısı'nda alınan kararlara göre nöbet görevlerini yerine getirirler.
        """
        # Etiketin metnini ayarla
        if hasattr(self, 'teacher_duties_label'):
            self.teacher_duties_label.setText(duties_text.strip()) # strip() ile baştaki/sondaki boşlukları alalım
        else:
            print("UYARI: teacher_duties_label bulunamadı, görev metni ayarlanamadı.")
    def _open_locations_dialog(self):
        """Nöbet yerleri yönetim dialog'unu açar ve değişiklik olursa arayüzü günceller."""
        dialog = LocationManagementDialog(self.duty_manager, self)
        # Dialog kapatıldığında değişiklikleri kaydet ve arayüzü yenile
        if dialog.exec() == QDialog.DialogCode.Accepted:
            self._save_duty_data() # Değişiklikleri JSON'a kaydet
            print("Nöbet yerleri güncellendi.")
            # İleride nöbet programı görünümünü de yenileyebiliriz.
    def _open_generation_dialog(self):
        """
        (GÜNCELLENDİ - Ay/Yıl Seçimi)
        Program oluşturma dialog'unu açar ve birden fazla haftalık günlük program oluşturur.
        """
        self._sync_teachers_to_duty_manager() # Öğretmenleri senkronize et
        if not self.duty_manager.locations:
            self.show_themed_messagebox('warning', "Uyarı", "Önce 'N. Yerleri Yönetimi' bölümünden en az bir yer tanımlayın!")
            return
        if not self.duty_manager.teachers:
            self.show_themed_messagebox('warning', "Uyarı", "Öğretmen listesi boş. Lütfen öğretmen ekleyin veya senkronize edin.")
            return
        dialog = QDialog(self)
        dialog.setWindowTitle("Nöbet Programı Oluştur")
        layout = QFormLayout(dialog)
        # 1. Başlangıç Ay/Yıl
        start_date_py = date.today()
        # Mevcut program varsa, onun bitişinden sonraki Pazartesi'yi öner
        if self.duty_manager.weekly_daily_schedules and self.duty_first_start_date:
            try:
                # Bitiş tarihini (son haftanın başlangıcı + 7 gün) hesapla
                num_existing_weeks = len(self.duty_manager.weekly_daily_schedules)
                last_week_start_dt = self.duty_first_start_date + timedelta(weeks=num_existing_weeks)
                start_date_py = last_week_start_dt.date()
            except Exception as e:
                 print(f"Sonraki başlangıç tarihi hesaplanırken hata: {e}")
                 pass 
        aylar = ["Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran", "Temmuz", "Ağustos", "Eylül", "Ekim", "Kasım", "Aralık"]
        start_layout = QHBoxLayout()
        dialog.start_month_combo = NoScrollComboBox()
        for i, ay in enumerate(aylar):
            dialog.start_month_combo.addItem(ay, i + 1) # Veri: 1-12
        dialog.start_month_combo.setCurrentIndex(start_date_py.month - 1)
        dialog.start_year_spin = QSpinBox()
        dialog.start_year_spin.setRange(2024, 2040)
        dialog.start_year_spin.setValue(start_date_py.year)
        start_layout.addWidget(dialog.start_month_combo)
        start_layout.addWidget(dialog.start_year_spin)
        layout.addRow("Başlangıç Ayı:", start_layout)
        # 2. Bitiş Ay/Yıl
        end_layout = QHBoxLayout()
        dialog.end_month_combo = NoScrollComboBox()
        for i, ay in enumerate(aylar):
            dialog.end_month_combo.addItem(ay, i + 1)
        # Varsayılan olarak 9 ay sonrasını (Haziran) ayarla
        end_date_py = (start_date_py + timedelta(days=9*30)).replace(day=1)
        dialog.end_month_combo.setCurrentIndex(end_date_py.month - 1) # Örn: Haziran (Indeks 5)
        dialog.end_year_spin = QSpinBox()
        dialog.end_year_spin.setRange(2024, 2040)
        dialog.end_year_spin.setValue(start_date_py.year)
        end_layout.addWidget(dialog.end_month_combo)
        end_layout.addWidget(dialog.end_year_spin)
        layout.addRow("Bitiş Ayı (Hariç):", end_layout)
        # 3. Rotasyon Periyodu
        dialog.rotation_combo = NoScrollComboBox()
        dialog.rotation_combo.addItems(["Haftalık Rotasyon", "Aylık Rotasyon"])
        dialog.rotation_combo.setToolTip(
            "Haftalık: Öğretmenlerin nöbet yeri her hafta değişir.\n"
            "Aylık: Öğretmenlerin nöbet yeri, takvim ayına ve 'Çarşamba kuralına' göre değişir."
        )
        layout.addRow("Rotasyon Periyodu:", dialog.rotation_combo)
        # 4. Mevcutu Sil
        dialog.clear_checkbox = QCheckBox("Mevcut programı silip üzerine yaz")
        dialog.clear_checkbox.setStyleSheet("color: black; font-weight: bold;")
        if not self.duty_manager.weekly_daily_schedules:
            dialog.clear_checkbox.setVisible(False)
        layout.addRow(dialog.clear_checkbox)
        btn_box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        btn_box.accepted.connect(dialog.accept)
        btn_box.rejected.connect(dialog.reject)
        layout.addWidget(btn_box)
        # Stil bloğu
        try:
            bg_color = self.visual_settings.get('AppContainer', {}).get('MainWindow', {}).get('background-color', '#FFFFFF')
            dialog.setStyleSheet(f"QDialog {{ background-color: {bg_color}; }} QLabel {{ color: black; font-weight: bold; }}")
            # ComboBox'lara ve SpinBox'lara stil uygula
            apply_styles_from_config(dialog.start_month_combo, ['ProgramSayfasi', 'ComboBox'], self.visual_settings)
            apply_styles_from_config(dialog.start_year_spin, ['ProgramSayfasi', 'ComboBox'], self.visual_settings)
            apply_styles_from_config(dialog.end_month_combo, ['ProgramSayfasi', 'ComboBox'], self.visual_settings)
            apply_styles_from_config(dialog.end_year_spin, ['ProgramSayfasi', 'ComboBox'], self.visual_settings)
            apply_styles_from_config(dialog.rotation_combo, ['ProgramSayfasi', 'ComboBox'], self.visual_settings)
            ok_btn = btn_box.button(QDialogButtonBox.StandardButton.Ok)
            cancel_btn = btn_box.button(QDialogButtonBox.StandardButton.Cancel)
            apply_styles_from_config(ok_btn, {"base": "StandartButon.base", "renk_temasi": "Yesil"}, self.visual_settings)
            apply_styles_from_config(cancel_btn, {"base": "StandartButon.base", "renk_temasi": "Kirmizi"}, self.visual_settings)
        except Exception as e:
            print(f"Nöbet Oluşturma Diyalogu (v2) stillenirken hata: {e}")
        if dialog.exec() == QDialog.DialogCode.Accepted:
            start_year = dialog.start_year_spin.value()
            start_month = dialog.start_month_combo.currentData()
            end_year = dialog.end_year_spin.value()
            end_month = dialog.end_month_combo.currentData()
            rotation_period_str = dialog.rotation_combo.currentText()
            clear_existing = dialog.clear_checkbox.isChecked()
            try:
                # Başlangıç tarihini hesapla (Ayın 1'i, haftasonu ise sonraki Pazartesi)
                start_day_one = datetime(start_year, start_month, 1)
                start_weekday = start_day_one.weekday()
                if start_weekday == 5: # Cumartesi
                    start_datetime = start_day_one + timedelta(days=2) # Pazartesi
                elif start_weekday == 6: # Pazar
                    start_datetime = start_day_one + timedelta(days=1) # Pazartesi
                else:
                    start_datetime = start_day_one
                # Bitiş tarihini hesapla (Diğer ayın 1'i)
                end_datetime = datetime(end_year, end_month, 1)
                if end_datetime <= start_datetime:
                    self.show_themed_messagebox('warning', "Tarih Hatası", "Bitiş ayı, başlangıç ayından sonra olmalıdır.")
                    return
                if clear_existing:
                    print("Kullanıcı mevcut programı silmeyi seçti...")
                    self.duty_manager.weekly_daily_schedules = []
                    self.duty_first_start_date = start_datetime # İlk başlangıç tarihini ayarla
                    self.current_daily_duty_schedule = {}
                    self.current_duty_schedule_dates = (None, None)
                elif not self.duty_first_start_date: # Eğer mevcutu silmiyorsa ve ilk kez oluşturuyorsa
                    self.duty_first_start_date = start_datetime
                self.duty_manager.current_rotation_mode = rotation_period_str
                # Yeni generation fonksiyonunu çağır
                generated_schedules = self.duty_manager.generate_multi_week_schedule(
                    start_datetime, 
                    end_datetime,
                    rotation_period_str
                )
                num_weeks_generated = len(generated_schedules)
                self._populate_duty_period_selector() 
                last_index = self.duty_period_selector.count() - 1
                if last_index > 0:
                    self.duty_period_selector.setCurrentIndex(last_index)
                self._display_selected_duty_period()
                self._save_duty_assignments_state() 
                self.show_themed_messagebox('information', "Başarılı", f"{num_weeks_generated} haftalık nöbet programı oluşturuldu!")
                self.duty_export_button.setEnabled(True) 
            except ValueError as e:
                self.show_themed_messagebox('warning', "Program Oluşturma Hatası", str(e))
            except Exception as e:
                self.show_themed_messagebox('critical', "Kritik Hata", "Program oluşturulurken beklenmedik hata:", informative_text=str(e))
                import traceback
                traceback.print_exc()
    def _display_selected_duty_period(self):
        """Seçilen haftaya ait günlük programı ana tabloda gösterir (Yeni veri yapısına göre)."""
        selected_index = self.duty_period_selector.currentData()
        table = self.monthly_duty_table
        schedules = self.duty_manager.weekly_daily_schedules
        if selected_index == -1 or selected_index >= len(schedules):
            table.clear()
            table.setRowCount(0)
            table.setColumnCount(0)
            self.current_daily_duty_schedule = {} # Mevcut gösterilen programı temizle
            self.current_duty_schedule_dates = (None, None)
            print("Geçersiz hafta seçildi veya program yok, tablo temizlendi.")
            return
        schedule_data = schedules[selected_index]
        self.current_daily_duty_schedule = schedule_data # Gösterilen programı güncelle
        # Haftanın tarihlerini hesapla (populate'daki mantıkla aynı)
        first_start_date = None
        if self.current_duty_schedule_dates[0]: # Kayıtlı ilk tarih varsa onu al
            try: first_start_date = datetime.strptime(self.current_duty_schedule_dates[0], "%d/%m/%Y")
            except Exception as e: pass
        if not first_start_date: # Yoksa bugünün Pazartesisi
            today = date.today(); first_start_date = datetime.combine(today - timedelta(days=today.weekday()), datetime.min.time())
        start_dt = first_start_date + timedelta(weeks=selected_index)
        end_dt = start_dt + timedelta(days=4)
        self.current_duty_schedule_dates = (start_dt.strftime("%d/%m/%Y"), end_dt.strftime("%d/%m/%Y"))
        print(f"Hafta {selected_index + 1} ({self.current_duty_schedule_dates[0]} - {self.current_duty_schedule_dates[1]}) görüntüleniyor...")
        # --- Tabloyu doldurma kısmı _display_daily_duty_schedule ile aynı ---
        locations = sorted(self.duty_manager.locations, key=lambda loc: loc.order)
        days_tr = ["Pazartesi", "Salı", "Çarşamba", "Perşembe", "Cuma"]
        num_rows = len(locations)
        num_cols = len(days_tr)
        table.setRowCount(num_rows)
        table.setColumnCount(num_cols)
        table.setHorizontalHeaderLabels(days_tr)
        vertical_headers = [loc.name for loc in locations]
        table.setVerticalHeaderLabels(vertical_headers)
        for r, location in enumerate(locations):
            for c in range(num_cols):
                item = QTableWidgetItem("-")
                item.setTextAlignment(Qt.AlignmentFlag.AlignCenter | Qt.AlignmentFlag.AlignVCenter)
                teachers_list = schedule_data.get(c, {}).get(location.name, [])
                if teachers_list: item.setText("\n".join(teachers_list))
                table.setItem(r, c, item)
        table.resizeColumnsToContents()
        table.resizeRowsToContents()
        table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        table.verticalHeader().setSectionResizeMode(QHeaderView.ResizeMode.ResizeToContents)
        table.verticalHeader().setDefaultSectionSize(table.verticalHeader().minimumSectionSize() + 10)
        apply_styles_from_config(self.monthly_duty_table, ['ProgramSayfasi', 'ScheduleTable'], self.visual_settings)
        print("Günlük nöbet tablosu güncellendi.")
    def _display_daily_duty_schedule(self):
        """ self.current_daily_duty_schedule verisini ana tabloda gösterir. """
        table = self.monthly_duty_table
        schedule_data = self.current_daily_duty_schedule
        start_date_str, end_date_str = self.current_duty_schedule_dates
        if not schedule_data or not start_date_str:
            table.clear()
            table.setRowCount(0)
            table.setColumnCount(0)
            table.setHorizontalHeaderLabels([])
            table.setVerticalHeaderLabels([])
            print("Görüntülenecek günlük nöbet programı verisi yok.")
            return
        print(f"Günlük nöbet programı ({start_date_str} - {end_date_str}) tabloya yükleniyor...")
        # Tabloyu Ayarla
        locations = sorted(self.duty_manager.locations, key=lambda loc: loc.order)
        days_tr = ["Pazartesi", "Salı", "Çarşamba", "Perşembe", "Cuma"]
        num_rows = len(locations)
        num_cols = len(days_tr)
        table.setRowCount(num_rows)
        table.setColumnCount(num_cols)
        table.setHorizontalHeaderLabels(days_tr)
        # Dikey Başlıklar (Nöbet Yerleri)
        vertical_headers = [loc.name for loc in locations]
        table.setVerticalHeaderLabels(vertical_headers)
        # Hücreleri Doldur
        for r, location in enumerate(locations): # Satırlar = Lokasyonlar
            for c in range(num_cols): # Sütunlar = Günler (0=Pzt, 1=Salı...)
                item = QTableWidgetItem("-") # Varsayılan olarak tire koy
                item.setTextAlignment(Qt.AlignmentFlag.AlignCenter | Qt.AlignmentFlag.AlignVCenter) # Dikeyde de ortala
                # Veri yapısından doğru gün ve lokasyona ait öğretmenleri al
                # schedule_data yapısı: {gün_indeksi: {lokasyon_adı: [öğretmen_adları]}}
                teachers_list = schedule_data.get(c, {}).get(location.name, [])
                if teachers_list:
                    teachers_text = "\n".join(teachers_list) # Alt alta yazdır
                    item.setText(teachers_text)
                table.setItem(r, c, item)
        # Stil ve Boyutlandırma
        table.resizeColumnsToContents()
        table.resizeRowsToContents()
        table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        # Dikey başlıkları içeriğe sığdır, biraz da boşluk ekle
        table.verticalHeader().setSectionResizeMode(QHeaderView.ResizeMode.ResizeToContents)
        table.verticalHeader().setDefaultSectionSize(table.verticalHeader().minimumSectionSize() + 10) # Ekstra boşluk
        # Tabloya tekrar stil uygula
        apply_styles_from_config(self.monthly_duty_table, ['ProgramSayfasi', 'ScheduleTable'], self.visual_settings)
        print("Günlük nöbet tablosu güncellendi.")
    def _save_duty_assignments_state(self):
        """ KULLANICIYA ÖZEL haftalık günlük nöbet programlarını... JSON'a kaydeder. """
        if not self.duty_assign_path:
            print("HATA: Nöbet atamaları kaydedilemedi. duty_assign_path ayarlanmamış.")
            return
        # filepath'i resource_path'ten değil, self.duty_assign_path'ten al
        filepath = self.duty_assign_path
        # ... (Fonksiyonun geri kalanı aynı) ...
        current_admin_assignments = {day: combo.currentData() for day, combo in self.admin_selectors.items()}
        first_start_date = None
        if self.duty_manager.weekly_daily_schedules:
            if self.current_duty_schedule_dates[0]:
                try:
                    current_index = self.duty_period_selector.currentData()
                    if current_index >= 0:
                        current_start = datetime.strptime(self.current_duty_schedule_dates[0], "%d/%m/%Y") # <<< DEĞİŞİKLİK
                        first_start_date_dt = current_start - timedelta(weeks=current_index)
                        first_start_date = first_start_date_dt.strftime("%Y-%m-%d")
                except Exception as e:
                    print(f"İlk başlangıç tarihi kaydedilirken hata: {e}")
        data_to_save = {
            "schedules_list": self.duty_manager.weekly_daily_schedules,
            "first_start_date": first_start_date,
            "admins": current_admin_assignments,
            "rotation_mode": self.duty_manager.current_rotation_mode,
            "excluded_teachers": self.duty_manager.get_excluded_teacher_ids()
        }
        try:
            with open(filepath, 'w', encoding='utf-8') as f:
                json.dump(data_to_save, f, ensure_ascii=False, indent=2)
            print(f"Haftalık günlük nöbet atamaları şuraya kaydedildi: '{filepath}'")
        except Exception as e:
            print(f"Haftalık günlük nöbet atamaları kaydedilirken HATA: {e}")
    def _load_duty_assignments_state(self):
        """ KULLANICIYA ÖZEL kayıtlı haftalık günlük nöbet programlarını... JSON'dan yükler. """
        if not self.duty_assign_path:
            print("HATA: Nöbet atamaları yüklenemedi. duty_assign_path ayarlanmamış.")
            return
        # filepath'i resource_path'ten değil, self.duty_assign_path'ten al
        filepath = self.duty_assign_path
        # ... (Fonksiyonun geri kalanı aynı) ...
        self.duty_first_start_date = None
        self.current_duty_schedule_dates = (None, None)
        try:
            if not os.path.exists(filepath):
                print(f"'{filepath}' bulunamadı. Boş nöbet programı ile başlanıyor.")
                return
            with open(filepath, 'r', encoding='utf-8') as f:
                loaded_data = json.load(f)
            # ... (fonksiyonun geri kalanı aynı) ...
            schedules_list_raw = loaded_data.get("schedules_list", [])
            self.duty_manager.weekly_daily_schedules = []
            for week_data_raw in schedules_list_raw:
                week_data_clean = {int(k): v for k, v in week_data_raw.items()}
                self.duty_manager.weekly_daily_schedules.append(week_data_clean)
            first_start_date_str = loaded_data.get("first_start_date")
            if first_start_date_str:
                try:
                    self.duty_first_start_date = datetime.strptime(first_start_date_str, "%Y-%m-%d")
                    start_dt = self.duty_first_start_date
                    end_dt = start_dt + timedelta(days=4)
                    self.current_duty_schedule_dates = (start_dt.strftime("%d/%m/%Y"), end_dt.strftime("%d/%m/%Y")) # <<< DEĞİŞİKLİK
                except Exception as e:
                    print(f"Yüklenen başlangıç tarihi geçersiz: {first_start_date_str}, Hata: {e}")
            admin_assignments_raw = loaded_data.get("admins", {})
            self.duty_admin_assignments = {int(k): v for k, v in admin_assignments_raw.items()}
            # Kayıtlı rotasyon modunu yükle, yoksa varsayılanı kullan
            self.duty_manager.current_rotation_mode = loaded_data.get("rotation_mode", "Haftalık Rotasyon")
            excluded_ids = loaded_data.get("excluded_teachers", [])
            self.duty_manager.set_excluded_teachers(excluded_ids)
            print(f"Haftalık günlük nöbet atamaları yüklendi: '{filepath}'")
            self.duty_export_button.setEnabled(bool(self.duty_manager.weekly_daily_schedules))
        except json.JSONDecodeError:
            print(f"HATA: '{filepath}' dosyası bozuk.")
            self.duty_manager.weekly_daily_schedules = [] 
        except Exception as e:
            print(f"Haftalık günlük nöbet atamaları yüklenirken HATA: {e}")
            self.duty_manager.weekly_daily_schedules = []
    def _load_solution_data(self):
        """ KULLANICIYA ÖZEL çözüm dosyasını (solution.json) yükler. """
        if not self.solution_path:
            print("HATA: Çözüm yüklenemedi. solution_path ayarlanmamış.")
            return
        try:
            with open(self.solution_path, 'r', encoding='utf-8') as f:
                solution_data = json.load(f)
                self.solution_by_class = solution_data.get('by_class', {})
                self.solution_by_teacher = solution_data.get('by_teacher', {})
                self._populate_scheduler_logic_from_solution()
                print(f"Kaydedilmiş çözüm yüklendi: {self.solution_path}")
        except (FileNotFoundError, json.JSONDecodeError):
            print(f"'{self.solution_path}' bulunamadı veya bozuk. Program boş başlıyor.")
            self.solution_by_class = {}
            self.solution_by_teacher = {}
        except Exception as e:
            print(f"Çözüm dosyası yüklenirken bir hata oluştu: {e}")
            self.solution_by_class = {}
            self.solution_by_teacher = {}
    def _update_admin_selectors_from_loaded_data(self):
        """ Yüklenen idareci atama verisine göre ComboBox'ların seçimini ayarlar. """
        self._populate_admin_selectors() # Önce listeyi doldur
        for day_index, admin_id in self.duty_admin_assignments.items():
            if day_index in self.admin_selectors:
                combo = self.admin_selectors[day_index]
                index = combo.findData(admin_id)
                if index != -1:
                    combo.setCurrentIndex(index)
                else:
                    combo.setCurrentIndex(0) # Bulamazsa "[Seçiniz]"
    def _sync_teachers_and_inform(self):
        """Öğretmenleri senkronize eder ve kullanıcıyı bilgilendirir."""
        self._sync_teachers_to_duty_manager() # Arka plandaki senkronizasyonu yap
        self.show_themed_messagebox(
            'information',
            "Senkronizasyon Başarılı",
            f"{len(self.duty_manager.teachers)} öğretmen nöbet programına başarıyla aktarıldı."
        ) # <<< YENİ
    def _display_duty_schedules(self):
        """DutyScheduleManager'daki mevcut nöbet programlarını arayüzdeki sekmelerde gösterir."""
        self.duty_weekly_tabs.clear() # Önceki sekmeleri temizle
        if not self.duty_manager.schedules:
            # Program yoksa bilgilendirme mesajı göster
            no_schedule_label = QLabel("Henüz bir nöbet programı oluşturulmadı.\nLütfen 'Program Oluştur / Güncelle' butonunu kullanın.")
            no_schedule_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
            self.duty_weekly_tabs.addTab(no_schedule_label, "Bilgi")
            self.duty_export_button.setEnabled(False) # Program yoksa export pasif olsun
            return
        # Kayıtlı program varsa export aktif olsun
        self.duty_export_button.setEnabled(True)
        # Her hafta/periyot için bir sekme oluştur
        for schedule in self.duty_manager.schedules:
            tab_widget = QWidget()
            tab_layout = QVBoxLayout(tab_widget)
            # Başlık (Periyot ve Tarihler)
            header_label = QLabel(
                f"<b>Periyot {schedule.week_number}</b> ({schedule.start_date} - {schedule.end_date})"
            )
            header_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
            tab_layout.addWidget(header_label)
            # Atama Tablosu
            table = QTableWidget()
            table.setColumnCount(2) # Yer Adı ve Öğretmenler
            table.setHorizontalHeaderLabels(["Nöbet Yeri", "Görevli Öğretmenler"])
            table.setRowCount(len(schedule.assignments))
            table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers) # Düzenlemeyi kapat
            # Atamaları lokasyon sırasına göre sırala (manager'daki order'a göre)
            location_order_map = {loc.id: loc.order for loc in self.duty_manager.locations}
            sorted_assignments = sorted(schedule.assignments, key=lambda x: location_order_map.get(x.location_id, float('inf')))
            for row, assignment in enumerate(sorted_assignments):
                # Nöbet yeri
                loc_item = QTableWidgetItem(assignment.location_name)
                table.setItem(row, 0, loc_item)
                # Öğretmenler (Virgülle ayrılmış)
                teachers_text = ", ".join(assignment.teacher_names) if assignment.teacher_names else "-"
                teachers_item = QTableWidgetItem(teachers_text)
                table.setItem(row, 1, teachers_item)
            table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents) # Yeri içeriğe sığdır
            table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch) # Öğretmenleri genişlet
            table.verticalHeader().setVisible(False) # Dikey başlığı gizle
            tab_layout.addWidget(table)
            # Sekmeyi ana tab widget'a ekle
            tab_title = f"{self.duty_manager.rotation_period.value} {schedule.week_number}"
            self.duty_weekly_tabs.addTab(tab_widget, tab_title)
    def _load_duty_data(self):
        """Uygulama başlarken KULLANICIYA ÖZEL nöbet verilerini JSON dosyasından yükler."""
        if not self.duty_settings_path:
            print("HATA: Nöbet verisi yüklenemedi. duty_settings_path ayarlanmamış.")
            return
        try:
            # self.duty_data_file yerine self.duty_settings_path kullan
            self.duty_manager.load_from_json(self.duty_settings_path)
            print(f"'{self.duty_settings_path}' başarıyla yüklendi.")
        except FileNotFoundError:
            print(f"'{self.duty_settings_path}' bulunamadı. Boş nöbet programı ile başlanıyor.")
        except Exception as e:
            print(f"'{self.duty_settings_path}' yüklenirken hata oluştu: {e}")
            self.show_themed_messagebox(
                'warning',
                "Nöbet Yükleme Hatası",
                "Nöbet programı verileri yüklenirken bir sorun oluştu:",
                informative_text=str(e)
            )
    def _save_duty_data(self):
        """Mevcut KULLANICIYA ÖZEL nöbet verilerini JSON dosyasına kaydeder."""
        if not self.duty_settings_path:
            print("HATA: Nöbet verisi kaydedilemedi. duty_settings_path ayarlanmamış.")
            return
        try:
            # self.duty_data_file yerine self.duty_settings_path kullan
            self.duty_manager.save_to_json(self.duty_settings_path)
            print(f"Nöbet verileri '{self.duty_settings_path}' dosyasına kaydedildi.")
        except Exception as e:
            self.show_themed_messagebox(
                'critical',
                "Nöbet Kaydetme Hatası",
                "Nöbet programı verileri kaydedilirken bir sorun oluştu:",
                informative_text=str(e)
            )
    # --- Nöbet Öğretmen Senkronizasyonu ---
    def _sync_teachers_to_duty_manager(self):
        """
        Ana öğretmen listesini nöbet yöneticisine senkronize eder VE
        artık var olmayan hariç tutulmuş öğretmenleri temizler.
        """
        duty_teachers = []
        current_teacher_ids = set() # Var olan öğretmen ID'lerini tut
        for ogretmen in self.teachers_temp:
            # if ogretmen.ogretmen_id > 0:  # <<< SİLİNDİ (Artık ID'si negatif olanlar da senkronize edilecek)
            # Nöbet modülü, DutyTeacher nesnesine ihtiyaç duyar
            duty_teachers.append(DutyTeacher(id=ogretmen.ogretmen_id, name=ogretmen.ad_soyad))
            current_teacher_ids.add(ogretmen.ogretmen_id)
        self.duty_manager.set_teachers(duty_teachers)
        print(f"{len(duty_teachers)} öğretmen nöbet yöneticisine senkronize edildi.")
        # *** YENİ: Geçersiz hariç tutulanları temizle ***
        original_excluded_count = len(self.duty_manager.excluded_teacher_ids)
        # Sadece mevcut öğretmen listesinde (current_teacher_ids) bulunan ID'leri koru
        self.duty_manager.excluded_teacher_ids.intersection_update(current_teacher_ids)
        removed_count = original_excluded_count - len(self.duty_manager.excluded_teacher_ids)
        if removed_count > 0:
            print(f"{removed_count} öğretmen ana listeden silindiği için hariç tutulanlar listesinden de çıkarıldı.")
            self._save_duty_assignments_state() # Değişikliği kaydet
        # *** TEMİZLEME SONU ***
    def paintEvent(self, event):
        painter = QPainter(self)
        if hasattr(self, 'background_pixmap') and not self.background_pixmap.isNull():
            # self.rect() pencerenin kenarlıkları hariç tüm alanını kapsar
            painter.drawPixmap(self.rect(), self.background_pixmap)
        super().paintEvent(event)
    def create_main_app_page(self):
        main_app_widget = QWidget()
        apply_styles_from_config(main_app_widget, ['AppContainer', 'MainWindow'], self.visual_settings)
        main_app_layout = QVBoxLayout(main_app_widget)
        top_bar_layout = QHBoxLayout()
        back_to_menu_button = QPushButton(qta.icon('fa5s.home'), " Ana Menü")
        back_to_menu_button.setToolTip("Ana menüye geri dönmek için tıklayın")
        apply_styles_from_config(back_to_menu_button, ['AppContainer', 'BackButton'], self.visual_settings)
        back_to_menu_button.clicked.connect(lambda: self.stack.setCurrentWidget(self.main_menu_page))
        top_bar_layout.addWidget(back_to_menu_button)
        top_bar_layout.addStretch()
        main_app_layout.addLayout(top_bar_layout)
        self.content_stack = QStackedWidget()
        self.data_tabs = QTabWidget() # Veri Yönetimi
        self.assignment_tabs = QTabWidget() # Atamalar
        self.scheduler_run_tab = self.create_scheduler_run_tab() # Çizelge Oluştur (tek widget)
        self.schedule_view_tabs = QTabWidget() # Program Görüntüleme
        # NÖBET SEKME YAPISINI GÜNCELLE (Alt sekmeli yapı)
        self.duty_schedule_tab = self._create_duty_schedule_tab() 
        apply_styles_from_config(self.data_tabs, ['AppContainer', 'TabWidget'], self.visual_settings)
        apply_styles_from_config(self.assignment_tabs, ['AppContainer', 'TabWidget'], self.visual_settings)
        apply_styles_from_config(self.schedule_view_tabs, ['AppContainer', 'TabWidget'], self.visual_settings)
        self.data_tabs.addTab(self.create_crud_tab("Öğretmenler", "teacher"), "Öğretmenler")
        self.data_tabs.addTab(self.create_crud_tab("Dersler", "course"), "Dersler")
        self.data_tabs.addTab(self.create_crud_tab("Sınıflar", "class"), "Sınıflar")
        self.classrooms_tab_widget = self.create_crud_tab("Derslikler", "classroom")
        self.data_tabs.addTab(self.classrooms_tab_widget, "Derslikler")
        self.data_tabs.addTab(self.create_crud_tab("İdareciler", "admin"), "İdare")
        # --- DÜZELTİLMİŞ SIRALAMA ---
        # 1. Önce "Kullanıcılar" sekmesini oluştur ve değişkene ata
        self.user_management_tab_widget = self.create_user_management_tab() 
        self.data_tabs.addTab(self.user_management_tab_widget, "Kullanıcılar")
        # 2. "Ayarlar" sekmesini ekle
        self.data_tabs.addTab(self.create_settings_tab(), "Ayarlar")
        # 3. "Okul Bilgileri" sekmesini ekle
        self.data_tabs.addTab(self.create_school_info_tab(), "Okul Bilgileri")
        self.data_tabs.setTabVisible(self.data_tabs.indexOf(self.classrooms_tab_widget), False)
        # 4. Şimdi 'user_management_tab_widget' değişkeni tanımlı olduğu için gizleyebiliriz
        self.data_tabs.setTabVisible(self.data_tabs.indexOf(self.user_management_tab_widget), False)
        self.assignment_tabs.addTab(self.create_course_assignment_tab(), "Sınıfa Ders Atama")
        self.assignment_tabs.addTab(self.create_teacher_assignment_tab(), "Derse Öğretmen Atama")
        self.teacher_lesson_list_tab = self.create_teacher_lesson_list_tab()
        self.assignment_tabs.addTab(self.teacher_lesson_list_tab, "Öğretmen Ders Listesi")
        # Sınıf Programları sekmesini oluştur ve bir kaydırma alanına ekle
        class_schedule_tab = self.create_class_schedule_tab()
        class_scroll_area = QScrollArea()
        class_scroll_area.setWidgetResizable(True)
        class_scroll_area.setWidget(class_schedule_tab)
        # Kısıtlamalar sekmelerini PROGRAMLAR içine ekle (İLK İKİ SEKME)
        self.schedule_view_tabs.addTab(self.create_teacher_constraints_subtab(), "Öğretmen Kısıtlamaları")
        self.schedule_view_tabs.addTab(self.create_class_constraints_subtab(), "Sınıf Kısıtlamaları")
        self.schedule_view_tabs.addTab(self.scheduler_run_tab, "Çizelge Oluştur")
        self.schedule_view_tabs.addTab(class_scroll_area, "Sınıf Programları")
        # Öğretmen Programları sekmesini oluştur ve bir kaydırma alanına ekle
        teacher_schedule_tab = self.create_teacher_schedule_tab()
        teacher_scroll_area = QScrollArea()
        teacher_scroll_area.setWidgetResizable(True)
        teacher_scroll_area.setWidget(teacher_schedule_tab)
        self.schedule_view_tabs.addTab(teacher_scroll_area, "Öğretmen Programları")
        self.content_stack.addWidget(self.data_tabs)
        self.content_stack.addWidget(self.assignment_tabs)
        self.content_stack.addWidget(self.schedule_view_tabs)
        self.content_stack.addWidget(self.duty_schedule_tab) # NÖBET SEKMESİ
        self.content_stack.addWidget(self.create_exam_planner_tab()) # SINAV SEKME ARAYÜZÜ
        self.sgk_stajyer_tab = self._create_sgk_stajyer_tab()
        self.content_stack.addWidget(self.sgk_stajyer_tab) #SGK Stajyer Sekmesi
        self.sgk_stajyer_tab.setVisible(False)  # Başlangıçta gizle
        main_app_layout.addWidget(self.content_stack)
        # Bu fonksiyonlar artık __init__ sonunda çağrılacak
        # self._load_duty_assignments_state()
        # self._populate_duty_period_selector()
        # self._update_admin_selectors_from_loaded_data() 
        # self._display_selected_duty_period()
        return main_app_widget
    def setup_main_menu_layout(self):
        """ __init__'te oluşturulan main_menu_page widget'ının layout'unu ayarlar. """
        main_layout = QVBoxLayout(self.main_menu_page) # self.main_menu_page'in layout'u
        main_layout.setContentsMargins(50, 20, 50, 20)
        # 1. Üst Boşluk
        main_layout.addStretch(2)
        # YENİ: DEŞTO SOFT LOGOSU
        try:
            self.login_logo_label = QLabel(self.main_menu_page)
            logo_pixmap = QPixmap(resource_path("images/desto_logo.png"))
            if not logo_pixmap.isNull():
                # Logo boyutu: 180x72
                scaled_pixmap = logo_pixmap.scaled(300, 120, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation)
                self.login_logo_label.setPixmap(scaled_pixmap)
                self.login_logo_label.setGeometry(30, 30, scaled_pixmap.width(), scaled_pixmap.height())  # Sol üst köşe
            else:
                print("UYARI: Logo dosyası yüklenemedi: images/desto_logo.png")
        except Exception as e:
            print(f"Logo yükleme hatası: {e}")
        # 2. "DESTOSOFT" Başlığı
        self.destosoft_title_label = QLabel("DEŞTO SOFT", self.main_menu_page) # Parent belirt
        # ... (Başlık stili kodları aynı) ...
        self.destosoft_title_label.setStyleSheet("""
            /* Gradyan Rengi Tanımla */
                color: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                                     stop:0 #c4c4c4, stop:0.5 #3f3f3f, stop:1 #191919);
                /* Diğer stiller aynı */
                font-family: 'Imbue', 'Segoe UI', Arial, sans-serif;
                font-size: 50pt;
                font-weight: bold;
                qproperty-alignment: 'AlignCenter';
                /* İsteğe bağlı: Hafif bir metin dış çizgisi ekleyebiliriz */
                /* text-outline: 1px 1px #333; */ /* Bu QSS'de doğrudan desteklenmeyebilir */
            """)
        shadow_effect = QGraphicsDropShadowEffect()
        shadow_effect.setBlurRadius(2); shadow_effect.setColor(QColor(0, 0, 0, 230)); shadow_effect.setOffset(2, 2)
        self.destosoft_title_label.setGraphicsEffect(shadow_effect)
        main_layout.addWidget(self.destosoft_title_label)
        self.destosoft_title_label.setGraphicsEffect(shadow_effect)
        # 3. Giriş Paneli (DÜZELTİLMİŞ KISIM)
        self.login_panel = QGroupBox("Kullanıcı Girişi", self.main_menu_page) # Parent belirt
        # --- YENİ: GroupBox stili JSON'dan uygulanıyor ---
        apply_styles_from_config(self.login_panel, ['LoginPanel', 'GroupBox'], self.visual_settings)
        self.login_panel.setMaximumWidth(400)
        login_layout = QFormLayout(self.login_panel)
        self.login_username_input = QLineEdit()
        self.login_username_input.setPlaceholderText("Kullanıcı Adı")
        # --- YENİ: Input stili JSON'dan uygulanıyor ---
        apply_styles_from_config(self.login_username_input, ['LoginPanel', 'InputFields'], self.visual_settings)
        self.login_password_input = QLineEdit()
        self.login_password_input.setPlaceholderText("Şifre")
        self.login_password_input.setEchoMode(QLineEdit.EchoMode.Password)
        self.login_password_input.returnPressed.connect(self._attempt_login)
        # --- YENİ: Input stili JSON'dan uygulanıyor ---
        apply_styles_from_config(self.login_password_input, ['LoginPanel', 'InputFields'], self.visual_settings)
        # QFormLayout, etiketleri (QLabel) GroupBox'ın stilinden (sub-controls > QLabel) alacaktır.
        login_layout.addRow("Kullanıcı Adı:", self.login_username_input)
        login_layout.addRow("Şifre:", self.login_password_input)
        self.login_error_label = QLabel("")
        # --- YENİ: Hata etiketi stili JSON'dan uygulanıyor ---
        apply_styles_from_config(self.login_error_label, ['LoginPanel', 'ErrorLabel'], self.visual_settings)
        self.login_error_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.login_error_label.hide()
        login_layout.addRow(self.login_error_label)
        login_button = QPushButton("Giriş Yap")
        # Bu satır zaten doğruydu, JSON'dan stil alıyordu
        apply_styles_from_config(login_button, {"base": "StandartButon.base", "renk_temasi": "Yesil", "font-size": 12}, self.visual_settings)
        login_button.clicked.connect(self._attempt_login)
        login_layout.addWidget(login_button)
        main_layout.addWidget(self.login_panel, 0, Qt.AlignmentFlag.AlignCenter)
        # --- DÜZELTİLMİŞ KISIM SONU ---
        # 4. İKON KAPSAYICISI (Zaten __init__'te oluşturuldu, sadece layout'a ekle)
        self.icon_container_widget.setFixedSize(1200, 600) #  İkon ekranının Boyutu ayarla
        main_layout.addWidget(self.icon_container_widget, 0, Qt.AlignmentFlag.AlignCenter)
        self.icon_container_widget.setVisible(False) # Başlangıçta gizle
        # 5. Alt Boşluk
        main_layout.addStretch(3)   
    # main.py -> MainWindow sınıfı içinde
    def _setup_main_menu_icons(self):
        """ Ana menü ikonlarını (ClickableIcon) perspektif bir şekilde yerleştirir. """  
        base_x = self.icon_container_widget.width() / 2
        base_y = self.icon_container_widget.height() / 2
        base_x = self.icon_container_widget.width() / 2
        base_y = self.icon_container_widget.height() / 2
        menu_items_data = [
            ("VERİ YÖNETİMİ", "icons/database.png", 0),
            ("ATAMALAR", "icons/link.png", 1),
            ("PROGRAMLAR", "icons/schedule.png", 2),  # İndeks 3'ten 2'ye düştü
            ("NÖBET PROGRAMI", "icons/calendar-check.png", 3),  # İndeks 4'ten 3'e düştü
            ("SINAV PLANLAMA", "icons/butterfly.png", 4),  # İndeks 5'ten 4'e düştü
            ("SGK İŞLEMLERİ", "icons/sgk.png", 5),  # İndeks 6'dan 5'e düştü
            ("YEDEKLE", "icons/archive.png", -1)
        ]
        self.main_menu_icon_labels = []
        icon_positions = [
            (base_x - 450, base_y - 110, 120, 120, 1), # 0: VERİ YÖNETİMİ
            (base_x - 300, base_y - 110, 120, 120, 1), # 1: ATAMALAR
            (base_x - 150, base_y - 110, 120, 120, 1), # 2: PROGRAMLAR (Kısıtlamalar içinde)
            (base_x + 150, base_y + 65, 120, 120, 1),  # 3: NÖBET PROGRAMI
            (base_x + 300, base_y + 65, 120, 120, 1),  # 4: SINAV PLANLAMA
            (base_x + 450, base_y + 65, 120, 120, 1),  # 5: SGK İŞLEMLERİ
            (base_x + 480, base_y + 210, 60, 60, 1)    # -1: YEDEKLE
        ]
        for i, (text, icon_path, index) in enumerate(menu_items_data):
            pixmap = QPixmap(resource_path(icon_path))
            x, y, base_width, base_height, size_factor = icon_positions[i]
            # Pixmap'i ölçeklendir
            scaled_pixmap = pixmap.scaled(int(base_width * size_factor), int(base_height * size_factor),
                                        Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation)
            # --- DEĞİŞİKLİK BURADA ---
            # QLabel yerine ClickableIcon oluştur
            label = ClickableIcon(self.icon_container_widget, self, index, scaled_pixmap)
            label.setObjectName(f"main_menu_icon_{index}")
            # Orijinal geometriyi hesapla ve ayarla
            orig_width = scaled_pixmap.width()
            orig_height = scaled_pixmap.height()
            orig_x = int(x - orig_width / 2)
            orig_y = int(y - orig_height / 2)
            original_rect = QRect(orig_x, orig_y, orig_width, orig_height)
            label.setOriginalGeometry(original_rect) # Yeni metotla konum/boyut ayarla
            # label.move(...) ve label.setFixedSize(...) satırları kaldırıldı,
            # setOriginalGeometry içinde yapılıyor.
            # --- DEĞİŞİKLİK SONU ---
            # Metin etiketi (ikonun altına) - Bu kısım aynı
            text_label = QLabel(text, self.icon_container_widget)
            apply_styles_from_config(text_label, ['MainMenu', 'Label'], self.visual_settings) # Önceki adımda yorumlamıştık, öyle kalsın
            text_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
            text_label.setFixedSize(base_width + 40, 20)
            text_label.move(int(x - (base_width + 40) / 2), int(y + scaled_pixmap.height() / 2 + 5))
            # --- DEĞİŞİKLİK BURADA ---
            # EventFilter satırları kaldırıldı, artık gerek yok.
            # event_filter = MainMenuIconEventFilter(self, index)
            # label.installEventFilter(event_filter)
            # --- DEĞİŞİKLİK SONU ---
            self.main_menu_icon_labels.append((label, text_label, index))
    def create_user_management_tab(self):
        """ 'Veri Yönetimi' altında Kullanıcı Yönetimi sekmesini oluşturur. """
        tab = QWidget()
        layout = QVBoxLayout(tab)
        header_label = QLabel("Kayıtlı Kullanıcılar")
        # Veri Yönetimi'ndeki başlık stilini kullanalım
        apply_styles_from_config(header_label, ['VeriYonetimi', 'HeaderLabel'], self.visual_settings)
        layout.addWidget(header_label)
        # Butonlar
        buttons_layout = QHBoxLayout()
        add_user_btn = QPushButton(" Yeni Kullanıcı Ekle")
        change_pass_btn = QPushButton(" Şifre Değiştir")
        delete_user_btn = QPushButton(" Kullanıcıyı Sil")
        apply_styles_from_config(add_user_btn, ['VeriYonetimi', 'Buttons', 'AddButton'], self.visual_settings)
        apply_styles_from_config(change_pass_btn, ['VeriYonetimi', 'Buttons', 'EditButton'], self.visual_settings) # Edit stili
        apply_styles_from_config(delete_user_btn, ['VeriYonetimi', 'Buttons', 'DeleteButton'], self.visual_settings)
        add_user_btn.clicked.connect(self._add_user)
        change_pass_btn.clicked.connect(self._change_password)
        delete_user_btn.clicked.connect(self._delete_user)
        buttons_layout.addWidget(add_user_btn)
        buttons_layout.addWidget(change_pass_btn)
        buttons_layout.addWidget(delete_user_btn)
        buttons_layout.addStretch()
        layout.addLayout(buttons_layout)
        # Kullanıcı Listesi
        self.user_list_widget = QListWidget()
        apply_styles_from_config(self.user_list_widget, ['VeriYonetimi', 'ListWidget'], self.visual_settings)
        # Kullanıcı listesini dolduracak fonksiyonu çağıracağız (update_all_lists_and_selectors içinde)
        layout.addWidget(self.user_list_widget)
        return tab
    def create_settings_tab(self):
        """ 'Veri Yönetimi' altında Genel Ayarlar sekmesini oluşturur. """
        tab = QWidget()
        tab.setStyleSheet("QLabel { color: black; font-weight: bold; }")
        main_layout = QHBoxLayout(tab)
        # --- SOL TARAF: Genel Ayarlar ---
        left_layout = QVBoxLayout()
        form_layout = QFormLayout()
        header_label = QLabel("Genel Zamanlama Ayarları")
        apply_styles_from_config(header_label, ['VeriYonetimi', 'HeaderLabel'], self.visual_settings)
        left_layout.addWidget(header_label)
        # Gün Sayısı
        self.settings_num_days_spin = QSpinBox()
        self.settings_num_days_spin.setRange(1, 7)
        self.settings_num_days_spin.setValue(self.num_schedule_days)
        form_layout.addRow("Haftalık Gün Sayısı:", self.settings_num_days_spin)
        # Saat Sayısı
        self.settings_num_periods_spin = QSpinBox()
        self.settings_num_periods_spin.setRange(5, 16)
        self.settings_num_periods_spin.setValue(self.num_schedule_periods)
        form_layout.addRow("Günlük Ders Saati Sayısı:", self.settings_num_periods_spin)
        # --- SİLİNEN KISIM: Kültür Dersi Limiti Checkbox'ı BURADAN KALDIRILDI ---
        left_layout.addLayout(form_layout)
        # Uyarı Etiketi
        warning_label = QLabel(
            "UYARI: Gün veya saat sayısını değiştirmek, mevcut ders programını\n"
            "(solution.json) uyumsuz hale getirebilir ve yeniden oluşturulmasını gerektirebilir.\n"
            "Değişikliklerin tamamen uygulanması için uygulamayı yeniden başlatmanız önerilir."
        )
        warning_label.setStyleSheet("color: red; font-style: italic;")
        left_layout.addWidget(warning_label)
        left_layout.addStretch()
        # Kaydet Butonu
        save_settings_btn = QPushButton(" Ayarları Kaydet")
        apply_styles_from_config(save_settings_btn, ['VeriYonetimi', 'Buttons', 'SaveButton'], self.visual_settings)
        save_settings_btn.clicked.connect(self._save_schedule_settings)
        left_layout.addWidget(save_settings_btn, alignment=Qt.AlignmentFlag.AlignRight)
        main_layout.addLayout(left_layout, 1)
        # --- SAĞ TARAF: Ders Saatleri ---
        right_layout = QVBoxLayout()
        times_header_label = QLabel("Ders Giriş-Çıkış Saatleri")
        apply_styles_from_config(times_header_label, ['VeriYonetimi', 'HeaderLabel'], self.visual_settings)
        right_layout.addWidget(times_header_label)
        self.settings_period_times_table = QTableWidget()
        self.settings_period_times_table.setColumnCount(2)
        self.settings_period_times_table.setHorizontalHeaderLabels(["Başlangıç (HH:SS)", "Bitiş (HH:SS)"])
        apply_styles_from_config(self.settings_period_times_table, ['VeriYonetimi', 'ListWidget'], self.visual_settings)
        self.settings_period_times_table.horizontalHeader().setStyleSheet(
            "QHeaderView::section { background-color: #34495E; color: white; font-weight: bold; padding: 4px; border: 1px solid #CCCCCC; }"
        )
        self.settings_period_times_table.verticalHeader().setStyleSheet(
            "QHeaderView::section { background-color: #34495E; color: white; font-weight: bold; padding: 4px; border: 1px solid #CCCCCC; }"
        )
        right_layout.addWidget(self.settings_period_times_table)
        main_layout.addLayout(right_layout, 2)
        license_group = self.create_license_info_section()
        left_layout.insertWidget(left_layout.count() - 2, license_group)
        return tab
    def create_license_info_section(self):
        """Ayarlar sekmesinde lisans bilgilerini gösterir."""
        group = QGroupBox("📜 Lisans Bilgileri")
        layout = QVBoxLayout()
        try:
            # Donanım ID'yi göster
            hardware_id = get_secure_hardware_hash()[:16]  # İlk 16 karakter
            # Bitiş tarihini oku
            expiry_file = get_persistent_path("lisans_exp.dat")
            if os.path.exists(expiry_file):
                with open(expiry_file, "r", encoding="utf-8") as f:
                    encrypted_date = f.read().strip()
                decrypted_iso = simple_decrypt(encrypted_date)
                if decrypted_iso:
                    expiry_date = datetime.fromisoformat(decrypted_iso)
                    days_left = (expiry_date - datetime.now()).days
                    if days_left >= 0:
                        if days_left > 30:
                            status_color = "green"
                            status_icon = "✅"
                        elif days_left > 7:
                            status_color = "orange"
                            status_icon = "⚠️"
                        else:
                            status_color = "red"
                            status_icon = "🚨"
                        status_text = f'<span style="color:{status_color}">{status_icon} Aktif ({days_left} gün kaldı)</span>'
                    else:
                        status_text = '<span style="color:red">❌ Süresi Dolmuş</span>'
                    info_html = f"""
                    <table style="width:100%">
                        <tr><td><b>Durum:</b></td><td>{status_text}</td></tr>
                        <tr><td><b>Bitiş Tarihi:</b></td><td>{expiry_date.strftime('%d.%m.%Y')}</td></tr>
                        <tr><td><b>Lisans Tipi:</b></td><td>Standart</td></tr>
                        <tr><td><b>Donanım ID:</b></td><td style="font-family:monospace">{hardware_id}...</td></tr>
                    </table>
                    """
                else:
                    info_html = "<p style='color:red'><b>Lisans bilgisi çözümlenemedi.</b></p>"
            else:
                info_html = "<p><b>Lisans henüz oluşturulmamış.</b></p>"
            label = QLabel(info_html)
            label.setTextFormat(Qt.TextFormat.RichText)
            label.setStyleSheet("color: black; background-color: transparent;")
            layout.addWidget(label)
            # Destek bilgileri
            #support_label = QLabel(
             #   "<hr><b>📞 Destek ve Lisans Yenileme:</b><br>" +
              #  "📧 E-posta: support@dersprogrami.com<br>" +
               # "📞 Telefon: 0555 123 45 67"
            #)
            #support_label.setTextFormat(Qt.TextFormat.RichText)
            #support_label.setStyleSheet("color: black; background-color: transparent;")
            #layout.addWidget(support_label)
        except Exception as e:
            error_label = QLabel(f"<p style='color:red'>Lisans bilgisi okunamadı: {str(e)}</p>")
            error_label.setTextFormat(Qt.TextFormat.RichText)
            layout.addWidget(error_label)
        group.setLayout(layout)
        group.setStyleSheet("""
            QGroupBox {
                background-color: rgba(255, 255, 255, 0.1);
                border: 2px solid #3498DB;
                border-radius: 8px;
                margin-top: 10px;
                padding: 10px;
                font-weight: bold;
                color: black;
            }
            QGroupBox::title {
                subcontrol-origin: margin;
                subcontrol-position: top center;
                padding: 0 5px;
                color: #3498DB;
            }
        """)
        return group
    def _update_user_list(self):
        """ Arayüzdeki kullanıcı listesini günceller. """
        if not hasattr(self, 'user_list_widget'): return # Arayüz hazır değilse çık
        self.user_list_widget.clear()
        # self.users_data listesindeki kullanıcı adlarını ekle
        for user in sorted(self.users_data, key=lambda u: u.get("kullanici_adi", "")):
            username = user.get("kullanici_adi")
            if username:
                # Veri olarak kullanıcı adını saklayalım (ID yerine)
                item = QListWidgetItem(username)
                item.setData(Qt.ItemDataRole.UserRole, username)
                self.user_list_widget.addItem(item)
    def _attempt_login(self):
        # ... (kullanıcı adı, şifre, hash kontrolü aynı) ...
        if not self.users_data:
             self.show_themed_messagebox('critical', "Giriş Hatası", "Kullanıcı bilgileri yüklenemedi...")
             return
        entered_username, entered_password = self.login_username_input.text().strip(), self.login_password_input.text()
        if not entered_username or not entered_password:
            self.login_error_label.setText("Kullanıcı adı ve şifre boş bırakılamaz!")
            self.login_error_label.show()
            return
        entered_hash = hashlib.sha256(entered_password.encode('utf-8')).hexdigest()
        found_user = None
        for user in self.users_data:
            if user.get("kullanici_adi") == entered_username and user.get("sifre_hash") == entered_hash:
                found_user = user
                break
        if found_user:
            # Başarılı Giriş
            print(f"Giriş başarılı! Kullanıcı: {entered_username}")
            self.is_logged_in = True
            self.current_username = found_user.get("kullanici_adi")
            # --- YENİ MİMARİ: KULLANICIYA ÖZEL DOSYA SİSTEMİ BAŞLANGICI ---
            # 1. Kullanıcıya özel dosya yollarını ayarla (Aynı)
            print(f"'{self.current_username}' için dosya yolları ayarlanıyor...")
            self.db_path = resource_path(f"{self.current_username}_okul.db")
            self.settings_path = resource_path(f"{self.current_username}_settings.json")
            self.solution_path = resource_path(f"{self.current_username}_solution.json")
            self.duty_settings_path = resource_path(f"{self.current_username}_duty_schedule.json")
            self.duty_assign_path = resource_path(f"{self.current_username}_duty_assignments.json")
            self.yurt_schedule_path = resource_path(f"{self.current_username}_yurt_programi.json")
            # 2. Veritabanı bağlantısını ayarla (Aynı)
            try:
                db_is_new = not os.path.exists(self.db_path)
                database.set_active_database(self.db_path)
                print("Veritabanı başlatılıyor (init_db)...")
                database.init_db()
                if db_is_new:
                    print(f"Yeni veritabanı '{self.db_path}' başarıyla oluşturuldu.")
                else:
                    print(f"Mevcut veritabanı '{self.db_path}' yüklendi ve doğrulandı.")
            except Exception as e:
                self.show_themed_messagebox('critical', "Veritabanı Hatası", 
                                            f"'{self.current_username}' için veritabanı yüklenemedi!",
                                            informative_text=str(e))
                self.login_error_label.setText("Veritabanı hatası.")
                self.login_error_label.show()
                return
            # 3. Ayarları, Verileri ve Çözümü Yükle
            print("Kullanıcıya özel ayarlar ve veriler yükleniyor...")
            # --- DÜZELTME BURADA ---
            # _load_visual_settings artık ana şablonu kopyalayacak (eğer dosya yoksa)
            self._load_visual_settings() 
            # Yüklenen KULLANICIYA ÖZEL ayarlara göre ARAYÜZÜ YENİDEN STİLİZE ET
            self._reapply_styles_after_login()
            # --- DÜZELTME SONU ---
            # Veritabanı verilerini yükle (Aynı)
            self._load_all_data_maps()
            self._load_duty_data()
            self._load_duty_assignments_state()
            self._load_solution_data()
            self._load_yurt_schedule_data()
            self.common_course_cache = None
            # 4. Arayüzü Doldur (Aynı)
            print("Arayüz dolduruluyor...")
            self.update_all_lists_and_selectors()
             # Öğretmen ders listesi combobox'ını güncelle
            if hasattr(self, '_load_teachers_to_lesson_list'):
                self._load_teachers_to_lesson_list()
            self._update_admin_selectors_from_loaded_data()
            self._display_selected_duty_period()
            self._load_teacher_duties()
            # --- YENİ MİMARİ SONU ---
            # 5. Giriş Panellerini Gizle (Aynı)
            self.login_panel.hide()
            self.destosoft_title_label.hide() 
            self.login_error_label.hide()
            # 6. Kurulum Sihirbazı VEYA Ana Menü Kontrolü (Aynı)
            if self.visual_settings.get("KurulumTamamlandi", False):
                print("Kurulum önceden tamamlanmış (veya admin girişi). Ana menü açılıyor.")
                self.icon_container_widget.setVisible(True)
                self._update_admin_features_visibility()
                self._apply_feature_visibility() 
            else:
                print("İlk giriş (admin değil). Kurulum sihirbazı başlatılıyor...")
                self._run_first_time_setup()
        else:
            # Başarısız Giriş (Aynı)
            print("Giriş başarısız!")
            self.login_error_label.setText("Kullanıcı adı veya şifre hatalı.")
            self.login_error_label.show()
            self.login_password_input.clear()
            self.login_password_input.setFocus()
    def _run_first_time_setup(self):
        """
        İlk kurulum diyalogunu açar, verileri alır, dersleri içe aktarır
        ve ayarları kaydeder. (v4 - Basitleştirilmiş Aktarma)
        """
        setup_dialog = FirstSetupDialog(self)
        # Kullanıcı "Kurulumu Tamamla" butonuna basana kadar bekler
        if setup_dialog.exec() == QDialog.DialogCode.Accepted:
            setup_data = setup_dialog.get_setup_data()
            while setup_data is None:
                self.show_themed_messagebox('warning', "Eksik Bilgi", "Lütfen tüm gerekli alanları doldurun.")
                if setup_dialog.exec() != QDialog.DialogCode.Accepted:
                    print("Kurulum iptal edildi. Uygulama kapatılıyor.")
                    self.close()
                    return
                setup_data = setup_dialog.get_setup_data()
            # 1. Dersleri içe aktar (Veritabanını günceller)
            json_file = setup_data["json_data_file"]
            total_imported_count = 0
            # --- GÜNCELLENMİŞ İÇE AKTARMA MANTIĞI ---
            # Sadece seçilen json_file'ı (ve "custom" değilse) içe aktar.
            try:
                if json_file and json_file != "custom":
                    import_count = self._import_courses_from_json(json_file)
                    total_imported_count += import_count
                    self.show_themed_messagebox('information', "Dersler Aktarıldı",
                                                f"'{json_file}' dosyasından {import_count} adet ders başarıyla eklendi.")
            except Exception as e:
                self.show_themed_messagebox('critical', "Ders Aktarma Hatası",
                                            f"Dersler aktarılırken bir hata oluştu. Program açılacak ancak dersler eksik olabilir.",
                                            informative_text=str(e))
            if json_file == "custom":
                self.show_themed_messagebox('information', "Özel Tür Seçildi",
                                            "Özel okul türü/alanı seçtiniz. Ders şablonu içe aktarılmadı.\n\n"
                                            "Lütfen 'Veri Yönetimi -> Dersler' sekmesinden derslerinizi manuel olarak ekleyin.")
            # --- GÜNCELLENMİŞ MANTIK SONU ---
            try:
                if setup_data["features"]["has_ozel_egitim"]:
                    print("Özel Eğitim özelliği seçili. Özel eğitim dersleri ekleniyor...")
                    ozel_egitim_dersleri = [
                        # (ders_adi, kisaltma, brans, haftalik_saat, kultur_dersi_mi)
                        ("Bireysel Eğitim", "BİREY", "ÖZEL EĞİTİM", 1, 0),
                        ("Grup Eğitimi", "GRUP", "ÖZEL EĞİTİM", 1, 0),
                        ("Bireysel Sosyal Etk.", "SOS.ETK", "ÖZEL EĞİTİM", 1, 0),
                        ("Grup Sosyal Etk.", "GRUP.ETK", "ÖZEL EĞİTİM", 1, 0)
                    ]
                    # Veritabanındaki mevcut ders adlarını kontrol et (bir kez)
                    existing_courses = {c.ders_adi.lower() for c in database.get_all_courses()}
                    added_count = 0
                    for ad, kisaltma, brans, saat, kultur in ozel_egitim_dersleri:
                        if ad.lower() not in existing_courses:
                            ders_obj = Ders(
                                ders_id=None,
                                ders_adi=ad,
                                kisaltma=kisaltma,
                                haftalik_saat=saat,
                                brans=brans,
                                kultur_dersi_mi=kultur
                            )
                            database.add_course(ders_obj)
                            existing_courses.add(ad.lower()) # Eklendi olarak işaretle
                            added_count += 1
                    if added_count > 0:
                        self.show_themed_messagebox('information', "Özel Eğitim Dersleri Eklendi",
                                                    f"{added_count} adet özel eğitim dersi veritabanına eklendi.")
            except Exception as e:
                self.show_themed_messagebox('critical', "Özel Eğitim Ders Hatası",
                                            "Özel eğitim dersleri eklenirken bir hata oluştu:",
                                            informative_text=str(e))
            # 2. Ayarları visual_settings.json'a kaydet (Aynı)
            self.visual_settings["KurulumTamamlandi"] = True
            self.visual_settings["OkulAdi"] = setup_data["school_name"]
            self.visual_settings["OkulOzellikleri"] = setup_data["features"]
            self.visual_settings["json_data_file"] = setup_data["json_data_file"]
            # --- YENİ KAYITLAR ---
            self.visual_settings["CustomOkulTuru"] = setup_data.get("custom_type_name", "")
            self.visual_settings["CustomAlanGrubu"] = setup_data.get("custom_field_name", "")
            # DERS SAATİNİ KAYDETME
            new_num_periods = setup_data.get("num_periods", 10)
            if "ScheduleSettings" not in self.visual_settings:
                self.visual_settings["ScheduleSettings"] = {}
            self.visual_settings["ScheduleSettings"]["num_periods"] = new_num_periods
            self.num_schedule_periods = new_num_periods # Hafızayı anında güncelle
            # visual_settings'i diske kaydet
            self._save_visual_settings()
            # 3. YENİ: Veritabanından hafızaya (self.courses_temp vb.) yeniden yükle
            print("Dersler içe aktarıldı, hafıza haritaları yeniden yükleniyor...")
            self._load_all_data_maps()
            # 4. Ayarları uygula ve ana menüyü aç (Aynı)
            self._apply_feature_visibility() # Sekmeleri gizle/göster
            self.icon_container_widget.setVisible(True)
            self._update_admin_features_visibility()
            # 5. Veri yönetimi sekmelerini YENİ HAFIZAYLA doldur (Aynı)
            print("Arayüz listeleri yeni verilerle dolduruluyor...")
            self.update_all_lists_and_selectors()
        else:
            # Kullanıcı diyalogdan bir şekilde çıkarsa (Aynı)
            print("Kurulum iptal edildi. Uygulama kapatılıyor.")
            self.close()
    def _import_courses_from_json(self, json_file_key: str) -> int:
        """
        (GÜNCELLENMİŞ v4 - Hata Düzeltmeli)
        JSON'u okur, EKSİK dersleri veritabanına ekler.
        MEVCUT dersler de dahil olmak üzere, 'Ortak' olarak işaretlenen
        TÜM dersler için 'ortak_dersler' şablonunu doldurur.
        """
        print(f"'{json_file_key}' dosyasından dersler içe aktarılıyor (v4)...")
        imported_count = 0
        common_course_link_count = 0 # Yeni sayaç
        try:
            with open(resource_path(json_file_key), 'r', encoding='utf-8') as f:
                data = json.load(f)
            # 1. Mevcut dersleri AD'a göre bir SÖZLÜĞE al (ID'yi bulmak için)
            existing_courses_map = {c.ders_adi.lower(): c.ders_id for c in database.get_all_courses()}
            print(f"Veritabanında {len(existing_courses_map)} adet ders bulundu.")
            # 2. İşlenecek ders listesini ve türünü belirle (GÜNCELLENMİŞ MANTIK)
            ders_listesi_kaynagi = [] # (ders_data, is_common_flag)
            okul_turu_str = data.get("okul_turu", "").strip().upper() 
            dersler_list = data.get("dersler")
            alanlar_dict = data.get("alanlar")
            if isinstance(dersler_list, list):
                # "dersler" anahtarı bulundu (Anadolu, Fen, Sosyal, İHO, İlkokul, Ortaokul vb.)
                print(f"'{okul_turu_str}' JSON'u ('dersler' listesi) işleniyor...")
                for ders_data in dersler_list:
                    # Bu tür dosyalardaki tüm dersleri "ortak" (common) kabul edelim
                    is_common = True 
                    ders_listesi_kaynagi.append( (ders_data, is_common) )
            elif isinstance(alanlar_dict, dict):
                # "alanlar" anahtarı bulundu (MTAL)
                print(f"'{okul_turu_str}' JSON'u ('alanlar' sözlüğü) işleniyor...")
                for alan_adi, alan_dersleri in alanlar_dict.items():
                    is_common_field = alan_adi.strip().upper() in ["ORTAK", "GENEL"]
                    for ders_data in alan_dersleri:
                        ders_listesi_kaynagi.append( (ders_data, is_common_field) )
            else:
                # Ne "dersler" ne de "alanlar" bulundu
                print(f"UYARI: JSON dosyasında 'dersler' (liste) veya 'alanlar' (sözlük) anahtarı bulunamadı: {json_file_key}")
            # --- YENİ MANTIK SONU ---
            if not ders_listesi_kaynagi:
                raise ValueError("JSON dosyasında 'dersler' veya 'alanlar' anahtarı bulunamadı/boş.")
            # 3. Dersleri işle, veritabanına ekle VE ortak şablonu doldur
            for ders_data, is_common in ders_listesi_kaynagi:
                ders_adi = ders_data.get("ders_adi")
                if not ders_adi:
                    continue
                current_ders_id = None
                ders_adi_lower = ders_adi.lower()
                # 4. YENİ MANTIK: Ders mevcut mu?
                if ders_adi_lower in existing_courses_map:
                    # EVET: Mevcut ID'yi al
                    current_ders_id = existing_courses_map[ders_adi_lower]
                else:
                    # HAYIR: Yeni dersi oluştur ve ekle
                    brans = ders_data.get("brans", "Belirtilmemiş")
                    # --- HAFTALIK SAAT DÜZELTMESİ (Seçmeli dersler için) ---
                    default_saat = 2 # Varsayılan
                    if "haftalik_saat" in ders_data:
                        default_saat = ders_data["haftalik_saat"]
                    elif "saatler" in ders_data:
                         saatler = ders_data.get("saatler")
                         if isinstance(saatler, dict) and saatler:
                             default_saat = next(iter(saatler.values()), 2)
                    # --- DÜZELTME SONU ---
                    kisaltma = ders_data.get("kisaltma", ders_adi[:3].upper())
                    # MTAL dersleri hariç (veya branşı belirterek) kültür dersi olup olmadığına karar ver
                    kultur = ders_data.get("kultur_dersi_mi")
                    if kultur is None: # JSON'da belirtilmemişse
                        kultur = 1 if brans not in ["ADALET", "MUHASEBE", "BÜRO YÖNETİMİ"] else 0 # Varsayılan mantık
                    ders_obj = Ders(
                        ders_id=None, # ID'nin otomatik atanması için None
                        ders_adi=ders_adi,
                        kisaltma=kisaltma,
                        haftalik_saat=default_saat, # Düzeltilmiş varsayılan saat
                        brans=brans,
                        kultur_dersi_mi=kultur,
                        gereken_derslik_tipi=ders_data.get("gereken_derslik_tipi", "")
                    )
                    # Dersi veritabanına ekle ve YENİ ID'sini al
                    new_ders_id = database.add_course(ders_obj)
                    imported_count += 1
                    # Yeni eklenen dersi de haritaya ekle
                    existing_courses_map[ders_adi_lower] = new_ders_id
                    current_ders_id = new_ders_id
                # 5. ORTAK DERS KONTROLÜ (Artık if/else bloğunun dışında)
                #    'is_common' bayrağı True ise VE bir ders ID'miz varsa
                if is_common and current_ders_id:
                    # Bu dersin hangi seviyeler için ortak olduğunu JSON'dan oku
                    seviyeler_dict = ders_data.get("saatler", {})
                    seviyeler_bulundu = False
                    if isinstance(seviyeler_dict, dict) and seviyeler_dict:
                        for seviye_str in seviyeler_dict.keys():
                            try:
                                seviye_int = int(seviye_str)
                                if seviye_int > 0:
                                    database.add_common_course(seviye_int, current_ders_id)
                                    common_course_link_count += 1
                                    seviyeler_bulundu = True
                            except (ValueError, TypeError): pass
                    if not seviyeler_bulundu:
                        # 'saatler' yoksa, 'seviye' anahtarını (Anadolu Lisesi JSON'u için) yedek olarak kontrol et
                        seviyeler_list = ders_data.get("seviye", [])
                        if isinstance(seviyeler_list, int): seviyeler_list = [seviyeler_list]
                        for seviye in seviyeler_list:
                            if isinstance(seviye, int) and seviye > 0:
                                database.add_common_course(seviye, current_ders_id)
                                common_course_link_count += 1
        except FileNotFoundError:
            self.show_themed_messagebox('critical', "Ders Aktarma Hatası",
                                        f"'{json_file_key}' dosyasından dersler aktarılırken bir hata oluştu.",
                                        informative_text=f"Kritik Hata: '{json_file_key}' dosyası bulunamadı.\n(Nuitka komutuna eklenmemiş olabilir).")
            return 0 
        except Exception as e:
            self.show_themed_messagebox('critical', "Ders Aktarma Hatası",
                                        f"'{json_file_key}' dosyasından dersler aktarılırken bir hata oluştu.",
                                        informative_text=str(e))
            import traceback
            traceback.print_exc()
            return 0 
        print(f"İçe aktarma tamamlandı. {imported_count} YENİ ders eklendi. {common_course_link_count} ortak ders/seviye bağlantısı kuruldu.")
        return imported_count
    def _apply_feature_visibility(self):
        """
        (GÜNCELLENDİ) visual_settings.json'daki 'OkulOzellikleri'ne VE 'json_data_file'a
        göre arayüzdeki ilgili sekmeleri (örn: Yurt Nöbeti, STAJ) gizler veya gösterir.
        """
        print("Okul özelliklerine ve türüne göre arayüz güncelleniyor...")
        features = self.visual_settings.get("OkulOzellikleri", {})
        # --- 1. YURT NÖBETİ (Aynı) ---
        has_pansiyon = features.get("has_pansiyon", False)
        if hasattr(self, 'duty_tab_widget') and hasattr(self, 'yurt_nobet_tab_index'):
            self.duty_tab_widget.setTabVisible(self.yurt_nobet_tab_index, has_pansiyon)
            print(f"Pansiyon durumu: {has_pansiyon}. Yurt Nöbeti sekmesi buna göre ayarlandı.")
        else:
            print("UYARI: _apply_feature_visibility çalıştı ancak duty_tab_widget henüz hazır değil.")
        # --- 2. YENİ: MTAL ÖZELLİKLERİ (Staj / Koordinatörlük) ---
        has_staj = features.get("has_staj", False)
        print(f"!!! DEBUG: has_staj = {has_staj}, SGK widget visible = {self.sgk_stajyer_tab.isVisible() if hasattr(self, 'sgk_stajyer_tab') else 'Yok'}")
        print(f"Staj özelliği (Koordinatörlük/Staj Günü) durumu: {has_staj}")
        # A) Öğretmen Kısıtlamaları Sekmesi
        if hasattr(self, 'teacher_mode_selector_label'):
            self.teacher_mode_selector_label.setVisible(has_staj)
            self.teacher_constraint_mode_selector.setVisible(has_staj)
        print(f"Staj özellikleri {has_staj} durumuna göre ayarlandı.")
        # SGK menü ikonunu gizle/göster
        if hasattr(self, 'main_menu_icon_labels'):
            for label in self.main_menu_icon_labels:
                if hasattr(label, 'index') and label.index == 5:  # 5 = SGK İŞLEMLERİ
                    label.setVisible(has_staj)
                    print(f"SGK menü ikonu {'gösteriliyor' if has_staj else 'gizleniyor'}.")
                    break
        has_tasimali = features.get("has_tasimali", False)
        if hasattr(self, 'tasimali_kisitlama_btn'):
            self.tasimali_kisitlama_btn.setVisible(has_tasimali)
            print(f"Taşımalı eğitim durumu: {has_tasimali}. İlgili buton buna göre ayarlandı.")
        has_atolye = features.get("has_atolye", False)
        if hasattr(self, 'classrooms_tab_widget'):
            tab_index = self.data_tabs.indexOf(self.classrooms_tab_widget)
            if tab_index != -1:
                self.data_tabs.setTabVisible(tab_index, has_atolye)
                print(f"Derslik/Atölye durumu: {has_atolye}. 'Derslikler' sekmesi buna göre ayarlandı.")
        # SGK Stajyer Sekmesi Görünürlüğü ---
        if hasattr(self, 'sgk_stajyer_tab'):
            print(f"Staj/SGK özelliği: {'AÇIK - SGK sayfasına erişilebilir' if has_staj else 'KAPALI - SGK sayfası erişilemez'}.")
    def _reapply_styles_after_login(self):
        """
        Kullanıcıya özel ayarlar (örn: admin_settings.json) yüklendikten sonra,
        __init__ sırasında ana şablonla stilize edilmiş olan arayüzü
        yeniden stilize eder.
        """
        print("Giriş sonrası arayüz stilleri yeniden uygulanıyor...")
        try:
            # 1. Kısıtlama Renklerini ve Zamanlama Ayarlarını Güncelle
            schedule_cfg = self.visual_settings.get("ScheduleSettings", {})
            self.enforce_kultur_limit = schedule_cfg.get("enforce_kultur_limit", True)
            self.num_schedule_days = schedule_cfg.get("num_days", 5)
            self.num_schedule_periods = schedule_cfg.get("num_periods", 10)
            self.period_times_list = schedule_cfg.get("PeriodTimes", [])
            # Varsayılan saat listesi (eğer JSON'da yoksa veya eksikse)
            default_times = [
                ["08:00", "08:40"], ["08:50", "09:30"], ["09:40", "10:20"], ["10:30", "11:10"], ["11:20", "12:00"],
                ["12:40", "13:20"], ["13:30", "14:10"], ["14:20", "15:00"], ["15:10", "15:50"], ["16:00", "16:40"],
                ["16:50", "17:30"], ["17:40", "18:20"], ["18:30", "19:10"], ["19:20", "20:00"], ["20:10", "20:50"], ["21:00", "21:40"]
            ]
            # Ayarlanan periyot sayısına göre saat listesini ayarla
            if len(self.period_times_list) < self.num_schedule_periods:
                 print("UYARI: 'PeriodTimes' eksik, varsayılan saatler kullanılıyor.")
                 self.period_times_list = default_times[:self.num_schedule_periods]
            else:
                 self.period_times_list = self.period_times_list[:self.num_schedule_periods]
            self.scheduler_logic = ChainDisplacementScheduler(
                num_days=self.num_schedule_days,
                num_periods=self.num_schedule_periods
            )
            tablo_renkleri = self.visual_settings.get('Kisitlamalar', {}).get('TabloRenkleri', {})
            self.unavailability_color = QColor(tablo_renkleri.get('OgretmenMusaitDegil', "#FFCCCC"))
            self.class_constraint_color = QColor(tablo_renkleri.get('SinifKapali', '#FFE0B2'))
            self.locked_lesson_color = QColor(tablo_renkleri.get('DersKilitli', "#C8E6C9"))
            self.koordinatorluk_color = QColor(tablo_renkleri.get('Koordinatorluk', "#BBDEFB")) # Koyu Mavi (Yarı Şeffaf)
            self.staj_gunu_color = QColor(tablo_renkleri.get('StajGunu', "#E1BEE7")) # Mor (Yarı Şeffaf)
            self.constraint_delegate = ConstraintDelegate(self)
            # 2. Giriş Panelini Yeniden Stilize Et (Gerekliyse, ama artık gizli)
            apply_styles_from_config(self.login_panel, ['LoginPanel', 'GroupBox'], self.visual_settings)
            apply_styles_from_config(self.login_username_input, ['LoginPanel', 'InputFields'], self.visual_settings)
            apply_styles_from_config(self.login_password_input, ['LoginPanel', 'InputFields'], self.visual_settings)
            apply_styles_from_config(self.login_error_label, ['LoginPanel', 'ErrorLabel'], self.visual_settings)
            # Giriş butonunu da yeniden stilize et
            login_button = self.login_panel.findChild(QPushButton)
            if login_button:
                apply_styles_from_config(login_button, {"base": "StandartButon.base", "renk_temasi": "Yesil", "font-size": 12}, self.visual_settings)
            # 3. Ana Uygulama Sayfasını (ve içindeki tüm sekmeleri) Yeniden Stilize Et
            apply_styles_from_config(self.main_app_page, ['AppContainer', 'MainWindow'], self.visual_settings)
            apply_styles_from_config(self.data_tabs, ['AppContainer', 'TabWidget'], self.visual_settings)
            apply_styles_from_config(self.assignment_tabs, ['AppContainer', 'TabWidget'], self.visual_settings)
            apply_styles_from_config(self.schedule_view_tabs, ['AppContainer', 'TabWidget'], self.visual_settings)
            apply_styles_from_config(self.duty_tab_widget, ['AppContainer', 'TabWidget'], self.visual_settings)
            # (Diğer tüm pencereler ve diyaloglar, açıldıklarında 'parent' olarak self'i aldıkları
            #  ve 'self.visual_settings'i okudukları için otomatik olarak doğru stili alacaklardır.)
            print("Stiller başarıyla yeniden uygulandı.")
            self._update_all_page_titles()
        except Exception as e:
            print(f"HATA: Giriş sonrası stiller yeniden uygulanırken: {e}")
            import traceback
            traceback.print_exc()
    def _update_all_page_titles(self):
        """Giriş yapıldıktan sonra tüm sekmelerdeki başlıkları günceller."""
        # Not: Sekme başlıkları için tarihi/dönemi bilmek zor olduğundan
        # şimdilik sadece temel başlığı ayarlıyoruz.
        okul_adi_str = self.visual_settings.get("OkulAdi", "Okul Adı Girilmemiş").upper()
        if hasattr(self, 'gunduz_nobet_title_label'):
            # _get_full_duty_title'ı çağıramayız (dönem seçili olmayabilir)
            self.gunduz_nobet_title_label.setText(f"{okul_adi_str}\nNÖBET ÇİZELGESİ")
        if hasattr(self, 'yurt_nobet_title_label'):
            self.yurt_nobet_title_label.setText(f"{okul_adi_str}\nYURT (BELLETMENLİK) NÖBET ÇİZELGESİ")
        # --- YENİ BAŞLIK GÜNCELLEMELERİ ---
        if hasattr(self, 'class_schedule_title_label'):
            self.class_schedule_title_label.setText(f"{okul_adi_str}\nHAFTALIK SINIF DERS PROGRAMI")
        if hasattr(self, 'teacher_schedule_title_label'):
            self.teacher_schedule_title_label.setText(f"{okul_adi_str}\nHAFTALIK ÖĞRETMEN DERS PROGRAMI")
    def create_school_info_tab(self):
        """ 'Veri Yönetimi' altında Okul Bilgileri sekmesini oluşturur. """
        tab = QWidget()
        tab.setStyleSheet("QLabel { color: black; font-weight: bold; }")
        layout = QVBoxLayout(tab)
        form_layout = QFormLayout()
        header_label = QLabel("Okul Bilgileri ve Ayarları")
        apply_styles_from_config(header_label, ['VeriYonetimi', 'HeaderLabel'], self.visual_settings)
        layout.addWidget(header_label)
        # Okul Adı
        self.settings_school_name = QLineEdit()
        apply_styles_from_config(self.settings_school_name, ['LoginPanel', 'InputFields'], self.visual_settings)
        form_layout.addRow("Okul Adı:", self.settings_school_name)
        # Okul Özellikleri
        self.settings_check_pansiyon = QCheckBox("Okulda Pansiyon (Yurt) bulunmaktadır.")
        self.settings_check_ozel_egitim = QCheckBox("Okulda Özel Eğitim Sınıfı vardır.")
        self.settings_check_tasimali = QCheckBox("Okulumuz Taşımalı Eğitim Merkezidir.")
        self.settings_check_staj = QCheckBox("Okulda İşletmelerde Beceri Eğitimi (Staj) uygulanmaktadır.")
        self.settings_check_atolye = QCheckBox("Okulda Atölye / Laboratuvar / Özel Derslik kısıtlaması uygulanacak.")
        # Etiketlerin siyah görünmesi için manuel stil
        self.settings_check_pansiyon.setStyleSheet("color: black; font-weight: bold;")
        self.settings_check_ozel_egitim.setStyleSheet("color: black; font-weight: bold;")
        self.settings_check_tasimali.setStyleSheet("color: black; font-weight: bold;")
        self.settings_check_staj.setStyleSheet("color: black; font-weight: bold;")
        self.settings_check_atolye.setStyleSheet("color: black; font-weight: bold;")
        features_layout = QVBoxLayout()
        features_layout.addWidget(self.settings_check_pansiyon)
        features_layout.addWidget(self.settings_check_ozel_egitim)
        features_layout.addWidget(self.settings_check_tasimali)
        features_layout.addWidget(self.settings_check_staj)
        features_layout.addWidget(self.settings_check_atolye)
        form_layout.addRow("Okul Özellikleri:", features_layout)
        layout.addLayout(form_layout)
        layout.addStretch()
        # --- Butonlar ---
        buttons_layout = QHBoxLayout()
        save_btn = QPushButton(" Değişiklikleri Kaydet")
        apply_styles_from_config(save_btn, ['VeriYonetimi', 'Buttons', 'SaveButton'], self.visual_settings)
        save_btn.clicked.connect(self._save_school_info)
        reset_btn = QPushButton(" Kurulumu Sıfırla")
        reset_btn.setToolTip("UYARI: Programı sıfırlar, dersleri silmez ancak bir sonraki açılışta Okul Kurulum Sihirbazı'nı tekrar gösterir.")
        apply_styles_from_config(reset_btn, ['VeriYonetimi', 'Buttons', 'DeleteButton'], self.visual_settings)
        reset_btn.clicked.connect(self._reset_first_setup)
        buttons_layout.addStretch()
        buttons_layout.addWidget(reset_btn)
        buttons_layout.addWidget(save_btn)
        layout.addLayout(buttons_layout)
        return tab
    def _load_school_info_tab(self):
        """ visual_settings'ten VE API'DEN verileri okuyup Okul Bilgileri sekmesine yükler. """
        if not hasattr(self, 'settings_school_name'):
            print("UYARI: Okul bilgileri sekmesi yüklenemedi (henüz oluşturulmamış).")
            return 
        # --- 1. Okul Adı ve Özelliklerini visual_settings'ten al (Mevcut kod) ---
        school_name = self.visual_settings.get("OkulAdi", "")
        features = self.visual_settings.get("OkulOzellikleri", {})
        self.settings_school_name.setText(school_name)
        self.settings_check_pansiyon.setChecked(features.get("has_pansiyon", False))
        self.settings_check_ozel_egitim.setChecked(features.get("has_ozel_egitim", False))
        self.settings_check_tasimali.setChecked(features.get("has_tasimali", False))
        self.settings_check_staj.setChecked(features.get("has_staj", False))
        self.settings_check_atolye.setChecked(features.get("has_atolye", False))
        try:
            # Veritabanından ayarları al
            ayarlar_dict = database.get_settings().to_dict()
            # Okul adını da veritabanından gelenle senkronize et (daha tutarlı)
            # self.settings_school_name.setText(ayarlar_dict.get("okul_adi", school_name))
        except Exception as e:
            print(f"HATA: Veritabanından SGK ayarları yüklenirken: {e}")
            self.show_themed_messagebox('critical', "Ayar Yükleme Hatası", 
                "Veritabanından SGK ayarları okunurken bir hata oluştu.", 
                informative_text=str(e))
    def _save_school_info(self):
        """ Okul Bilgileri sekmesindeki verileri visual_settings'e VE API aracılığıyla veritabanına kaydeder. """
        # --- 1. Okul Adı ve Özelliklerini visual_settings'e kaydet (Lokal JSON) ---
        self.visual_settings["OkulAdi"] = self.settings_school_name.text().strip()
        if "OkulOzellikleri" not in self.visual_settings:
            self.visual_settings["OkulOzellikleri"] = {}
        self.visual_settings["OkulOzellikleri"]["has_pansiyon"] = self.settings_check_pansiyon.isChecked()
        self.visual_settings["OkulOzellikleri"]["has_ozel_egitim"] = self.settings_check_ozel_egitim.isChecked()
        self.visual_settings["OkulOzellikleri"]["has_tasimali"] = self.settings_check_tasimali.isChecked()
        self.visual_settings["OkulOzellikleri"]["has_staj"] = self.settings_check_staj.isChecked()
        self.visual_settings["OkulOzellikleri"]["has_atolye"] = self.settings_check_atolye.isChecked()
        if not self._save_visual_settings():
             self.show_themed_messagebox('critical', "Hata", "Okul özellikleri (visual_settings.json) kaydedilirken bir sorun oluştu.")
             # Devam et, en azından veritabanını kaydetmeyi dene
        try:
            # Mevcut ayarları veritabanından al (diğer ayarları ezmemek için)
            ayarlar_dict = database.get_settings().to_dict()
            # Sadece bu sekmedeki ayarları güncelle
            ayarlar_dict["okul_adi"] = self.settings_school_name.text().strip()
            ayarlar_dict["is_meslek_lisesi"] = self.settings_check_staj.isChecked() # (has_staj ile aynı)
            # Güncellenmiş sözlüğü veritabanına kaydet
            database.update_settings(ayarlar_dict)
            # 3. Değişiklikleri uygula (Mevcut kod)
            self._apply_feature_visibility()
            self.common_course_cache = None # Ortak ders önbelleğini temizle
            self.show_themed_messagebox('information', "Başarılı", "Okul bilgileri ve SGK ayarları başarıyla güncellendi.")
        except Exception as e:
            self.show_themed_messagebox('critical', "Veritabanı Kayıt Hatası", 
                "SGK bilgileri veritabanına kaydedilirken bir hata oluştu:", 
                informative_text=str(e))
    def _reset_first_setup(self):
        """ İlk kurulumu sıfırlamak için onay ister. """
        reply = self.show_themed_messagebox(
            'question',
            "Kurulumu Sıfırla?",
            "Bu işlem programı sıfırlayacak ve bir sonraki açılışta 'İlk Kurulum Sihirbazı'nı tekrar gösterecektir.\n\nMevcut dersleriniz veya öğretmenleriniz SİLİNMEZ.\n\nDevam etmek istiyor musunuz?",
            buttons=QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            default_button=QMessageBox.StandardButton.No
        )
        if reply == QMessageBox.StandardButton.Yes:
            self.visual_settings["KurulumTamamlandi"] = False
            if self._save_visual_settings():
                self.show_themed_messagebox('information', "Sıfırlandı", "Program sıfırlandı. Bir sonraki açılışta kurulum sihirbazı gösterilecek.")
            else:
                self.show_themed_messagebox('critical', "Hata", "Sıfırlama işlemi sırasında ayarlar kaydedilemedi.")
    def _update_admin_features_visibility(self):
        """ Giriş yapan kullanıcıya göre yönetici özelliklerinin (örn. Kullanıcılar sekmesi) görünürlüğünü ayarlar. """
        is_admin = self.current_username == "admin"
        # Kullanıcılar sekmesinin index'ini bul
        user_tab_widget = getattr(self, "user_management_tab_widget", None)
        if not user_tab_widget:
             print("Uyarı: Kullanıcı yönetimi sekme widget'ı bulunamadı.")
             return # Sekme widget'ı yoksa işlem yapma
        user_tab_index = self.data_tabs.indexOf(user_tab_widget)
        if user_tab_index != -1: # Sekme bulunduysa
            if is_admin:
                # Yönetici ise GÖSTER
                print("Yönetici girişi, Kullanıcılar sekmesi GÖSTERİLİYOR.")
                self.data_tabs.setTabVisible(user_tab_index, True)
            else:
                # Yönetici değilse GİZLE
                print(f"Kullanıcı '{self.current_username}', Kullanıcılar sekmesi GİZLENİYOR.")
                self.data_tabs.setTabVisible(user_tab_index, False)
        else:
             print("Uyarı: Eklenen Kullanıcılar sekmesi data_tabs içinde bulunamadı.") # Beklenmeyen durum
    def create_crud_tab(self, title, object_type):
        if object_type == "class":
            return self._create_class_management_tab(title)
        tab = QWidget()
        layout = QVBoxLayout(tab)
        header_label = QLabel(f"Kayıtlı {title}")
        apply_styles_from_config(header_label, ['VeriYonetimi', 'HeaderLabel'], self.visual_settings)
        # --- TÜM LİSTELER TABLOYA DÖNÜŞTÜRÜLDÜ ---
        list_widget = QTableWidget()
        list_widget.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows) # Satır seçimi
        list_widget.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection) # Tekli seçim
        list_widget.setSortingEnabled(True) # SIRALAMA ÖZELLİĞİ AKTİF
        # Sütun Başlıklarını Belirle
        if object_type == "teacher":
            list_widget.setColumnCount(4)
            list_widget.setHorizontalHeaderLabels(["ID", "Adı Soyadı", "Nöbet Günleri", "Branşı"])
        elif object_type == "course":
            list_widget.setColumnCount(7)
            list_widget.setHorizontalHeaderLabels(["ID", "Ders Adı", "Kısaltma", "Saat", "Branş", "Tip", "Zorluk Seviyesi"])
        elif object_type == "admin":
            list_widget.setColumnCount(3)
            list_widget.setHorizontalHeaderLabels(["ID", "Adı Soyadı", "Unvanı"])
        elif object_type == "classroom":
            list_widget.setColumnCount(4)
            list_widget.setHorizontalHeaderLabels(["ID", "Derslik Adı", "Tip", "Kapasite"])
        # Genel Tablo Ayarları
        list_widget.verticalHeader().setVisible(False) # Sol satır numaralarını gizle
        list_widget.horizontalHeader().setStretchLastSection(True)
        list_widget.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.ResizeToContents)
        # Listeyi ilgili değişkene ata
        setattr(self, f"{object_type}_list", list_widget)
        apply_styles_from_config(list_widget, ['VeriYonetimi', 'ListWidget'], self.visual_settings)
        # Çift tıklama ile düzenleme fonksiyonunu bağla
        list_widget.itemChanged.connect(lambda item: self.on_cell_changed(item, object_type))
        buttons = QHBoxLayout()
        add_btn, edit_btn, del_btn, save_btn = QPushButton(), QPushButton(), QPushButton(), QPushButton()        
        apply_styles_from_config(add_btn, ['VeriYonetimi', 'Buttons', 'AddButton'], self.visual_settings)
        apply_styles_from_config(edit_btn, ['VeriYonetimi', 'Buttons', 'EditButton'], self.visual_settings)
        apply_styles_from_config(del_btn, ['VeriYonetimi', 'Buttons', 'DeleteButton'], self.visual_settings)
        apply_styles_from_config(save_btn, ['VeriYonetimi', 'Buttons', 'SaveButton'], self.visual_settings)
        buttons.addWidget(add_btn); buttons.addWidget(edit_btn); buttons.addWidget(del_btn)
        buttons.addSpacing(20)
        buttons.addWidget(save_btn)
        buttons.addStretch()
        if object_type == "teacher": self.teacher_save_btn = save_btn; self.teacher_save_btn.clicked.connect(self._save_teachers)
        elif object_type == "course": self.course_save_btn = save_btn; self.course_save_btn.clicked.connect(self._save_courses)
        elif object_type == "admin": self.admin_save_btn = save_btn; self.admin_save_btn.clicked.connect(self._save_admins)
        elif object_type == "classroom": 
            self.classroom_save_btn = save_btn 
            self.classroom_save_btn.clicked.connect(self._save_classrooms)
        save_btn.setDisabled(True)
        add_btn.clicked.connect(lambda: self.add_item(object_type))
        edit_btn.clicked.connect(lambda: self.edit_item(object_type))
        del_btn.clicked.connect(lambda: self.delete_item(object_type))
        layout.addWidget(header_label)
        layout.addLayout(buttons)
        layout.addWidget(list_widget)
        return tab
    def on_cell_changed(self, item, object_type):
        """
        Tabloda bir hücre değiştiğinde (Enter veya Focus Out) çalışır.
        Validasyon (doğrulama) yapar; geçersizse eski değere döndürür.
        """
        row = item.row()
        col = item.column()
        table = item.tableWidget()
        # ID'yi 0. sütundan al
        try:
            id_item = table.item(row, 0)
            obj_id = int(id_item.text())
        except (ValueError, AttributeError):
            return 
        new_value = item.text().strip()
        # --- YARDIMCI FONKSİYON: HATALI GİRİŞİ GERİ AL ---
        def revert_change(old_value_str):
            table.blockSignals(True) # Sinyali durdur (sonsuz döngüyü önle)
            item.setText(str(old_value_str))
            table.blockSignals(False) # Sinyali aç
            # İsteğe bağlı: Kullanıcıya sesli/görsel uyarı verilebilir
            # print(f"Geçersiz giriş reddedildi. Eski değer: {old_value_str}")
        # --- DERS DÜZENLEME ---
        if object_type == "course":
            course = next((c for c in self.courses_temp if c.ders_id == obj_id), None)
            if course:
                if col == 1: 
                    course.ders_adi = new_value
                    self._set_courses_dirty(True)
                elif col == 2: 
                    course.kisaltma = new_value
                    self._set_courses_dirty(True)
                elif col == 3: # Saat (1-40 arası olmalı)
                    if new_value.isdigit() and 1 <= int(new_value) <= 40:
                        course.haftalik_saat = int(new_value)
                        self._set_courses_dirty(True)
                    else:
                        revert_change(course.haftalik_saat) # Geçersizse eski saati yaz
                elif col == 4: 
                    course.brans = new_value
                    self._set_courses_dirty(True)
                elif col == 5: # Tip (Metinsel)
                    course.kultur_dersi_mi = 1 if "Kültür" in new_value else 0
                    self._set_courses_dirty(True)
                elif col == 6: # ZORLUK SEVİYESİ (1-5 Arası Validasyon)
                    if new_value.isdigit():
                        val = int(new_value)
                        if 1 <= val <= 5: # <--- BURASI 1-5 OLARAK AYARLANDI
                            course.zorluk_seviyesi = val
                            self._set_courses_dirty(True)
                        else:
                            revert_change(course.zorluk_seviyesi) # Aralık dışı (örn: 9)
                    else:
                        revert_change(course.zorluk_seviyesi) # Sayı değil (örn: "a")
        # --- ÖĞRETMEN DÜZENLEME ---
        elif object_type == "teacher":
            teacher = next((t for t in self.teachers_temp if t.ogretmen_id == obj_id), None)
            if teacher:
                if col == 1: teacher.ad_soyad = new_value
                elif col == 2: teacher.nobet_gunleri = new_value 
                elif col == 3: teacher.brans = new_value
                self._set_teachers_dirty(True)
        # --- SINIF DÜZENLEME ---
        elif object_type == "class":
            sinif = next((c for c in self.classes_temp if c.sinif_id == obj_id), None)
            if sinif:
                if col == 2: # Seviye (1-12 arası)
                    if new_value.isdigit() and 1 <= int(new_value) <= 12:
                        sinif.seviye = int(new_value)
                        self._set_classes_dirty(True)
                    else:
                        revert_change(sinif.seviye)
                elif col == 3: 
                    sinif.sube = new_value
                    self._set_classes_dirty(True)
                elif col == 4: # Mevcut (1-200 arası)
                    if new_value.isdigit() and 1 <= int(new_value) <= 200:
                        sinif.ogrenci_sayisi = int(new_value)
                        self._set_classes_dirty(True)
                    else:
                        revert_change(sinif.ogrenci_sayisi)
        # --- DERSLİK DÜZENLEME ---
        elif object_type == "classroom":
            room = next((c for c in self.classrooms_temp if c.derslik_id == obj_id), None)
            if room:
                if col == 1: room.derslik_adi = new_value
                elif col == 2: room.derslik_tipi = new_value
                elif col == 3: # Kapasite
                    if new_value.isdigit() and 1 <= int(new_value) <= 500:
                        room.kapasite = int(new_value)
                        self._set_classrooms_dirty(True)
                    else:
                        revert_change(room.kapasite)
        # --- İDARECİ DÜZENLEME ---
        elif object_type == "admin":
            admin = next((a for a in self.admins_temp if a.idareci_id == obj_id), None)
            if admin:
                if col == 1: admin.ad_soyad = new_value
                elif col == 2: admin.unvan = new_value
                self._set_admins_dirty(True)
    # >>> " Sınıfa Ders Atama " sekmesinin arayüzünü oluşturur.
    def create_course_assignment_tab(self):
        tab = QWidget()
        layout = QHBoxLayout(tab)
        # --- Sol Bölüm: Sınıf Seçimi ve İşlemler ---
        class_selection_layout = QVBoxLayout()
        class_label = QLabel("Atama Yapılacak Sınıf:")
        apply_styles_from_config(class_label, ['Atamalar', 'SinifaDersAtama', 'Labels'], self.visual_settings)
        class_selection_layout.addWidget(class_label)
        self.assign_class_selector = QComboBox()
        apply_styles_from_config(self.assign_class_selector, ['Atamalar', 'SinifaDersAtama', 'ComboBox'], self.visual_settings)
        self.assign_class_selector.currentIndexChanged.connect(self.update_assignment_lists)
        class_selection_layout.addWidget(self.assign_class_selector)
        class_selection_layout.addSpacing(20)
        toplu_label = QLabel("Toplu Atama İşlemleri:")
        apply_styles_from_config(toplu_label, ['Atamalar', 'SinifaDersAtama', 'Labels'], self.visual_settings)
        class_selection_layout.addWidget(toplu_label)
        assign_buttons_layout = QHBoxLayout()
        common_assign_btn = QPushButton("Tüm Sınıflara Ata")
        common_assign_btn.setToolTip("Tüm sınıflara kendi seviyelerindeki ortak dersleri atar.")
        common_assign_btn.clicked.connect(self.assign_common_courses_handler)
        apply_styles_from_config(common_assign_btn, ['Atamalar', 'SinifaDersAtama', 'Buttons', 'TopluAtaMavi'], self.visual_settings)
        selected_assign_btn = QPushButton("Seçili Sınıfa Ata")
        selected_assign_btn.setToolTip("Sadece yukarıda seçili olan sınıfa ortak dersleri atar.")
        selected_assign_btn.clicked.connect(self.assign_common_courses_to_selected_class_handler)
        apply_styles_from_config(selected_assign_btn, ['Atamalar', 'SinifaDersAtama', 'Buttons', 'TopluAtaMavi'], self.visual_settings)
        assign_buttons_layout.addWidget(common_assign_btn)
        assign_buttons_layout.addWidget(selected_assign_btn)
        class_selection_layout.addLayout(assign_buttons_layout)
        class_selection_layout.addSpacing(20)
        temizle_label = QLabel("Temizleme İşlemleri:")
        apply_styles_from_config(temizle_label, ['Atamalar', 'SinifaDersAtama', 'Labels'], self.visual_settings)
        class_selection_layout.addWidget(temizle_label)
        clear_buttons_layout = QHBoxLayout()
        clear_all_btn = QPushButton("Tümünü Temizle")
        clear_all_btn.clicked.connect(self.clear_all_assignments)
        apply_styles_from_config(clear_all_btn, ['Atamalar', 'SinifaDersAtama', 'Buttons', 'TemizleKirmizi'], self.visual_settings)
        clear_selected_btn = QPushButton("Seçili Sınıfı Temizle")
        clear_selected_btn.clicked.connect(self.clear_assignments_for_selected_class)
        apply_styles_from_config(clear_selected_btn, ['Atamalar', 'SinifaDersAtama', 'Buttons', 'TemizleKirmizi'], self.visual_settings)
        clear_buttons_layout.addWidget(clear_all_btn)
        clear_buttons_layout.addWidget(clear_selected_btn)
        class_selection_layout.addLayout(clear_buttons_layout)
        class_selection_layout.addStretch() 
        # --- Orta Bölüm: Okuldaki Dersler Listesi ---
        available_courses_layout = QVBoxLayout()
        available_header = QLabel("Okuldaki Dersler")
        apply_styles_from_config(available_header, ['Atamalar', 'SinifaDersAtama', 'HeaderLabel'], self.visual_settings)
        available_courses_layout.addWidget(available_header)
        self.available_courses_list = QListWidget()
        self.available_courses_list.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        apply_styles_from_config(self.available_courses_list, ['Atamalar', 'SinifaDersAtama', 'ListWidget'], self.visual_settings)
        available_courses_layout.addWidget(self.available_courses_list)
        # --- Merkez Butonlar: Ata / Çıkar ---
        buttons_layout = QVBoxLayout()
        buttons_layout.addStretch()
        add_button = QPushButton()
        remove_button = QPushButton()
        apply_styles_from_config(add_button, ['Atamalar', 'SinifaDersAtama', 'Buttons', 'AtaYesil'], self.visual_settings)
        apply_styles_from_config(remove_button, ['Atamalar', 'SinifaDersAtama', 'Buttons', 'CikarKirmizi'], self.visual_settings)
        add_button.clicked.connect(self.assign_course_to_class)
        remove_button.clicked.connect(self.remove_course_from_class)
        buttons_layout.addWidget(add_button); buttons_layout.addWidget(remove_button)
        buttons_layout.addStretch()
        # --- Sağ Bölüm: Sınıfın Dersleri Listesi ---
        assigned_courses_layout = QVBoxLayout()
        assigned_header = QLabel("Sınıfın Aldığı Dersler")
        apply_styles_from_config(assigned_header, ['Atamalar', 'SinifaDersAtama', 'HeaderLabel'], self.visual_settings)
        assigned_courses_layout.addWidget(assigned_header)
        self.assigned_courses_list = QListWidget()
        self.assigned_courses_list.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        apply_styles_from_config(self.assigned_courses_list, ['Atamalar', 'SinifaDersAtama', 'ListWidget'], self.visual_settings)
        assigned_courses_layout.addWidget(self.assigned_courses_list)
        layout.addLayout(class_selection_layout, 2)
        layout.addLayout(available_courses_layout, 3)
        layout.addLayout(buttons_layout, 1)
        layout.addLayout(assigned_courses_layout, 3)       
        return tab
    # "Derse Öğretmen Atama" sekmesinin arayüzünü oluşturur.
    def create_teacher_assignment_tab(self):
        tab = QWidget()
        layout = QVBoxLayout(tab)
        top_layout = QHBoxLayout()
        label = QLabel("Öğretmen Ataması Yapılacak Sınıf:")
        apply_styles_from_config(label, ['Atamalar', 'DerseOgretmenAtama', 'Labels'], self.visual_settings)
        top_layout.addWidget(label)
        self.teacher_assign_class_selector = QComboBox()
        self.teacher_assign_class_selector.currentIndexChanged.connect(self.update_teacher_assignment_table)
        apply_styles_from_config(self.teacher_assign_class_selector, ['Atamalar', 'DerseOgretmenAtama', 'ComboBox'], self.visual_settings)
        top_layout.addWidget(self.teacher_assign_class_selector, 1)
        random_assign_btn = QPushButton("Tüm Sınıflara Rastgele Ata")
        random_btn_style = {"base": "StandartButon.base", "renk_temasi": "Yesil"}
        apply_styles_from_config(random_assign_btn, random_btn_style, self.visual_settings)
        random_assign_btn.clicked.connect(self.randomly_assign_teachers)
        top_layout.addWidget(random_assign_btn)
        clear_selected_btn = QPushButton("🗑️ Seçili Sınıfı Sıfırla")
        clear_selected_style = {"base": "StandartButon.base", "renk_temasi": "Turuncu"}
        apply_styles_from_config(clear_selected_btn, clear_selected_style, self.visual_settings)
        clear_selected_btn.setToolTip("Seçili sınıfın tüm öğretmen atamalarını siler")
        clear_selected_btn.clicked.connect(self.clear_selected_class_assignments)
        top_layout.addWidget(clear_selected_btn)
        clear_all_btn = QPushButton("🔴 TÜM Sınıfları Sıfırla")
        clear_all_style = {"base": "StandartButon.base", "renk_temasi": "Kirmizi"}
        apply_styles_from_config(clear_all_btn, clear_all_style, self.visual_settings)
        clear_all_btn.setToolTip("TÜM sınıfların tüm öğretmen atamalarını siler")
        clear_all_btn.clicked.connect(self.clear_all_class_assignments)
        top_layout.addWidget(clear_all_btn)
        self.assignment_table = QTableWidget()
        self.assignment_table.setColumnCount(2)
        self.assignment_table.setHorizontalHeaderLabels(["Ders", "Atanan Öğretmen"])
        apply_styles_from_config(self.assignment_table, ['Atamalar', 'DerseOgretmenAtama', 'TableWidget'], self.visual_settings)
        layout.addLayout(top_layout)
        layout.addWidget(self.assignment_table)
        return tab
    def create_teacher_lesson_list_tab(self):
        """Öğretmenlerin atanmış derslerini listeleyen sekme"""
        tab = QWidget()
        layout = QVBoxLayout(tab)
        # Üst bölüm - Öğretmen seçimi
        top_layout = QHBoxLayout()
        label = QLabel("Öğretmen Seçin:")
        apply_styles_from_config(label, ['Atamalar', 'DerseOgretmenAtama', 'Labels'], self.visual_settings)
        top_layout.addWidget(label)
        self.teacher_lesson_list_selector = QComboBox()
        apply_styles_from_config(self.teacher_lesson_list_selector, ['Atamalar', 'DerseOgretmenAtama', 'ComboBox'], self.visual_settings)
        self.teacher_lesson_list_selector.currentIndexChanged.connect(self.update_teacher_lesson_list)
        top_layout.addWidget(self.teacher_lesson_list_selector, 1)
        layout.addLayout(top_layout)
        # Tablo - Atanan dersler listesi
        self.teacher_lesson_table = QTableWidget()
        self.teacher_lesson_table.setColumnCount(3)
        self.teacher_lesson_table.setHorizontalHeaderLabels(["Sınıf", "Ders", "Haftalık Saat"])
        apply_styles_from_config(self.teacher_lesson_table, ['Atamalar', 'DerseOgretmenAtama', 'TableWidget'], self.visual_settings)
        layout.addWidget(self.teacher_lesson_table)
        # Toplam saat etiketi
        self.teacher_total_hours_label = QLabel("Toplam: 0 saat")
        apply_styles_from_config(self.teacher_total_hours_label, ['Atamalar', 'DerseOgretmenAtama', 'Labels'], self.visual_settings)
        self.teacher_total_hours_label.setAlignment(Qt.AlignmentFlag.AlignRight)
        layout.addWidget(self.teacher_total_hours_label)
        self._load_teachers_to_lesson_list()
        return tab
    def _load_teachers_to_lesson_list(self):
        """Öğretmenleri combobox'a yükler"""
        self.teacher_lesson_list_selector.clear()
        self.teacher_lesson_list_selector.addItem("Öğretmen Seçin", -1)
        # Veritabanı yoksa boş bırak
        try:
            teachers = database.get_all_teachers()
            for teacher in teachers:
                self.teacher_lesson_list_selector.addItem(
                    f"{teacher.ad_soyad} ({teacher.brans})", 
                    teacher.ogretmen_id
                )
        except (ConnectionError, Exception):
            # Veritabanı henüz yüklenmemiş, boş bırak
            pass
    def update_teacher_lesson_list(self):
        """Seçili öğretmenin atanmış derslerini gösterir"""
        # Veritabanı kontrolü
        try:
            database.get_db_connection()
        except (ConnectionError, Exception):
            self.teacher_lesson_table.setRowCount(0)
            self.teacher_total_hours_label.setText("Toplam: 0 saat")
            return
        teacher_id = self.teacher_lesson_list_selector.currentData()
        self.teacher_lesson_table.setRowCount(0)
        if teacher_id is None or teacher_id == -1:
            self.teacher_total_hours_label.setText("Toplam: 0 saat")
            return
        # Öğretmenin atandığı tüm sınıf-ders kombinasyonlarını bul
        all_classes = database.get_all_classes()
        all_courses = {c.ders_id: c for c in database.get_all_courses()}
        assignments = []
        total_hours = 0
        for class_obj in all_classes:
            courses_for_class = database.get_courses_for_class(class_obj.sinif_id)
            for course in courses_for_class:
                teacher_ids = database.get_teachers_for_class_course(class_obj.sinif_id, course.ders_id)
                if teacher_id in teacher_ids:
                    sinif_adi = f"{class_obj.seviye}/{class_obj.sube}"
                    assignments.append({
                        'sinif': sinif_adi,
                        'ders': course.ders_adi,
                        'saat': course.haftalik_saat
                    })
                    total_hours += course.haftalik_saat
        # Tabloyu doldur
        self.teacher_lesson_table.setRowCount(len(assignments))
        for row, assignment in enumerate(assignments):
            # Sınıf
            sinif_item = QTableWidgetItem(assignment['sinif'])
            sinif_item.setFlags(sinif_item.flags() & ~Qt.ItemFlag.ItemIsEditable)
            self.teacher_lesson_table.setItem(row, 0, sinif_item)
            # Ders
            ders_item = QTableWidgetItem(assignment['ders'])
            ders_item.setFlags(ders_item.flags() & ~Qt.ItemFlag.ItemIsEditable)
            self.teacher_lesson_table.setItem(row, 1, ders_item)
            # Saat
            saat_item = QTableWidgetItem(str(assignment['saat']))
            saat_item.setFlags(saat_item.flags() & ~Qt.ItemFlag.ItemIsEditable)
            saat_item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            self.teacher_lesson_table.setItem(row, 2, saat_item)
        # Sütun genişliklerini ayarla
        self.teacher_lesson_table.resizeColumnsToContents()
        self.teacher_lesson_table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        self.teacher_lesson_table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        self.teacher_lesson_table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.Fixed)
        self.teacher_lesson_table.setColumnWidth(2, 100)
        # Satır yükseklikleri
        for row in range(self.teacher_lesson_table.rowCount()):
            self.teacher_lesson_table.setRowHeight(row, 40)
        # Toplam saati güncelle
        self.teacher_total_hours_label.setText(f"Toplam: {total_hours} saat")
    def create_constraints_tab(self):
        # Ana sekme widget'ını oluştur
        constraints_tab_widget = QWidget()
        apply_styles_from_config(constraints_tab_widget, ['Kisitlamalar', 'TabContainer'], self.visual_settings)
        main_layout = QVBoxLayout(constraints_tab_widget)
        # Alt sekmeleri oluşturmak için bir QTabWidget kullan
        sub_tabs = QTabWidget()
        # JSON'dan az önce eklediğimiz stili bu alt sekmelere uygula
        apply_styles_from_config(sub_tabs, ['Kisitlamalar', 'SubTabWidget'], self.visual_settings)
        # Öğretmen ve Sınıf kısıtlamaları için ayrı alt sekmeler oluşturan fonksiyonları çağır
        sub_tabs.addTab(self.create_teacher_constraints_subtab(), "Öğretmen Kısıtlamaları")
        sub_tabs.addTab(self.create_class_constraints_subtab(), "Sınıf Kısıtlamaları")
        main_layout.addWidget(sub_tabs)
        return constraints_tab_widget
    # >>> Öğretmen Kısıtlama alt sekmesini oluşturur.   
    def create_teacher_constraints_subtab(self):
        tab = QWidget()
        layout = QVBoxLayout(tab)
        top_layout = QHBoxLayout()
        label = QLabel("Öğretmen Seçiniz:")
        apply_styles_from_config(label, ['Atamalar', 'DerseOgretmenAtama', 'Labels'], self.visual_settings)
        top_layout.addWidget(label)
        self.constraint_teacher_selector = QComboBox()
        self.constraint_teacher_selector.currentIndexChanged.connect(self.load_teacher_constraints)
        apply_styles_from_config(self.constraint_teacher_selector, ['Atamalar', 'DerseOgretmenAtama', 'ComboBox'], self.visual_settings)
        top_layout.addWidget(self.constraint_teacher_selector, 1)
        # --- YENİ: İşlem Modu Ekle ---
        self.teacher_mode_selector_label = QLabel("İşlem Modu:")
        apply_styles_from_config(self.teacher_mode_selector_label, ['Kisitlamalar', 'Labels'], self.visual_settings)
        top_layout.addWidget(self.teacher_mode_selector_label)
        self.teacher_constraint_mode_selector = QComboBox()
        self.teacher_constraint_mode_selector.addItems(["Müsait Değil", "Koordinatörlük Görevi"])
        apply_styles_from_config(self.teacher_constraint_mode_selector, ['Kisitlamalar', 'ComboBox'], self.visual_settings)
        top_layout.addWidget(self.teacher_constraint_mode_selector)
        # Başlangıçta MTAL için olanları gizle
        self.teacher_mode_selector_label.setVisible(False)
        self.teacher_constraint_mode_selector.setVisible(False)
        save_button = QPushButton()
        apply_styles_from_config(save_button, ['VeriYonetimi', 'Buttons', 'SaveButton'], self.visual_settings)
        save_button.setText(" Kısıtlamaları Kaydet")
        save_button.clicked.connect(self.save_teacher_constraints) # save_teacher_constraints'i çağırır
        top_layout.addWidget(save_button)
        # --- DÜZELTİLMİŞ BUTON ---
        clear_button = QPushButton()
        apply_styles_from_config(clear_button, ['VeriYonetimi', 'Buttons', 'DeleteButton'], self.visual_settings)
        clear_button.setText(" TÜM Kısıtlamaları Temizle")
        clear_button.setToolTip("TÜM öğretmenlerin meşgul saat kısıtlamalarını tek seferde temizler.")
        clear_button.clicked.connect(self._clear_ALL_teacher_constraints) # <<<--- DOĞRUSU BU
        top_layout.addWidget(clear_button)
        # --- DÜZELTİLMİŞ BUTON SONU ---
        layout.addLayout(top_layout)
        self.constraint_table = QTableWidget()
        self.setup_schedule_table(self.constraint_table)
        apply_styles_from_config(self.constraint_table, ['Kisitlamalar', 'ScheduleTable'], self.visual_settings)
        self.constraint_table.setItemDelegate(self.constraint_delegate)
        self.constraint_table.setSelectionMode(QAbstractItemView.SelectionMode.NoSelection)
        self.constraint_table.cellPressed.connect(self.on_teacher_constraint_press)         
        self.constraint_table.cellEntered.connect(self.on_teacher_constraint_cell_entered)
        self.constraint_table.viewport().releaseMouse = self.on_teacher_constraint_release
        layout.addWidget(self.constraint_table)
        return tab
    # >>> Sınıf Kısıtlama alt sekmesini oluşturur.
    def create_class_constraints_subtab(self):
        tab = QWidget()
        layout = QVBoxLayout(tab)
        top_layout = QHBoxLayout()
        label1 = QLabel("Sınıf Seçiniz:")
        apply_styles_from_config(label1, ['Kisitlamalar', 'Labels'], self.visual_settings)
        top_layout.addWidget(label1)
        self.constraint_class_selector = QComboBox()
        self.constraint_class_selector.currentIndexChanged.connect(self.load_class_constraints)
        apply_styles_from_config(self.constraint_class_selector, ['Kisitlamalar', 'ComboBox'], self.visual_settings) 
        top_layout.addWidget(self.constraint_class_selector, 2)
        label2 = QLabel("İşlem Modu:")
        apply_styles_from_config(label2, ['Kisitlamalar', 'Labels'], self.visual_settings)
        top_layout.addWidget(label2)
        self.constraint_lock_course_selector = QComboBox()
        self.constraint_lock_course_selector.setMinimumWidth(150)
        apply_styles_from_config(self.constraint_lock_course_selector, ['Kisitlamalar', 'ComboBox'], self.visual_settings)
        top_layout.addWidget(self.constraint_lock_course_selector, 2)
        save_button = QPushButton()
        save_btn_style = {"base": "StandartButon.base", **self.visual_settings.get("StandartButon", {}).get("renkler", {}).get("Koyu", {}), "label": "Kaydet"}
        apply_styles_from_config(save_button, save_btn_style, self.visual_settings)
        save_button.clicked.connect(self.save_class_constraints)
        top_layout.addWidget(save_button)
        self.tasimali_kisitlama_btn = QPushButton(" Taşımalı Kısıtlaması Uygula")
        apply_styles_from_config(
            self.tasimali_kisitlama_btn, 
            {"base": "StandartButon.base", "renk_temasi": "Mavi", "icon": "fa5s.bus"},
            self.visual_settings
        )
        self.tasimali_kisitlama_btn.setToolTip("Taşımalı eğitim için TÜM sınıfların son ders(ler)ini kapatır.")
        self.tasimali_kisitlama_btn.clicked.connect(self._apply_tasimali_kisitlama)
        self.tasimali_kisitlama_btn.setVisible(False) # Başlangıçta gizle
        top_layout.addWidget(self.tasimali_kisitlama_btn)
        clear_button = QPushButton()
        apply_styles_from_config(clear_button, ['VeriYonetimi', 'Buttons', 'DeleteButton'], self.visual_settings) # Kırmızı stil
        clear_button.setText(" TÜM Kısıtlamaları Temizle")
        clear_button.setToolTip("TÜM sınıfların kapalı saatlerini ve kilitli derslerini tek seferde temizler.")
        clear_button.clicked.connect(self._clear_ALL_class_constraints) # YENİ FONKSİYONA BAĞLA
        top_layout.addWidget(clear_button)
        layout.addLayout(top_layout)
        self.class_constraint_table = QTableWidget()
        self.setup_schedule_table(self.class_constraint_table)
        apply_styles_from_config(self.class_constraint_table, ['Kisitlamalar', 'ScheduleTable'], self.visual_settings) # <<< EKLENDİ
        self.class_constraint_table.setItemDelegate(self.constraint_delegate)
        self.class_constraint_table.setSelectionMode(QAbstractItemView.SelectionMode.NoSelection)
        self.class_constraint_table.cellPressed.connect(self.on_class_constraint_press)
        self.class_constraint_table.cellEntered.connect(self.on_class_constraint_cell_entered)
        self.class_constraint_table.viewport().releaseMouse = self.on_class_constraint_release
        layout.addWidget(self.class_constraint_table)
        return tab
    def on_class_constraint_press(self, row, column):
        if column == 0:
            self.is_dragging_constraint = False
            return
        class_id = self.constraint_class_selector.currentData()
        if class_id is None or class_id == -1:
            self.show_themed_messagebox('warning', "Uyarı", "Lütfen önce bir sınıf seçin.")
            return
        self.is_dragging_constraint = True
        table = self.class_constraint_table
        item = table.item(row, column)
        if item is None:
            item = QTableWidgetItem("")
            table.setItem(row, column, item)
        lock_course_id_or_mode = self.constraint_lock_course_selector.currentData()
        current_data = item.data(Qt.ItemDataRole.UserRole)
        current_bg = item.background().color()
        if lock_course_id_or_mode == "staj_gunu":
            # STAJ Modu: Tüm satırı boya veya sil
            # (cell_entered'da tüm satırı boyamak zor, o yüzden press'te yapalım)
            is_painting = current_data != "staj_gunu"
            self.drag_paint_mode = "paint_staj" if is_painting else "erase_staj"
            # Tüm satırı (günü) boya/sil
            for c_idx in range(1, table.columnCount()):
                self.on_class_constraint_cell_entered(row, c_idx)
            self.is_dragging_constraint = False # Staj modu tek tıkla çalışır, sürüklemeye gerek yok
        elif isinstance(lock_course_id_or_mode, int) and lock_course_id_or_mode != -1:
            # Ders Kilitleme Modu
            if current_data == lock_course_id_or_mode:
                self.drag_paint_mode = "erase_lock"
            elif current_data is None or current_data == "": # Sadece boşsa
                self.drag_paint_mode = "paint_lock"
            else:
                self.drag_paint_mode = None
        else:
            # Saat Kapatma Modu
            if current_data == "class_closed":
                self.drag_paint_mode = "erase"
            elif current_data is None or current_data == "": # Sadece boşsa
                self.drag_paint_mode = "paint"
            else:
                self.drag_paint_mode = None
        if self.is_dragging_constraint: # Sadece staj değilse normal sürüklemeyi başlat
            self.on_class_constraint_cell_entered(row, column)
    def on_class_constraint_cell_entered(self, row, column):
        if not self.is_dragging_constraint or self.drag_paint_mode is None: return
        table = self.class_constraint_table
        lock_selector = self.constraint_lock_course_selector
        item = table.item(row, column)
        if item is None:
            item = QTableWidgetItem("")
            table.setItem(row, column, item)
        current_data = item.data(Qt.ItemDataRole.UserRole)
        # --- YENİ MODLAR ---
        if self.drag_paint_mode == "paint_lock":
            if current_data is None or current_data == "":
                course_id = lock_selector.currentData()
                course_text = lock_selector.currentText().split(" ")[1] # "Kilitle: KISALTMA"
                item.setText(course_text)
                item.setData(Qt.ItemDataRole.UserRole, course_id)
                item.setBackground(self.locked_lesson_color)
        elif self.drag_paint_mode == "erase_lock":
            course_id = lock_selector.currentData()
            if current_data == course_id:
                item.setText("")
                item.setData(Qt.ItemDataRole.UserRole, None)
                item.setBackground(QColor("white"))
        elif self.drag_paint_mode == "paint": # Saat Kapatma
            if current_data is None or current_data == "":
                item.setData(Qt.ItemDataRole.UserRole, "class_closed")
                item.setBackground(self.class_constraint_color)
        elif self.drag_paint_mode == "erase": # Saat Açma
            if current_data == "class_closed":
                item.setData(Qt.ItemDataRole.UserRole, None)
                item.setBackground(QColor("white"))
        elif self.drag_paint_mode == "paint_staj": # Staj Günü Boyama
            if current_data is None or current_data == "":
                item.setData(Qt.ItemDataRole.UserRole, "staj_gunu")
                item.setBackground(self.staj_gunu_color)
                item.setText("STAJ")
        elif self.drag_paint_mode == "erase_staj": # Staj Günü Silme
            if current_data == "staj_gunu":
                item.setData(Qt.ItemDataRole.UserRole, None)
                item.setBackground(QColor("white"))
                item.setText("")
    def on_class_constraint_release(self, event):
        self.is_dragging_constraint = False
        self.drag_paint_mode = None
    def _clear_ALL_teacher_constraints(self):
        """TÜM öğretmenlerin kısıtlamalarını DOĞRUDAN VERİTABANINDAN temizler."""
        reply = self.show_themed_messagebox(
            'question',
            "Onay",
            "TÜM öğretmenlerin meşgul saat kısıtlamalarını temizlemek istediğinizden emin misiniz?\n\nBu işlem geri alınamaz!",
            buttons=QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            default_button=QMessageBox.StandardButton.No
        )
        if reply == QMessageBox.StandardButton.Yes:
            try:
                # 1. Veritabanındaki TÜM kayıtları temizle
                database.clear_all_teacher_busy_slots()
                # 2. Ana "Kaydet" butonunu (Veri Yönetimi) aktif ETME
                # 3. Değişikliği hafızaya (temp list) yansıtmak için durumu yeniden yükle
                self._load_teachers_state()
                # 4. Mevcut seçili öğretmenin arayüzünü (tablosunu) yenile (boş göstermek için)
                self.load_teacher_constraints()
                self.show_themed_messagebox('information', "Başarılı", "Tüm öğretmen kısıtlamaları veritabanından temizlendi.") # <<< YENİ
            except Exception as e:
                self.show_themed_messagebox('critical', "Hata", "Öğretmen kısıtlamaları temizlenirken hata oluştu:", informative_text=str(e)) # <<< YENİ
    def _clear_ALL_class_constraints(self):
        """TÜM sınıfların kısıtlamalarını (kapalı saatler ve kilitli dersler) DOĞRUDAN VERİTABANINDAN temizler."""
        reply = self.show_themed_messagebox(
            'question',
            "Onay",
            "TÜM sınıfların kapalı saatlerini VE kilitli derslerini temizlemek istediğinizden emin misiniz?\n\nBu işlem geri alınamaz!",
            buttons=QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            default_button=QMessageBox.StandardButton.No
        ) # <<< YENİ        
        if reply == QMessageBox.StandardButton.Yes:
            try:
                # 1. Veritabanındaki TÜM kayıtları temizle (Bu zaten doğruydu)
                database.clear_all_class_constraints_and_locks()
                # 2. Ana "Kaydet" butonunu (Veri Yönetimi) aktif ETME
                # self._set_classes_dirty(True) <<<--- KALDIRILDI
                # 3. Değişikliği hafızaya (temp list) yansıtmak için durumu yeniden yükle
                self._load_classes_state()
                # 4. Mevcut seçili sınıfın arayüzünü (tablosunu) yenile
                self.load_class_constraints()
                self.show_themed_messagebox('information', "Başarılı", "Tüm sınıf kısıtlamaları ve kilitli dersler temizlendi.") # <<< YENİ
            except Exception as e:
                # QMessageBox.critical(self, "Hata", f"Sınıf kısıtlamaları temizlenirken hata oluştu:\n{e}") # <<< ESKİ
                self.show_themed_messagebox('critical', "Hata", "Sınıf kısıtlamaları temizlenirken hata oluştu:", informative_text=str(e)) # <<< YENİ
    def _apply_tasimali_kisitlama(self):
        """
        Taşımalı eğitim için TÜM sınıfların son N dersini kapatır.
        (STİLİZE EDİLMİŞ QInputDialog - Düzeltilmiş Sürüm v2)
        """
        print("Taşımalı eğitim kısıtlaması uygulama başlatıldı...")
        # 1. Ayarlardan maksimum ders saatini al
        max_periods = self.num_schedule_periods
        if max_periods <= 0:
            self.show_themed_messagebox('critical', "Hata", "Günlük ders saati ayarı (num_schedule_periods) bulunamadı.")
            return
        # 2. Seçenekleri oluştur
        items = ["1 Saat", "2 Saat", "3 Saat"]
        if max_periods > 10:
            items.extend(["4 Saat", "5 Saat"])
        # --- STİLİZE EDİLMİŞ DİYALOG BAŞLANGICI ---
        dialog = QInputDialog(self)
        dialog.setWindowTitle("Taşımalı Kısıtlaması")
        dialog.setLabelText("TÜM sınıflar için son kaç ders saati kapatılsın?")
        dialog.setComboBoxItems(items)
        dialog.setComboBoxEditable(False)
        dialog.setModal(True)
        try:
            # 1. Ana renkleri al
            bg_color = self.visual_settings.get('AppContainer', {}).get('MainWindow', {}).get('background-color', '#FFFFFF')
            # DÜZELTME: Etiket rengini SABİT SİYAH yap
            label_color = '#000000' 
            # 2. ÖNCE ana diyalog penceresinin stilini ayarla
            # (Bu, alt bileşenler için varsayılan stil olacak)
            dialog_qss = f"""
                QInputDialog {{
                    background-color: {bg_color};
                }}
                QInputDialog QLabel {{
                    color: {label_color};
                    font-weight: bold;
                    font-size: 11pt;
                }}
            """
            dialog.setStyleSheet(dialog_qss)
            # 3. SONRA alt bileşenleri (ComboBox, Butonlar) BUL
            combo_box = dialog.findChild(QComboBox)
            # QInputDialog'un içindeki QDialogButtonBox'ı bul
            button_box = dialog.findChild(QDialogButtonBox)
            ok_button = button_box.button(QDialogButtonBox.StandardButton.Ok)
            cancel_button = button_box.button(QDialogButtonBox.StandardButton.Cancel)
            # 4. Alt bileşenlere KENDİ ÖZEL STİLLERİNİ uygula
            # (Bu, dialog_qss'teki varsayılanları ezecektir)
            if combo_box:
                apply_styles_from_config(combo_box, ['ProgramSayfasi', 'ComboBox'], self.visual_settings)
            if ok_button:
                apply_styles_from_config(ok_button, {"base": "StandartButon.base", "renk_temasi": "Mavi"}, self.visual_settings)
            if cancel_button:
                apply_styles_from_config(cancel_button, {"base": "StandartButon.base", "renk_temasi": "Kirmizi"}, self.visual_settings)
        except Exception as e:
            print(f"Taşımalı diyalogu stillenirken hata: {e}")
            import traceback
            traceback.print_exc()
        # 5. Diyalogu çalıştır
        ok = dialog.exec() == QDialog.DialogCode.Accepted
        item = dialog.textValue()
        # --- STİLİZE EDİLMİŞ DİYALOG SONU ---
        if not ok or not item:
            return # Kullanıcı iptal etti
        # 6. Kalan mantık (KOD AYNI)
        try:
            num_hours_to_close = int(item.split(' ')[0])
        except ValueError:
            return
        reply = self.show_themed_messagebox(
            'question',
            "Onay",
            f"Emin misiniz?\n\nBu işlem, veritabanındaki TÜM sınıfların (mevcut {len(self.classes_temp)} sınıf) son {num_hours_to_close} ders saatini 'Kapalı Saat' olarak işaretleyecektir.\n\n(Mevcut 'Kapalı Saat' ayarlarının üzerine yazılacaktır!)",
            buttons=QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            default_button=QMessageBox.StandardButton.No
        )
        if reply == QMessageBox.StandardButton.No:
            return
        periods_to_close_indices = [str(i) for i in range(max_periods - num_hours_to_close, max_periods)]
        if not periods_to_close_indices:
            self.show_themed_messagebox('warning', "Hata", "Kapatılacak saat aralığı hesaplanamadı.")
            return
        periods_to_close_str = ",".join(periods_to_close_indices)
        days_indices = range(self.num_schedule_days)
        final_constraint_str = ";".join([f"{day_idx}:{periods_to_close_str}" for day_idx in days_indices])
        print(f"Uygulanacak kısıtlama metni: {final_constraint_str}")
        try:
            updated_count = 0
            for sinif in self.classes_temp:
                sinif.kapali_saatler = final_constraint_str
                database.update_class(sinif)
                updated_count += 1
            self._load_classes_state() 
            self.load_class_constraints() 
            self.show_themed_messagebox('information', "Başarılı",
                f"{updated_count} adet sınıfın son {num_hours_to_close} saati taşımalı eğitim için kapatıldı.")
        except Exception as e:
            self.show_themed_messagebox('critical', "Kritik Hata", 
                "Taşımalı kısıtlamaları uygulanırken bir hata oluştu:",
                informative_text=str(e))
            import traceback
            traceback.print_exc()
    def save_class_constraints(self):
        """
        (GÜNCELLENDİ) Sınıf kısıtlamalarını (Kilitli, Kapalı, Staj)
        DOĞRUDAN VERİTABANINA kaydeder.
        """
        class_id = self.constraint_class_selector.currentData()
        if class_id is None or class_id == -1:
            self.show_themed_messagebox('warning', "Uyarı", "Kaydetmek için lütfen bir sınıf seçin.")
            return
        table = self.class_constraint_table
        # ... (kilitli ders sayısını kontrol etme bloğu - BU KOD AYNI KALIYOR) ...
        locked_lessons_to_check = []
        locked_counts = {} # {ders_id: kilitlenen_saat_sayisi}
        error_messages = []
        for r in range(table.rowCount()):
            for c in range(1, table.columnCount()):
                item = table.item(r, c)
                if item and item.background().color().name() == self.locked_lesson_color.name(): #
                    ders_id = item.data(Qt.ItemDataRole.UserRole)
                    if ders_id:
                        locked_lessons_to_check.append((ders_id, r, c - 1))
                        locked_counts[ders_id] = locked_counts.get(ders_id, 0) + 1
        for ders_id, count in locked_counts.items():
            course = self.courses_temp_map.get(ders_id)
            if course:
                if count > course.haftalik_saat: #
                    error_messages.append(
                        f"'{course.ders_adi}' ({course.kisaltma}) dersi {course.haftalik_saat} saatliktir, "
                        f"ancak siz {count} saat kilitlemeye çalıştınız."
                    )
            else:
                error_messages.append(f"ID:{ders_id} olan ders bilgisi bulunamadı.")
        if error_messages:
            # QMessageBox.warning(self, "Kayıt Hatası", ...) # <<< ESKİ
            self.show_themed_messagebox(
                'warning',
                "Kayıt Hatası",
                "Aşağıdaki sorunlar nedeniyle kısıtlamalar kaydedilemedi:",
                informative_text="\n".join(error_messages)
            ) # <<< YENİ
            return 
        try:
            kapali_saatler_parts = []
            staj_gunleri_parts = []
            locked_lessons = []
            for day_idx in range(table.rowCount()):
                kapali_slots = []
                staj_slots = []
                for col_idx in range(1, table.columnCount()):
                    item = table.item(day_idx, col_idx)
                    if not item: continue
                    data = item.data(Qt.ItemDataRole.UserRole)
                    if data == "class_closed":
                        kapali_slots.append(str(col_idx - 1))
                    elif data == "staj_gunu":
                        staj_slots.append(str(col_idx - 1))
                    elif isinstance(data, int) and data > 0: # Kilitli Ders ID'si
                        locked_lessons.append((data, day_idx, col_idx - 1))
                if kapali_slots:
                    kapali_saatler_parts.append(f"{day_idx}:{','.join(kapali_slots)}")
                if staj_slots:
                    staj_gunleri_parts.append(f"{day_idx}:{','.join(staj_slots)}")
            kapali_saatler_str = ";".join(kapali_saatler_parts)
            staj_gunleri_str = ";".join(staj_gunleri_parts)
            # Hafızadaki (temp) sınıf nesnesini bul ve güncelle
            sinif_to_update = next(c for c in self.classes_temp if c.sinif_id == class_id)
            sinif_to_update.kapali_saatler = kapali_saatler_str
            sinif_to_update.staj_gunleri = staj_gunleri_str
            # Doğrudan Veritabanını Güncelle
            database.update_class(sinif_to_update)
            # Kilitli Dersleri Veritabanına Kaydet
            database.save_locked_lessons_for_class(class_id, locked_lessons)
            # Başarılı kayıttan sonra, tüm listeleri veritabanıyla senkronize et
            self._load_classes_state()
            self.load_class_constraints() 
            self.show_themed_messagebox('information', "Başarılı", "Sınıf kısıtlamaları (Kapalı Saatler, Staj ve Kilitli Dersler) veritabanına başarıyla kaydedildi.")
        except StopIteration:
            self.show_themed_messagebox('warning', "Uyarı", "Lütfen önce 'Veri Yönetimi' sekmesinden bu sınıfı kaydedin.")
        except Exception as e:
            self.show_themed_messagebox('critical', "Hata", "Kısıtlamalar kaydedilirken bir hata oluştu:", informative_text=str(e))
# >>> Çizelge Oluştur sekmesini oluşturur.  
    # main.py -> create_scheduler_run_tab fonksiyonunu bununla değiştirin:
    def create_scheduler_run_tab(self):
        tab = QWidget()
        layout = QVBoxLayout(tab)
        # 1. Başlık ve Seçim Butonları
        top_header_layout = QVBoxLayout()
        header_label = QLabel("Programını Oluşturmak İstediğiniz Sınıfları Seçin:")
        apply_styles_from_config(header_label, ['CizelgeOlustur', 'HeaderLabel'], self.visual_settings)
        top_header_layout.addWidget(header_label)
        buttons_layout = QHBoxLayout()
        select_all_btn = QPushButton("Tümünü Seç")
        deselect_all_btn = QPushButton("Seçimi Kaldır")
        apply_styles_from_config(select_all_btn, {"base": "StandartButon.base", "renk_temasi": "Gri"}, self.visual_settings)
        apply_styles_from_config(deselect_all_btn, {"base": "StandartButon.base", "renk_temasi": "Gri"}, self.visual_settings)
        select_all_btn.clicked.connect(lambda: self._toggle_all_selection_in_list(self.scheduler_class_list, True))
        deselect_all_btn.clicked.connect(lambda: self._toggle_all_selection_in_list(self.scheduler_class_list, False))
        buttons_layout.addWidget(select_all_btn)
        buttons_layout.addWidget(deselect_all_btn)
        buttons_layout.addStretch()
        top_header_layout.addLayout(buttons_layout)
        layout.addLayout(top_header_layout)
        # --- ORTA BÖLÜM: AYARLAR ve LİSTE ---
        middle_content_layout = QHBoxLayout()
        # --- SOL TARAF: Sadeleştirilmiş Ayarlar ---
        settings_group = QGroupBox("Dağıtım Motoru Ayarları")
        settings_layout = QGridLayout()
        # 1. Hesaplama Süresi
        settings_layout.addWidget(QLabel("Hesaplama Süresi (Saniye):"), 0, 0)
        time_container = QWidget()
        time_layout = QVBoxLayout(time_container)
        time_layout.setContentsMargins(0, 0, 0, 0)
        self.sched_time_label = QLabel("300 sn (Garson Ordusu Modu)")
        self.sched_time_label.setStyleSheet("font-weight: bold; color: #2c3e50;")
        self.sched_time_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.sched_time_slider = QSlider(Qt.Orientation.Horizontal)
        self.sched_time_slider.setMinimum(60)
        self.sched_time_slider.setMaximum(1200) # 20 dakikaya kadar
        self.sched_time_slider.setValue(300)
        self.sched_time_slider.setTickPosition(QSlider.TickPosition.TicksBelow)
        self.sched_time_slider.setTickInterval(60)
        self.sched_time_slider.valueChanged.connect(self._update_sched_time_label)
        time_layout.addWidget(self.sched_time_label)
        time_layout.addWidget(self.sched_time_slider)
        settings_layout.addWidget(time_container, 0, 1)
        # 2. Günlük Limit (Hala geçerli)
        settings_layout.addWidget(QLabel("Öğretmen Günlük Max Ders:"), 1, 0)
        self.sched_daily_limit_spin = QSpinBox()
        self.sched_daily_limit_spin.setRange(2, 16)
        self.sched_daily_limit_spin.setValue(10)
        settings_layout.addWidget(self.sched_daily_limit_spin, 1, 1)
        # Bilgilendirme Notu
        info_label = QLabel(
            "ℹ️ <b>Bilgi:</b> Yeni nesil <b>'Garson Ordusu'</b> (Paralel İşlem) motoru aktiftir.<br>"
            "Bilgisayarınızın tüm gücü kullanılarak, milyonlarca olasılık aynı anda taranır.<br>"
            "Çakışma kontrolleri, blok bütünlüğü ve kısıtlamalar <u>otomatik ve zorunlu</u> olarak uygulanır."
        )
        info_label.setWordWrap(True)
        info_label.setStyleSheet("color: #555; font-size: 11px; margin-top: 20px;")
        settings_layout.addWidget(info_label, 2, 0, 1, 2)
        # Boşluk doldurucu
        settings_layout.setRowStretch(3, 1)
        settings_group.setLayout(settings_layout)
        apply_styles_from_config(settings_group, ['CizelgeOlustur', 'GroupBox'], self.visual_settings)
        middle_content_layout.addWidget(settings_group, 3) 
        # --- SAĞ TARAF: SINIF LİSTESİ ---
        right_list_layout = QVBoxLayout()
        list_header = QLabel("Sınıf Listesi")
        apply_styles_from_config(list_header, ['CizelgeOlustur', 'HeaderLabel'], self.visual_settings)
        right_list_layout.addWidget(list_header)
        self.scheduler_class_list = QListWidget()
        apply_styles_from_config(self.scheduler_class_list, ['VeriYonetimi', 'ListWidget'], self.visual_settings)
        self.scheduler_class_list.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        right_list_layout.addWidget(self.scheduler_class_list)
        middle_content_layout.addLayout(right_list_layout, 2)
        layout.addLayout(middle_content_layout)
        # --- EN ALT: PROGRAMI OLUŞTUR BUTONU ---
        generate_button = QPushButton(" GARSON ORDUSUNU BAŞLAT") # İsmi güncelledik
        gen_btn_style = {"base": "StandartButon.base", "renk_temasi": "Yesil", "icon": "fa5s.rocket", "font-size": 16, "padding": "15px"}
        apply_styles_from_config(generate_button, gen_btn_style, self.visual_settings)
        generate_button.clicked.connect(self.run_scheduler)
        layout.addWidget(generate_button)
        return tab
    def _update_sched_time_label(self, value):
        """Slider hareket ettiğinde süre etiketini ve durumunu günceller."""
        durum = ""
        if value <= 60:
            durum = "(Hızlı)"
            self.sched_time_label.setStyleSheet("font-weight: bold; color: #e67e22;") # Turuncu
        elif value <= 180:
            durum = "(Optimum)"
            self.sched_time_label.setStyleSheet("font-weight: bold; color: #27ae60;") # Yeşil
        else:
            durum = "(Derinlemesine)"
            self.sched_time_label.setStyleSheet("font-weight: bold; color: #2980b9;") # Mavi
        self.sched_time_label.setText(f"{value} sn {durum}")
    def toggle_spread_lessons(self, state):
        """Öğretmen yorgunluğu kapatıldığında 'dersleri dağıt' seçeneğini aç"""
        if state == Qt.CheckState.Unchecked.value:
            # Yorgunluk kontrolü kapalı → Dağıtma kuralını etkinleştir
            self.rule_spread_lessons.setEnabled(True)
            self.rule_spread_lessons.setChecked(True)
        else:
            # Yorgunluk kontrolü açık → Dağıtma kuralını devre dışı bırak
            self.rule_spread_lessons.setEnabled(False)
            self.rule_spread_lessons.setChecked(False)
    def setup_schedule_table(self, table_widget):
        """(GÜNCELLENDİ) Tabloyu, ayarlanan gün ve saat sayılarına/verilerine göre dinamik olarak ayarlar."""
        table_widget.clear()
        # Ayarlardan gün ve saat sayısını al
        num_days = self.num_schedule_days
        num_periods = self.num_schedule_periods
        gunler_base = ["PZTS", "SALI", "ÇARŞ", "PERŞ", "CUMA", "CMTS", "PAZR"]
        gunler = gunler_base[:num_days] 
        # --- YENİ KOD: Saat başlıklarını self.period_times_list'ten al ---
        header_labels = ["GÜN"]
        # Başlık fontunu ayarla (çok satırlı başlıklar için)
        header_font = QFont()
        header_font.setPointSize(8)
        table_widget.horizontalHeader().setFont(header_font)
        for i in range(num_periods):
            try:
                # self.period_times_list'ten saatleri al
                start_time = self.period_times_list[i][0]
                end_time = self.period_times_list[i][1]
                # Başlığı 3 satırlı yap: "1. Ders\n08:00\n08:40"
                header_text = f"{i+1}. Ders\n{start_time}\n{end_time}"
            except (IndexError, TypeError):
                # Hata olursa (liste eksikse vb.) varsayılanı kullan
                header_text = f"{i+1}. Ders"
            header_labels.append(header_text)
        # --- YENİ KOD SONU ---
        table_widget.setRowCount(num_days)
        table_widget.setColumnCount(num_periods + 1) # +1 Gün sütunu için
        table_widget.setHorizontalHeaderLabels(header_labels)
        # Gün satır başlıkları (Bu kısım aynı)
        for row, gun in enumerate(gunler):
            gun_item = QTableWidgetItem(gun)
            font = gun_item.font()
            font.setBold(True)
            font.setPointSize(8)
            gun_item.setFont(font)
            gun_item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            gun_item.setFlags(gun_item.flags() & ~Qt.ItemFlag.ItemIsEditable)
            table_widget.setItem(row, 0, gun_item)
        table_widget.verticalHeader().setVisible(False)
        table_widget.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        table_widget.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        # Başlıkların içeriğe göre sığması için yüksekliği ayarla
        table_widget.horizontalHeader().setMinimumSectionSize(30)
        # 3 satırlık metin için yüksekliği manuel olarak 45'e zorla
        table_widget.horizontalHeader().setFixedHeight(45) 
        # Boş hücreleri oluştur (Bu kısım aynı)
        for row in range(num_days):
            for col in range(1, num_periods + 1):
                item = QTableWidgetItem("")
                item.setFlags(item.flags() & ~Qt.ItemFlag.ItemIsEditable)
                table_widget.setItem(row, col, item)
    def _create_schedule_page(self, scene, view, page_title_str, schedule_table, selector, name_label, date_label, teacher_label=None, total_lessons_label=None, legend_table=None):
        scene.addRect(0, 0, self.PAGE_WIDTH, self.PAGE_HEIGHT, QPen(Qt.GlobalColor.lightGray), QBrush(Qt.GlobalColor.white))
        def add_widget_to_scene(widget, x, y, width=None, height=None):
            if width: widget.setFixedWidth(width)
            if height: widget.setFixedHeight(height)
            proxy = scene.addWidget(widget)
            proxy.setPos(x, y)
            return proxy
        okul_adi = QLabel("MEYDANBAŞI MESLEKİ VE TEKNİK ANADOLU LİSESİ", alignment=Qt.AlignmentFlag.AlignCenter)
        apply_styles_from_config(okul_adi, ['ProgramSayfasi', 'PageTitle'], self.visual_settings)
        add_widget_to_scene(okul_adi, 0, 30, width=self.PAGE_WIDTH)
        sayfa_basligi = QLabel(page_title_str, alignment=Qt.AlignmentFlag.AlignCenter)
        apply_styles_from_config(sayfa_basligi, ['ProgramSayfasi', 'PageSubtitle'], self.visual_settings)
        add_widget_to_scene(sayfa_basligi, 0, 60, width=self.PAGE_WIDTH)
        apply_styles_from_config(name_label, ['ProgramSayfasi', 'InfoLabel'], self.visual_settings)
        add_widget_to_scene(name_label, 40, 100)
        if teacher_label:
            apply_styles_from_config(teacher_label, ['ProgramSayfasi', 'InfoLabel'], self.visual_settings)
            add_widget_to_scene(teacher_label, 40, 125)
        control_container = QWidget()
        apply_styles_from_config(control_container, ['ProgramSayfasi', 'ControlContainer'], self.visual_settings)
        control_layout = QHBoxLayout(control_container)
        control_layout.setContentsMargins(0,0,0,0)
        selector.setMinimumWidth(250)
        apply_styles_from_config(selector, ['ProgramSayfasi', 'ComboBox'], self.visual_settings)
        selector.view().window().setWindowFlags(Qt.WindowType.Popup)
        control_layout.addWidget(selector)
        control_container.adjustSize()
        add_widget_to_scene(control_container, self.PAGE_WIDTH - control_container.width() - 40, 95)
        apply_styles_from_config(date_label, ['ProgramSayfasi', 'InfoLabel'], self.visual_settings)
        date_label.adjustSize()
        add_widget_to_scene(date_label, self.PAGE_WIDTH - date_label.width() - 40, 125)
        table_x, table_y, table_width, table_height = 40, 170, self.PAGE_WIDTH - 80, 400
        apply_styles_from_config(schedule_table, ['ProgramSayfasi', 'ScheduleTable'], self.visual_settings)
        add_widget_to_scene(schedule_table, table_x, table_y, width=table_width, height=table_height)
        current_y = table_y + table_height + 20
        if total_lessons_label:
            apply_styles_from_config(total_lessons_label, ['ProgramSayfasi', 'InfoLabel'], self.visual_settings)
            add_widget_to_scene(total_lessons_label, table_x, current_y)
            current_y += 30
        p_legend = None
        if legend_table:
            apply_styles_from_config(legend_table, ['ProgramSayfasi', 'LegendTable'], self.visual_settings)
            p_legend = add_widget_to_scene(legend_table, table_x, current_y, width=table_width)
        buttons_container = QWidget()
        apply_styles_from_config(buttons_container, ['ProgramSayfasi', 'ButtonsContainer'], self.visual_settings)
        buttons_layout = QHBoxLayout(buttons_container)
        buttons_layout.setContentsMargins(0,0,0,0)
        save_button = QPushButton()
        print_button = QPushButton()
        save_btn_style = {"base": "StandartButon.base", **self.visual_settings.get("StandartButon",{}).get("renkler",{}).get("Koyu",{}), **self.visual_settings.get("ProgramSayfasi",{}).get("Buttons",{}).get("Kaydet",{})}
        print_btn_style = {"base": "StandartButon.base", **self.visual_settings.get("StandartButon",{}).get("renkler",{}).get("Gri",{}), **self.visual_settings.get("ProgramSayfasi",{}).get("Buttons",{}).get("Yazdir",{})}
        apply_styles_from_config(save_button, save_btn_style, self.visual_settings)
        apply_styles_from_config(print_button, print_btn_style, self.visual_settings)
        buttons_layout.addWidget(save_button)
        buttons_layout.addWidget(print_button)
        buttons_container.adjustSize()
        imza_y_pos = self.PAGE_HEIGHT - 80
        buttons_y_pos = imza_y_pos - buttons_container.height() - 10
        buttons_x_pos = self.PAGE_WIDTH - buttons_container.width() - 60
        add_widget_to_scene(buttons_container, buttons_x_pos, buttons_y_pos)
        m_yardimcisi_label = QLabel("Ahmet ARİ\nMüdür Yardımcısı", alignment=Qt.AlignmentFlag.AlignCenter)
        mudur_label = QLabel("Hüseyin MAT\nOkul Müdürü", alignment=Qt.AlignmentFlag.AlignCenter)
        apply_styles_from_config(m_yardimcisi_label, ['ProgramSayfasi', 'SignatureLabel'], self.visual_settings)
        apply_styles_from_config(mudur_label, ['ProgramSayfasi', 'SignatureLabel'], self.visual_settings)
        p_m_yardimcisi = add_widget_to_scene(m_yardimcisi_label, 60, imza_y_pos)
        p_mudur = add_widget_to_scene(mudur_label, 0, imza_y_pos)
        p_mudur.setPos(self.PAGE_WIDTH - p_mudur.size().width() - 60, imza_y_pos)
        return { "save_button": save_button, "print_button": print_button, "p_legend": p_legend, "p_m_yardimcisi": p_m_yardimcisi, "p_mudur": p_mudur }
    # main.py dosyasındaki mevcut create_class_schedule_tab fonksiyonunu silip bunu yapıştırın:
    def create_class_schedule_tab(self):
        self.class_schedule_tab_content_widget = QWidget()
        apply_styles_from_config(self.class_schedule_tab_content_widget, ['AppContainer', 'MainWindow'], self.visual_settings)
        layout = QVBoxLayout(self.class_schedule_tab_content_widget)
        layout.setContentsMargins(20, 20, 20, 20)
        apply_styles_from_config(self.class_schedule_title_label, ['ProgramSayfasi', 'PageTitle'], self.visual_settings)
        self.class_schedule_title_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(self.class_schedule_title_label)
        layout.addSpacing(15)
        # --- 2. Adım: Üst Kontrol ve Bilgi Paneli ---
        top_panel_layout = QHBoxLayout()
        # Sol Panel: Bilgi etiketleri
        left_info_layout = QVBoxLayout()
        self.schedule_class_name_label = QLabel("Sınıfın Adı: [Seçilmedi]")
        self.schedule_class_teacher_label = QLabel("Sınıf Rehber Öğretmeni: [Belirtilmemiş]")
        apply_styles_from_config(self.schedule_class_name_label, ['ProgramSayfasi', 'InfoLabel'], self.visual_settings)
        apply_styles_from_config(self.schedule_class_teacher_label, ['ProgramSayfasi', 'InfoLabel'], self.visual_settings)
        left_info_layout.addWidget(self.schedule_class_name_label)
        left_info_layout.addWidget(self.schedule_class_teacher_label)
        left_info_layout.addStretch()
        # Sağ Panel: Kontrol elemanları
        right_control_layout = QVBoxLayout()
        self.schedule_date_label = QLabel("Tarih: ")
        self.schedule_class_selector = QComboBox()
        self.schedule_class_selector.currentIndexChanged.connect(self._on_schedule_class_changed)
        apply_styles_from_config(self.schedule_date_label, ['ProgramSayfasi', 'InfoLabel'], self.visual_settings)
        apply_styles_from_config(self.schedule_class_selector, ['ProgramSayfasi', 'ComboBox'], self.visual_settings)
        right_control_layout.addWidget(self.schedule_date_label)
        right_control_layout.addWidget(self.schedule_class_selector)
        right_control_layout.addStretch()
        top_panel_layout.addLayout(left_info_layout, 2)
        top_panel_layout.addLayout(right_control_layout, 1)
        top_panel_layout.addStretch()
        # Butonları en sağa ekle
        save_button = QPushButton()
        print_button = QPushButton()
        apply_styles_from_config(save_button, ['VeriYonetimi', 'Buttons', 'SaveButton'], self.visual_settings)
        save_button.setText(" Kaydet")
        apply_styles_from_config(print_button, {"base": "StandartButon.base", "renk_temasi": "Gri", **self.visual_settings.get("ProgramSayfasi",{}).get("Buttons",{}).get("Yazdir",{})}, self.visual_settings)
        save_button.clicked.connect(self.save_solution)
        print_button.clicked.connect(self.handle_print_class_schedule)        
        validate_button = QPushButton()
        apply_styles_from_config(
            validate_button, 
            {
                "base": "StandartButon.base", 
                "renk_temasi": "Mavi",  # Stili Mavi olarak ayarlandı
                "label": " Programı Test Et", 
                "icon": "fa5s.check-circle", 
                "tooltip": "Tüm programları çakışma ve eksiklere karşı kontrol et"
            }, 
            self.visual_settings
        )
        validate_button.clicked.connect(self._run_schedule_validation)
        top_panel_layout.addWidget(save_button)
        top_panel_layout.addWidget(print_button)
        top_panel_layout.addWidget(validate_button)
        print_all_button = QPushButton()
        print_all_style = {
            "base": "StandartButon.base", 
            "renk_temasi": "Mavi",  # Farklı bir renk
            "label": " Tüm Sınıfları Yazdır", 
            "icon": "fa5s.print"
        }
        apply_styles_from_config(print_all_button, print_all_style, self.visual_settings)
        print_all_button.setToolTip("Tüm sınıfların programlarını (her biri ayrı A4 sayfa) yazdırır.")
        print_all_button.clicked.connect(self.handle_print_ALL_class_schedules) # YENİ FONKSİYON
        top_panel_layout.addWidget(print_all_button)
        excel_button = QPushButton()
        excel_btn_style = {
            "base": "StandartButon.base", 
            "renk_temasi": "Yesil", # Excel yeşili
            "label": " Excel'e Aktar", 
            "icon": "fa5s.file-excel"
        }
        apply_styles_from_config(excel_button, excel_btn_style, self.visual_settings)
        excel_button.setToolTip("Görüntülenen sınıf programını Excel'e aktarır.")
        excel_button.clicked.connect(self._export_class_schedule_to_excel)
        top_panel_layout.addWidget(excel_button)
        excel_all_button = QPushButton()
        excel_all_style = {
            "base": "StandartButon.base", 
            "renk_temasi": "Yesil",
            "label": " Tüm Sınıfları Aktar (Tek Dosya)",
            "icon": "fa5s.file-excel"
        }
        apply_styles_from_config(excel_all_button, excel_all_style, self.visual_settings)
        excel_all_button.setToolTip("TÜM sınıfların programlarını tek bir Excel dosyasına, her sınıf ayrı bir sekme olacak şekilde aktarır.") # <<< DEĞİŞİKLİK
        excel_all_button.clicked.connect(self._export_ALL_class_schedules_to_excel)
        top_panel_layout.addWidget(excel_all_button)
        layout.addLayout(top_panel_layout)
        self.class_schedule_table = QTableWidget()
        self.class_schedule_table.setStyleSheet("QTableWidget::item { padding: 0px; margin: 0px; }")
        apply_styles_from_config(self.class_schedule_table, ['ProgramSayfasi', 'ScheduleTable'], self.visual_settings)
        layout.addWidget(self.class_schedule_table) # Stretch faktörü yok, yüksekliği kendi belirleyecek
        # --- 4. Adım: Alt Bilgi Paneli (Toplam Ders ve Lejant) ---
        bottom_panel_layout = QHBoxLayout()
        self.total_lessons_label = QLabel("TOPLAM DERS SAYISI: 0")
        apply_styles_from_config(self.total_lessons_label, ['ProgramSayfasi', 'InfoLabel'], self.visual_settings)
        self.class_schedule_legend = QTableWidget()
        apply_styles_from_config(self.class_schedule_legend, ['ProgramSayfasi', 'LegendTable'], self.visual_settings)
        self.setup_legend_table(self.class_schedule_legend)
        # --- YENİ EKLENEN KISIM: FARE TAKİBİ VE SİNYAL BAĞLANTISI ---
        self.class_schedule_legend.setMouseTracking(True) # Fare hareketlerini izle
        self.class_schedule_legend.itemEntered.connect(self._on_legend_item_entered) # Üzerine gelince çalış
        # -----------------------------------------------------------
        bottom_panel_layout.addWidget(self.total_lessons_label)
        bottom_panel_layout.addSpacing(20)
        bottom_panel_layout.addWidget(self.class_schedule_legend, 1)
        layout.addLayout(bottom_panel_layout)
        layout.addSpacing(30)       
        # --- 5. Adım: İmza Bölümünü Ekle ---
        signature_layout = QHBoxLayout()       
        # Müdür Yardımcısı Alanı
        yardimci_layout = QVBoxLayout()
        yardimci_layout.setSpacing(0)
        self.class_sig_yardimci_selector = NoScrollComboBox()
        apply_styles_from_config(self.class_sig_yardimci_selector, ['ProgramSayfasi', 'ComboBox'], self.visual_settings)
        yardimci_label = QLabel("Müdür Yardımcısı", alignment=Qt.AlignmentFlag.AlignCenter)
        apply_styles_from_config(yardimci_label, ['ProgramSayfasi', 'SignatureLabel'], self.visual_settings)
        yardimci_layout.addWidget(self.class_sig_yardimci_selector)
        yardimci_layout.addWidget(yardimci_label)
        # Okul Müdürü Alanı
        mudur_layout = QVBoxLayout()
        mudur_layout.setSpacing(0)
        self.class_sig_mudur_selector = NoScrollComboBox()
        apply_styles_from_config(self.class_sig_mudur_selector, ['ProgramSayfasi', 'ComboBox'], self.visual_settings)
        mudur_label = QLabel("Okul Müdürü", alignment=Qt.AlignmentFlag.AlignCenter)
        apply_styles_from_config(mudur_label, ['ProgramSayfasi', 'SignatureLabel'], self.visual_settings)
        mudur_layout.addWidget(self.class_sig_mudur_selector)
        mudur_layout.addWidget(mudur_label)
        # --- DÜZELTME BURADA ---
        signature_layout.addLayout(yardimci_layout) # addWidget yerine addLayout kullanılıyor
        signature_layout.addStretch()
        signature_layout.addLayout(mudur_layout)   # addWidget yerine addLayout kullanılıyor
        layout.addLayout(signature_layout)
        return self.class_schedule_tab_content_widget    
    def create_teacher_schedule_tab(self):
        tab = QWidget()
        apply_styles_from_config(tab, ['AppContainer', 'MainWindow'], self.visual_settings)
        layout = QVBoxLayout(tab)
        layout.setContentsMargins(20, 20, 20, 20)
        apply_styles_from_config(self.teacher_schedule_title_label, ['ProgramSayfasi', 'PageTitle'], self.visual_settings)
        self.teacher_schedule_title_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(self.teacher_schedule_title_label)
        layout.addSpacing(15)
        # --- Üst Bilgi Paneli (GÜNCELLENMİŞ) ---
        info_panel_layout = QGridLayout() # Daha esnek konumlandırma için GridLayout kullanalım
        # Sol taraf etiketleri
        self.schedule_teacher_name_label = QLabel("Adı Soyadı           :") # Hizalama için boşluklar
        apply_styles_from_config(self.schedule_teacher_name_label, ['ProgramSayfasi', 'InfoLabel'], self.visual_settings)
        self.schedule_teacher_guidance_label = QLabel("Sınıf Rehber Öğrt. :") # Yeni etiket
        apply_styles_from_config(self.schedule_teacher_guidance_label, ['ProgramSayfasi', 'InfoLabel'], self.visual_settings)
        info_panel_layout.addWidget(self.schedule_teacher_name_label, 0, 0) # Satır 0, Sütun 0
        info_panel_layout.addWidget(self.schedule_teacher_guidance_label, 1, 0) # Satır 1, Sütun 0
        # Sağ taraf etiketleri ve seçici
        self.teacher_schedule_date_label = QLabel("Tarih                :")
        apply_styles_from_config(self.teacher_schedule_date_label, ['ProgramSayfasi', 'InfoLabel'], self.visual_settings)
        self.teacher_schedule_duty_label = QLabel("Nöbet Günü           :") # Yeni etiket (Placeholder)
        apply_styles_from_config(self.teacher_schedule_duty_label, ['ProgramSayfasi', 'InfoLabel'], self.visual_settings)
        self.schedule_teacher_selector = QComboBox() # Seçici aynı
        self.schedule_teacher_selector.currentIndexChanged.connect(lambda: (self.update_teacher_schedule_page_info(self.schedule_teacher_selector.currentData()), self.refresh_schedule_table(self.schedule_teacher_selector.currentData(), 'teacher')))
        apply_styles_from_config(self.schedule_teacher_selector, ['ProgramSayfasi', 'ComboBox'], self.visual_settings)
        info_panel_layout.addWidget(self.teacher_schedule_date_label, 0, 2, Qt.AlignmentFlag.AlignRight) # Satır 0, Sütun 2 (Sağa Yaslı)
        info_panel_layout.addWidget(self.teacher_schedule_duty_label, 1, 2, Qt.AlignmentFlag.AlignRight) # Satır 1, Sütun 2 (Sağa Yaslı)
        info_panel_layout.addWidget(self.schedule_teacher_selector, 2, 2) # Satır 2, Sütun 2
        # Ortadaki sütunu esneterek sağ ve solu ayır
        info_panel_layout.setColumnStretch(1, 1)
        layout.addLayout(info_panel_layout)
        # --- Üst Bilgi Paneli Sonu ---
        # Ana Tablo (Aynı)
        self.teacher_schedule_table = ScheduleTableWidget(main_window=self)
        self.teacher_schedule_table.setStyleSheet("QTableWidget::item { padding: 0px; margin: 0px; }")
        apply_styles_from_config(self.teacher_schedule_table, ['ProgramSayfasi', 'ScheduleTable'], self.visual_settings)
        layout.addWidget(self.teacher_schedule_table)
        # --- Alt Panel (Toplam Ders ve Buton/İmzalar) (GÜNCELLENMİŞ) ---
        bottom_layout = QHBoxLayout()
        # Toplam Ders Sayısı Etiketi (Yeni)
        self.teacher_total_lessons_label = QLabel("TOPLAM DERS SAYISI : 0")
        apply_styles_from_config(self.teacher_total_lessons_label, ['ProgramSayfasi', 'InfoLabel'], self.visual_settings)
        bottom_layout.addWidget(self.teacher_total_lessons_label, alignment=Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignBottom) # Sola ve alta yasla
        bottom_layout.addStretch() # Ortayı esnet
        # Sağdaki Butonlar ve İmzalar (Aynı yapı, sadece Y konumu kalktı)
        buttons_and_signatures_layout = QVBoxLayout()
        action_buttons_layout = QHBoxLayout()
        save_button = QPushButton()
        print_button = QPushButton()
        # ... (Buton stilleri ve bağlantıları aynı) ...
        save_btn_style = {"base": "StandartButon.base", **self.visual_settings.get("StandartButon",{}).get("renkler",{}).get("Koyu",{}), **self.visual_settings.get("ProgramSayfasi",{}).get("Buttons",{}).get("Kaydet",{})}
        print_btn_style = {"base": "StandartButon.base", **self.visual_settings.get("StandartButon",{}).get("renkler",{}).get("Gri",{}), **self.visual_settings.get("ProgramSayfasi",{}).get("Buttons",{}).get("Yazdir",{})}
        apply_styles_from_config(save_button, save_btn_style, self.visual_settings)
        apply_styles_from_config(print_button, print_btn_style, self.visual_settings)
        save_button.clicked.connect(self.save_solution)
        print_button.clicked.connect(self.handle_print_teacher_schedule)
        action_buttons_layout.addStretch()
        action_buttons_layout.addWidget(save_button)
        action_buttons_layout.addWidget(print_button)
        print_all_teacher_button = QPushButton()
        print_all_teacher_style = {
            "base": "StandartButon.base", 
            "renk_temasi": "Mavi", # Farklı bir renk
            "label": " Tüm Öğretmenleri Yazdır", 
            "icon": "fa5s.print"
        }
        apply_styles_from_config(print_all_teacher_button, print_all_teacher_style, self.visual_settings)
        print_all_teacher_button.setToolTip("Tüm öğretmen programlarını (her biri ayrı A4 sayfa, tek kopya) yazdırır.")
        print_all_teacher_button.clicked.connect(self.handle_print_ALL_teacher_schedules) # YENİ FONKSİYON
        action_buttons_layout.addWidget(print_all_teacher_button)
        print_master_html_button = QPushButton()
        print_master_style = {
            "base": "StandartButon.base", 
            "renk_temasi": "Koyu", # Farklı bir renk
            "label": " Ana Tablo (HTML)", 
            "icon": "fa5s.table"
        }
        apply_styles_from_config(print_master_html_button, print_master_style, self.visual_settings)
        print_master_html_button.setToolTip("TÜM öğretmenleri tek bir ana tabloda (HTML/Yatay) yazdırır.\nBu, mevcut yazdırma sisteminden bağımsız çalışır.")
        print_master_html_button.clicked.connect(self.handle_print_MASTER_SCHEDULE_HTML) # <<< YENİ FONKSİYON
        action_buttons_layout.addWidget(print_master_html_button)
        excel_button = QPushButton()
        excel_btn_style = {
            "base": "StandartButon.base", 
            "renk_temasi": "Yesil", # Excel yeşili
            "label": " Excel'e Aktar", 
            "icon": "fa5s.file-excel"
        }
        apply_styles_from_config(excel_button, excel_btn_style, self.visual_settings)
        excel_button.setToolTip("Görüntülenen öğretmen programını Excel'e aktarır.")
        excel_button.clicked.connect(self._export_teacher_schedule_to_excel)
        action_buttons_layout.addWidget(excel_button)
        excel_all_button = QPushButton()
        excel_all_style = {
            "base": "StandartButon.base", 
            "renk_temasi": "Yesil",
            "label": " Tüm Öğretmenleri Aktar (Tek Dosya)",
            "icon": "fa5s.file-excel"
        }
        apply_styles_from_config(excel_all_button, excel_all_style, self.visual_settings)
        excel_all_button.setToolTip("TÜM öğretmenlerin programlarını tek bir Excel dosyasına, her öğretmen ayrı bir sekme olacak şekilde aktarır.") # <<< DEĞİŞİKLİK
        excel_all_button.clicked.connect(self._export_ALL_teacher_schedules_to_excel)
        action_buttons_layout.addWidget(excel_all_button)
        buttons_and_signatures_layout.addLayout(action_buttons_layout)
        buttons_and_signatures_layout.addSpacing(20) # Butonlar ve imzalar arası boşluk
        signature_layout = QHBoxLayout()
        # ... (Müdür Yardımcısı ve Müdür seçicileri/etiketleri aynı) ...
        yardimci_layout = QVBoxLayout(); yardimci_layout.setSpacing(0)
        self.teacher_sig_yardimci_selector = NoScrollComboBox()
        apply_styles_from_config(self.teacher_sig_yardimci_selector, ['ProgramSayfasi', 'ComboBox'], self.visual_settings)
        yardimci_label = QLabel("Müdür Yardımcısı", alignment=Qt.AlignmentFlag.AlignCenter)
        apply_styles_from_config(yardimci_label, ['ProgramSayfasi', 'SignatureLabel'], self.visual_settings)
        yardimci_layout.addWidget(self.teacher_sig_yardimci_selector); yardimci_layout.addWidget(yardimci_label)
        mudur_layout = QVBoxLayout(); mudur_layout.setSpacing(0)
        self.teacher_sig_mudur_selector = NoScrollComboBox()
        apply_styles_from_config(self.teacher_sig_mudur_selector, ['ProgramSayfasi', 'ComboBox'], self.visual_settings)
        mudur_label = QLabel("Okul Müdürü", alignment=Qt.AlignmentFlag.AlignCenter)
        apply_styles_from_config(mudur_label, ['ProgramSayfasi', 'SignatureLabel'], self.visual_settings)
        mudur_layout.addWidget(self.teacher_sig_mudur_selector); mudur_layout.addWidget(mudur_label)
        signature_layout.addLayout(yardimci_layout)
        signature_layout.addStretch() # İmzalar arasını aç
        signature_layout.addLayout(mudur_layout)
        buttons_and_signatures_layout.addLayout(signature_layout)
        bottom_layout.addLayout(buttons_and_signatures_layout) # Sağa ve alta yasla
        layout.addLayout(bottom_layout)
        # --- Alt Panel Sonu ---
        return tab
    def _toggle_all_selection_in_list(self, list_widget, select):
        """Bir QListWidget içindeki tüm öğeleri seçer veya seçimini kaldırır."""
        for i in range(list_widget.count()):
            list_widget.item(i).setSelected(select)
    def _update_selector(self, selector, items, placeholder_text, text_provider, data_provider):
        """
        Genel amaçlı QComboBox güncelleme fonksiyonu.
        :param selector: Güncellenecek QComboBox widget'ı.
        :param items: Menüyü dolduracak nesnelerin listesi (örn: [Ogretmen, ...]).
        :param placeholder_text: İlk satırda görünecek metin (örn: "Öğretmen Seçiniz...").
        :param text_provider: Listedeki her bir nesneden görüntülenecek metni alan bir fonksiyon.
        :param data_provider: Listedeki her bir nesneden veri (ID) alan bir fonksiyon.
        """
        current_id = selector.currentData()
        selector.blockSignals(True)
        selector.clear()
        selector.addItem(placeholder_text, -1)
        for item in items:
            selector.addItem(text_provider(item), data_provider(item))
        index = selector.findData(current_id)
        if index != -1:
            selector.setCurrentIndex(index)
        else:
            selector.setCurrentIndex(0)
        selector.blockSignals(False)
    def _load_teachers_state(self):
        self.teachers_original = database.get_all_teachers()
        self.teachers_temp = deepcopy(self.teachers_original)
        self.teachers_temp_map = {t.ogretmen_id: t for t in self.teachers_temp}
        self.update_teacher_list()
    def _load_courses_state(self):
        self.courses_original = database.get_all_courses()
        self.courses_temp = deepcopy(self.courses_original)
        self.courses_temp_map = {c.ders_id: c for c in self.courses_temp}
        self.update_course_list()
    def _load_classes_state(self):
        self.classes_original = database.get_all_classes()
        self.classes_temp = deepcopy(self.classes_original)
        self.classes_temp_map = {c.sinif_id: c for c in self.classes_temp}
        self.update_class_list()
    def _set_teachers_dirty(self, dirty=True):
        """Öğretmenler sekmesinde değişiklik yapıldığını işaretler ve butonları günceller."""
        if hasattr(self, 'teacher_save_btn'):
            self.teacher_save_btn.setDisabled(not dirty)
    def _set_courses_dirty(self, dirty=True):
        """Dersler sekmesinde değişiklik yapıldığını işaretler ve butonu günceller."""
        if hasattr(self, 'course_save_btn'):
            self.course_save_btn.setDisabled(not dirty)
    def _set_classes_dirty(self, dirty=True):
        """Sınıflar sekmesinde değişiklik yapıldığını işaretler ve butonu günceller."""
        if hasattr(self, 'class_save_btn'):
            self.class_save_btn.setDisabled(not dirty)
    def _check_branch_constraint_conflicts(self) -> List[str]:
        """
        Kaydetmeden önce, aynı branştaki öğretmenlerin kritik yoğunlukta çakışıp çakışmadığını kontrol eder.
        Belirlenen eşik (yarısından fazlası) aşılırsa hata listesi döndürür.
        """
        print("Kritik branş kısıtlama çakışmaları kontrol ediliyor...")
        # 1. Her öğretmenin "tam gün" meşgul olduğu günleri ayrıştır
        # (num_schedule_periods ayarını dikkate alır)
        all_periods_set = set(range(self.num_schedule_periods))
        teacher_full_day_constraints: Dict[int, Set[int]] = {}
        for teacher in self.teachers_temp:
            constraints_by_day: Dict[int, Set[int]] = {}
            if not teacher.musait_degil:
                teacher_full_day_constraints[teacher.ogretmen_id] = set()
                continue
            try:
                for part in teacher.musait_degil.split(';'):
                    if ':' not in part: continue
                    day_str, slots_str = part.split(':')
                    day_idx = int(day_str)
                    if day_idx not in constraints_by_day:
                        constraints_by_day[day_idx] = set()
                    for slot_str in slots_str.split(','):
                        if slot_str.strip().isdigit():
                            constraints_by_day[day_idx].add(int(slot_str.strip()))
            except Exception as e:
                print(f"Uyarı: Öğretmen {teacher.ad_soyad} için kısıtlama ayrıştırma hatası: {e}")
                continue
            # Hangi günlerin "tamamen" kapalı olduğunu bul
            full_busy_days = set()
            for day_idx, slots in constraints_by_day.items():
                # Eğer o gün için girilen kısıtlama sayısı, günlük toplam ders saatine eşit veya fazlaysa
                # (veya setler tam eşleşiyorsa) o gün tam kapalı sayılır.
                if len(slots) >= self.num_schedule_periods:
                    full_busy_days.add(day_idx)
            teacher_full_day_constraints[teacher.ogretmen_id] = full_busy_days
        # 2. Öğretmenleri branşlarına göre grupla
        teachers_by_branch: Dict[str, List[int]] = {}
        for teacher in self.teachers_temp:
            if not teacher.brans: continue # Branşı olmayanları atla
            if teacher.brans not in teachers_by_branch:
                teachers_by_branch[teacher.brans] = []
            teachers_by_branch[teacher.brans].append(teacher.ogretmen_id)
        # 3. Çakışmaları ve eşikleri kontrol et
        errors: List[str] = []
        # Not: Bu liste, setup_schedule_table'daki gunler_base ile eşleşmelidir
        day_names_full = ["Pazartesi", "Salı", "Çarşamba", "Perşembe", "Cuma", "Cumartesi", "Pazar"]
        for branch, teacher_ids in teachers_by_branch.items():
            N = len(teacher_ids)
            if N <= 1: continue # 1 öğretmende çakışma olmaz
            # Eşik Değerini Hesapla (floor(N/2) + 1)
            # Sizin mantığınızla tam olarak eşleşir:
            # N=4 (Çift): (4//2)+1 = 3 (Eşik 3)
            # N=5 (Tek): (5//2)+1 = 2+1 = 3 (Eşik 3)
            # N=3 (Tek): (3//2)+1 = 1+1 = 2 (Eşik 2)
            threshold = (N // 2) + 1
            # Her gün için çakışan öğretmen sayısını say
            for day_idx in range(self.num_schedule_days):
                conflicting_teacher_count = 0
                conflicting_teachers_names = []
                for teacher_id in teacher_ids:
                    # O öğretmenin o gün tam gün kısıtlaması var mı?
                    if day_idx in teacher_full_day_constraints.get(teacher_id, set()):
                        conflicting_teacher_count += 1
                        conflicting_teachers_names.append(self.teachers_temp_map[teacher_id].ad_soyad)
                # Eşik aşıldı mı?
                if conflicting_teacher_count >= threshold:
                    day_name = day_names_full[day_idx] if day_idx < len(day_names_full) else f"Gün {day_idx+1}"
                    error_msg = (
                        f"<b>Branş: {branch}</b> ({N} öğretmen) - <b>{day_name} Günü</b><br>"
                        f"&nbsp;&nbsp;Gerekli eşik: {threshold} öğretmen.<br>"
                        f"&nbsp;&nbsp;Tespit edilen: {conflicting_teacher_count} öğretmen bu günün tamamında müsait değil.<br>"
                        f"&nbsp;&nbsp;<i>(Öğretmenler: {', '.join(sorted(conflicting_teachers_names))})</i>"
                    )
                    errors.append(error_msg)
        if errors:
            print(f"Kritik çakışma tespiti tamamlandı. {len(errors)} adet sorun bulundu.")
        return errors
    def _save_teachers(self):
        """Geçici öğretmen listesindeki değişiklikleri API aracılığıyla veritabanına kaydeder."""
        # --- Kısıtlama Kontrolü (Bu kısım aynı kalır) ---
        constraint_errors = self._check_branch_constraint_conflicts()
        if constraint_errors:
            error_title = "Kayıt Engellendi: Ciddi Kısıtlama Çakışması"
            error_message = ("Aşağıdaki branşlarda, öğretmenlerin yarısından fazlası aynı günün tamamında müsait değil. "
                             "Bu durum, ders programının oluşturulmasını imkansız hale getirebilir.\n\n"
                             "<hr>" + "<br><br>".join(constraint_errors) +
                             "<hr><br>Lütfen 'Kısıtlamalar' sekmesinden bu öğretmenlerin meşguliyetlerini düzeltin ve tekrar kaydedin.")
            report_dialog = ValidationReportDialog(error_message, self)
            report_dialog.setWindowTitle(error_title)
            report_dialog.exec()
            return
        # --- Database ile Kaydetme ---
        try:
            original_ids = {t.ogretmen_id for t in self.teachers_original}
            temp_ids = {t.ogretmen_id for t in self.teachers_temp}
            temp_teachers_map = {t.ogretmen_id: t for t in self.teachers_temp}
            # 1. Silinenleri Bul
            deleted_ids = original_ids - temp_ids
            for teacher_id in deleted_ids:
                if teacher_id >= 0: database.delete_teacher(teacher_id)
            # 2. Eklenenleri ve Güncellenenleri Bul
            for teacher_id, temp_teacher in temp_teachers_map.items():
                if temp_teacher.ogretmen_id < 0:
                    new_id = database.add_teacher(temp_teacher)
                    if new_id: temp_teacher.ogretmen_id = new_id
                elif temp_teacher.ogretmen_id in original_ids:
                    original_teacher = next(t for t in self.teachers_original if t.ogretmen_id == temp_teacher.ogretmen_id)
                    # TÜM ALANLARI KONTROL ET
                    if (original_teacher.ad_soyad != temp_teacher.ad_soyad or
                        original_teacher.brans != temp_teacher.brans or
                        original_teacher.musait_degil != temp_teacher.musait_degil or
                        original_teacher.nobet_gunleri != temp_teacher.nobet_gunleri or
                        original_teacher.belletmen_mi != temp_teacher.belletmen_mi or
                        original_teacher.koordinatorluk_saatleri != temp_teacher.koordinatorluk_saatleri):
                        database.update_teacher(temp_teacher)
            self.show_themed_messagebox('information', "Başarılı", "Değişiklikler başarıyla kaydedildi.")
        except Exception as e:
            self.show_themed_messagebox('critical', "Kayıt Hatası", "Hata:", informative_text=str(e))
        finally:
            try:
                self.teachers_temp = database.get_all_teachers()
                self.teachers_original = deepcopy(self.teachers_temp)
                self.teachers_temp_map = {t.ogretmen_id: t for t in self.teachers_temp}
                self.update_teacher_list()
                self._set_teachers_dirty(False)
                self.update_constraint_teacher_selector()
                self.update_schedule_teacher_selector()
                self.update_teacher_assignment_table()
                self._sync_teachers_to_duty_manager()
            except Exception: pass
    def _save_courses(self):
        """Dersleri kaydederken isim çakışmalarını kontrol eder."""
        try:
            # 1. KONTROL: Liste içi tekrar
            seen_names = set()
            duplicates_in_list = []
            for c in self.courses_temp:
                name_key = c.ders_adi.strip().upper()
                if name_key in seen_names: duplicates_in_list.append(c.ders_adi)
                seen_names.add(name_key)
            if duplicates_in_list:
                self.show_themed_messagebox('warning', "Tekrarlayan Kayıt", f"Aynı isimli dersler var:\n" + "\n".join(set(duplicates_in_list)))
                return
            # 2. KONTROL: Veritabanı çakışması
            all_db_courses = database.get_all_courses()
            db_course_map = {c.ders_adi.strip().upper(): c.ders_id for c in all_db_courses}
            conflict_courses = []
            for temp_c in self.courses_temp:
                name_key = temp_c.ders_adi.strip().upper()
                if name_key in db_course_map:
                    existing_id = db_course_map[name_key]
                    if temp_c.ders_id < 0 or (temp_c.ders_id != existing_id):
                        conflict_courses.append(temp_c.ders_adi)
            if conflict_courses:
                self.show_themed_messagebox('warning', "Kayıt Çakışması", f"İsimler veritabanında zaten mevcut:\n" + "\n".join(set(conflict_courses)))
                return
            # --- 3. KAYDETME İŞLEMİ ---
            original_ids = {c.ders_id for c in self.courses_original}
            temp_ids = {c.ders_id for c in self.courses_temp}
            temp_courses_map = {c.ders_id: c for c in self.courses_temp}
            # Silinenler
            deleted_ids = original_ids - temp_ids
            for course_id in deleted_ids:
                if course_id >= 0: database.delete_course(course_id)
            # Eklenenler ve Güncellenenler
            for course_id, temp_course in temp_courses_map.items():
                if temp_course.ders_id < 0:
                    new_id = database.add_course(temp_course)
                    if new_id: temp_course.ders_id = new_id
                elif temp_course.ders_id in original_ids:
                    original_course = next(c for c in self.courses_original if c.ders_id == temp_course.ders_id)
                    # Değerleri güvenli bir şekilde al
                    orig_blok = getattr(original_course, 'blok_butunlugu_sart', 0)
                    temp_blok = getattr(temp_course, 'blok_butunlugu_sart', 0)
                    orig_zorluk = getattr(original_course, 'zorluk_seviyesi', 1)
                    temp_zorluk = getattr(temp_course, 'zorluk_seviyesi', 1)
                    # DEĞİŞİKLİK KONTROLÜ (Zorluk Seviyesi Eklendi)
                    if (original_course.ders_adi != temp_course.ders_adi or
                        original_course.kisaltma != temp_course.kisaltma or
                        original_course.haftalik_saat != temp_course.haftalik_saat or
                        original_course.brans != temp_course.brans or
                        original_course.kultur_dersi_mi != temp_course.kultur_dersi_mi or
                        original_course.gereken_derslik_tipi != temp_course.gereken_derslik_tipi or
                        orig_blok != temp_blok or
                        orig_zorluk != temp_zorluk): # <--- BURASI EKLENDİ
                        database.update_course(temp_course)
            self.show_themed_messagebox('information', "Başarılı", "Dersler başarıyla kaydedildi.")
        except Exception as e:
            self.show_themed_messagebox('critical', "Kayıt Hatası", "Hata oluştu:", informative_text=str(e))
        finally:
            try:
                self.courses_temp = database.get_all_courses()
                self.courses_original = deepcopy(self.courses_temp)
                self.courses_temp_map = {c.ders_id: c for c in self.courses_temp}
                self.update_course_list()
                self._set_courses_dirty(False)
                self.update_assignment_lists()
                # Kilitli ders seçicisini güncelle
                current_val = self.constraint_class_selector.currentData()
                self.update_constraint_class_selector()
                idx = self.constraint_class_selector.findData(current_val)
                if idx != -1: self.constraint_class_selector.setCurrentIndex(idx)
            except Exception: pass
    def _save_classes(self):
        """Sınıfları kaydederken (Seviye + Şube) çakışmalarını kontrol eder."""
        try:
            # 1. KONTROL: Liste içi tekrar (Aynı şubeden 2 tane var mı?)
            seen_classes = set()
            duplicates_in_list = []
            for c in self.classes_temp:
                # Benzersiz anahtar: "9-A" gibi
                class_key = f"{c.seviye}-{c.sube.strip().upper()}"
                if class_key in seen_classes:
                    duplicates_in_list.append(f"{c.seviye}/{c.sube}")
                seen_classes.add(class_key)
            if duplicates_in_list:
                self.show_themed_messagebox('warning', "Tekrarlayan Kayıt", 
                    f"Listenizde aynı şubeye sahip sınıflar var:\n\n" + "\n".join(set(duplicates_in_list)) +
                    "\n\nLütfen şubeleri veya seviyeleri düzeltin.")
                return
            # 2. KONTROL: Veritabanı çakışması
            all_db_classes = database.get_all_classes()
            # { "9-A": sinif_id } haritası
            db_class_map = {f"{c.seviye}-{c.sube.strip().upper()}": c.sinif_id for c in all_db_classes}
            conflict_classes = []
            for temp_c in self.classes_temp:
                class_key = f"{temp_c.seviye}-{temp_c.sube.strip().upper()}"
                if class_key in db_class_map:
                    existing_id = db_class_map[class_key]
                    # Yeni kayıt ama kombinasyon var VEYA Düzenleme ama başka sınıfın yerine geçmiş
                    if temp_c.sinif_id < 0 or (temp_c.sinif_id != existing_id):
                        conflict_classes.append(f"{temp_c.seviye}/{temp_c.sube}")
            if conflict_classes:
                self.show_themed_messagebox('warning', "Kayıt Çakışması", 
                    f"Aşağıdaki sınıflar veritabanında zaten mevcut:\n\n" + "\n".join(set(conflict_classes)))
                return
            # --- 3. KAYDETME İŞLEMİ ---
            original_ids = {c.sinif_id for c in self.classes_original}
            temp_ids = {c.sinif_id for c in self.classes_temp}
            temp_classes_map = {c.sinif_id: c for c in self.classes_temp}
            # Silinenler
            deleted_ids = original_ids - temp_ids
            for class_id in deleted_ids:
                if class_id >= 0: database.delete_class(class_id)
            # Eklenenler ve Güncellenenler
            for class_id, temp_class in temp_classes_map.items():
                if temp_class.sinif_id < 0:
                    new_id = database.add_class(temp_class)
                    if new_id: temp_class.sinif_id = new_id
                elif temp_class.sinif_id in original_ids:
                    original_class = next(c for c in self.classes_original if c.sinif_id == temp_class.sinif_id)
                    # DEĞİŞİKLİK KONTROLÜ
                    if (original_class.seviye != temp_class.seviye or
                        original_class.sube != temp_class.sube or
                        original_class.ogrenci_sayisi != temp_class.ogrenci_sayisi): # <--- Önemli
                        database.update_class(temp_class)
            self.show_themed_messagebox('information', "Başarılı", "Sınıflar başarıyla kaydedildi.")
        except Exception as e:
            self.show_themed_messagebox('critical', "Kayıt Hatası", "Hata:", informative_text=str(e))
        finally:
            try:
                self.classes_temp = database.get_all_classes()
                self.classes_original = deepcopy(self.classes_temp)
                self.classes_temp_map = {c.sinif_id: c for c in self.classes_temp}
                self.update_class_list()
                self._set_classes_dirty(False)
                self.update_assign_class_selector()
                self.update_teacher_assign_class_selector()
                self.update_constraint_class_selector()
                self.update_scheduler_class_list()
                self.update_scheduler_class_selector()
                self._populate_exam_planner_lists()
            except Exception: pass
    def _load_admins_state(self):
        """İdareci verilerini veritabanından okur ve listelere yükler."""
        self.admins_original = database.get_all_admins()
        self.admins_temp = deepcopy(self.admins_original)
        # Derslik ve Ders bilgilerini scheduler_logic'e yükle
        if self.scheduler_logic.has_atolye:
            self.scheduler_logic.update_atolye_data(self.classrooms_temp, self.courses_temp)
        self.update_admin_list()
    def _load_all_data_maps(self):
        print("Veritabanından veriler ve haritalar ön-yükleniyor...")
        try:
            # --- VERİTABANINDAN VERİLERİ ÇEK ---
            # 1. Öğretmenler
            self.teachers_temp = database.get_all_teachers()
            self.teachers_original = deepcopy(self.teachers_temp)
            self.teachers_temp_map = {t.ogretmen_id: t for t in self.teachers_temp}
            # 2. Dersler
            self.courses_temp = database.get_all_courses()
            self.courses_original = deepcopy(self.courses_temp)
            self.courses_temp_map = {c.ders_id: c for c in self.courses_temp}
            # 3. Sınıflar
            self.classes_temp = database.get_all_classes()
            self.classes_original = deepcopy(self.classes_temp)
            self.classes_temp_map = {c.sinif_id: c for c in self.classes_temp}
            # 4. İdareciler
            self.admins_temp = database.get_all_admins()
            self.admins_original = deepcopy(self.admins_temp)
            # 5. Derslikler
            self.classrooms_temp = database.get_all_classrooms()
            self.classrooms_original = deepcopy(self.classrooms_temp)
            self.classrooms_temp_map = {c.derslik_id: c for c in self.classrooms_temp}
            print("Veritabanından veriler başarıyla yüklendi.")
        except Exception as e:
            self.show_themed_messagebox('critical', "Veri Yükleme Hatası", 
                f"Veritabanından veriler yüklenirken beklenmedik bir hata oluştu: {e}", 
                informative_text=f"Detay: {traceback.format_exc()}")
            sys.exit(1)
    def _set_admins_dirty(self, dirty=True):
        """İdareciler sekmesinde değişiklik yapıldığını işaretler."""
        if hasattr(self, 'admin_save_btn'):
            self.admin_save_btn.setDisabled(not dirty)
    def _save_admins(self):
        try:
            original_ids = {a.idareci_id for a in self.admins_original}
            temp_ids = {a.idareci_id for a in self.admins_temp}
            temp_admins_map = {a.idareci_id: a for a in self.admins_temp}
            # 1. Silinenleri Bul ve Database ile Sil
            deleted_ids = original_ids - temp_ids
            for admin_id in deleted_ids:
                if admin_id >= 0:
                    print(f"Database: İdareci siliniyor: ID {admin_id}")
                    database.delete_admin(admin_id)
            # 2. Eklenenleri ve Güncellenenleri Bul
            for admin_id, temp_admin in temp_admins_map.items():
                if temp_admin.idareci_id < 0:
                    # 2a. YENİ: Database ile Ekle
                    print(f"Database: İdareci ekleniyor: {temp_admin.ad_soyad}")
                    new_id = database.add_admin(temp_admin)
                    if new_id:
                        temp_admin.idareci_id = new_id
                elif temp_admin.idareci_id in original_ids:
                    # 2b. GÜNCELLENMİŞ: Değişiklik varsa Database ile Güncelle
                    original_admin = next(a for a in self.admins_original if a.idareci_id == temp_admin.idareci_id)
                    if (original_admin.unvan != temp_admin.unvan or original_admin.ad_soyad != temp_admin.ad_soyad):
                        print(f"Database: İdareci güncelleniyor: {temp_admin.ad_soyad}")
                        database.update_admin(temp_admin)
            self.show_themed_messagebox('information', "Başarılı", "Değişiklikler başarıyla kaydedildi.")
        except Exception as e:
            self.show_themed_messagebox('critical', "Kayıt Hatası", 
                "Değişiklikler kaydedilirken bir hata oluştu:", 
                informative_text=str(e))
        finally:
            # İşlem bittikten sonra durumu temizle ve listeyi veritabanından yeniden yükle
            try:
                self.admins_temp = database.get_all_admins()
                self.admins_original = deepcopy(self.admins_temp)
                # Arayüzü güncelle
                self.update_admin_list()
                self._set_admins_dirty(False)
                self._update_signature_selectors()
                self._populate_admin_selectors()
            except Exception as e:
                print(f"HATA: Kaydetme sonrası idareci listesi yenilenirken: {e}")
    def _load_classrooms_state(self):
        """Derslik verilerini veritabanından okur ve listelere yükler."""
        self.classrooms_original = database.get_all_classrooms()
        self.classrooms_temp = deepcopy(self.classrooms_original)
        self.classrooms_temp_map = {c.derslik_id: c for c in self.classrooms_temp}
        self.update_classroom_list()
    def _set_classrooms_dirty(self, dirty=True):
        """Derslikler sekmesinde değişiklik yapıldığını işaretler."""
        if hasattr(self, 'classroom_save_btn'):
            self.classroom_save_btn.setDisabled(not dirty)
    def _save_classrooms(self):
        """Derslikleri kaydederken isim çakışmalarını kontrol eder."""
        try:
            # 1. KONTROL: Liste içi tekrar
            seen_names = set()
            duplicates_in_list = []
            for c in self.classrooms_temp:
                name_key = c.derslik_adi.strip().upper()
                if name_key in seen_names: duplicates_in_list.append(c.derslik_adi)
                seen_names.add(name_key)
            if duplicates_in_list:
                self.show_themed_messagebox('warning', "Tekrarlayan Kayıt", f"Listenizde aynı isme sahip derslikler var:\n\n" + "\n".join(set(duplicates_in_list)))
                return
            # 2. KONTROL: Veritabanı çakışması
            all_db_rooms = database.get_all_classrooms()
            db_room_map = {r.derslik_adi.strip().upper(): r.derslik_id for r in all_db_rooms}
            conflict_rooms = []
            for temp_r in self.classrooms_temp:
                name_key = temp_r.derslik_adi.strip().upper()
                if name_key in db_room_map:
                    existing_id = db_room_map[name_key]
                    if temp_r.derslik_id < 0 or (temp_r.derslik_id != existing_id):
                        conflict_rooms.append(temp_r.derslik_adi)
            if conflict_rooms:
                self.show_themed_messagebox('warning', "Kayıt Çakışması", f"Bu derslik isimleri zaten kullanılıyor:\n\n" + "\n".join(set(conflict_rooms)))
                return
            # --- 3. KAYDETME İŞLEMİ ---
            original_ids = {c.derslik_id for c in self.classrooms_original}
            temp_ids = {c.derslik_id for c in self.classrooms_temp}
            temp_classrooms_map = {c.derslik_id: c for c in self.classrooms_temp}
            deleted_ids = original_ids - temp_ids
            for classroom_id in deleted_ids:
                if classroom_id >= 0:
                    database.delete_classroom(classroom_id)
            for classroom_id, temp_classroom in temp_classrooms_map.items():
                if temp_classroom.derslik_id < 0:
                    new_id = database.add_classroom(temp_classroom)
                    if new_id: temp_classroom.derslik_id = new_id
                elif temp_classroom.derslik_id in original_ids:
                    original_classroom = next(c for c in self.classrooms_original if c.derslik_id == temp_classroom.derslik_id)
                    if (original_classroom.derslik_adi != temp_classroom.derslik_adi or
                        original_classroom.kapasite != temp_classroom.kapasite or
                        original_classroom.derslik_tipi != temp_classroom.derslik_tipi):
                        database.update_classroom(temp_classroom)
            self.show_themed_messagebox('information', "Başarılı", "Derslikler başarıyla kaydedildi.")
        except Exception as e:
            self.show_themed_messagebox('critical', "Kayıt Hatası", "Hata oluştu:", informative_text=str(e))
        finally:
            try:
                self.classrooms_temp = database.get_all_classrooms()
                self.classrooms_original = deepcopy(self.classrooms_temp)
                self.classrooms_temp_map = {c.derslik_id: c for c in self.classrooms_temp}
                self.update_classroom_list()
                self._set_classrooms_dirty(False)
                self._populate_exam_planner_lists() 
            except Exception as e:
                print(f"Derslik listesi yenileme hatası: {e}")
    def _load_schedule_settings_tab(self):
        """Ayarlar sekmesindeki (Gün, Saat) widget'ları doldurur."""
        if hasattr(self, 'settings_num_days_spin'):
            self.settings_num_days_spin.setValue(self.num_schedule_days)
        if hasattr(self, 'settings_num_periods_spin'):
            self.settings_num_periods_spin.setValue(self.num_schedule_periods)
        self._setup_settings_period_table()
    def _setup_settings_period_table(self):
        """Ayarlar sekmesindeki ders saatleri tablosunu doldurur."""
        if not hasattr(self, 'settings_period_times_table'):
            return # Arayüz henüz yüklenmediyse çık
        table = self.settings_period_times_table
        table.blockSignals(True)
        # Güncel periyot sayısına göre ayarla
        table.setRowCount(self.num_schedule_periods)
        vertical_headers = []
        for i in range(self.num_schedule_periods):
            vertical_headers.append(f"{i+1}. Saat")
            start_time = self.period_times_list[i][0] if i < len(self.period_times_list) else "HH:SS"
            end_time = self.period_times_list[i][1] if i < len(self.period_times_list) else "HH:SS"
            table.setItem(i, 0, QTableWidgetItem(start_time))
            table.setItem(i, 1, QTableWidgetItem(end_time))
        table.setVerticalHeaderLabels(vertical_headers)
        table.resizeColumnsToContents()
        table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        table.blockSignals(False)
    def _save_schedule_settings(self):
        """ Zamanlama ve Saat ayarlarını visual_settings.json dosyasına kaydeder. """
        try:
            # 1. Yeni değerleri spinbox'lardan al
            new_period_times = []
            if hasattr(self, 'settings_period_times_table'):
                table = self.settings_period_times_table
                for i in range(table.rowCount()): 
                    start_item = table.item(i, 0)
                    end_item = table.item(i, 1)
                    start_time = start_item.text() if start_item else "HH:SS"
                    end_time = end_item.text() if end_item else "HH:SS"
                    new_period_times.append([start_time, end_time])
            if "ScheduleSettings" not in self.visual_settings:
                self.visual_settings["ScheduleSettings"] = {}
            if hasattr(self, 'settings_num_days_spin'):
                self.visual_settings["ScheduleSettings"]["num_days"] = self.settings_num_days_spin.value()
                self.num_schedule_days = self.settings_num_days_spin.value()
            if hasattr(self, 'settings_num_periods_spin'):
                self.visual_settings["ScheduleSettings"]["num_periods"] = self.settings_num_periods_spin.value()
                self.num_schedule_periods = self.settings_num_periods_spin.value()
            self.visual_settings["ScheduleSettings"]["PeriodTimes"] = new_period_times
            if not self._save_visual_settings():
                 self.show_themed_messagebox('critical', "Hata", "Ayarlar kaydedilemedi.")
                 return
            # Uygulamaya yansıt
            self.period_times_list = new_period_times
            # Tabloları yenileme
            self._load_schedule_settings_tab()
            self.setup_schedule_table(self.constraint_table)
            self.setup_schedule_table(self.class_constraint_table)
            self.setup_schedule_table(self.class_schedule_table)
            self.setup_schedule_table(self.teacher_schedule_table)
            self._populate_exam_planner_lists()
            self.scheduler_logic = ChainDisplacementScheduler(num_days=self.num_schedule_days, num_periods=self.num_schedule_periods)
            self.show_themed_messagebox('information', "Başarılı", "Ayarlar kaydedildi.")
        except Exception as e:
            self.show_themed_messagebox('critical', "Hata", "Ayarlar kaydedilirken hata oluştu:", informative_text=str(e))
            import traceback
            traceback.print_exc()
    def _load_saved_schedule(self):
        """
        (FİNAL VERSİYON v6 - HİBRİT YÜKLEYİCİ)
        Veritabanından gelen GRID (Tablo) verisini okur,
        ScheduleEntry nesnelerine dönüştürür, hafızaya işler
        ve en son arayüzü günceller.
        """
        import database
        # ScheduleEntry sınıfını içe aktar (Gerekirse yolu kendine göre düzenle)
        from scheduler_logic import ScheduleEntry 
        print("📂 Yükleme Modu: DOĞRUDAN VERİTABANI (SQL)")
        if not database.CURRENT_DB_PATH:
            print("DEBUG: Veritabanı yolu ayarlanmamış.")
            return
        try:
            # 1. Veritabanından HAM veriyi çek (Bu Grid formatındadır)
            saved_data = database.load_schedule()
            if not saved_data:
                print("⚠️ Veritabanında kayıtlı program yok (Tablo boş).")
                self.solution_by_class = {}
                return
            print(f"   -> Veritabanından veri alındı. İşleniyor... (Tip: {type(saved_data)})")
            # 2. Yardımcı tabloları hazırla
            all_teachers = {t.ogretmen_id: t for t in self.teachers_temp}
            all_classes = {c.sinif_id: c for c in self.classes_temp}
            all_courses = {c.ders_id: c for c in self.courses_temp}
            # 3. Logic hafızasını temizle (Temiz bir sayfa aç)
            self.scheduler_logic.solution_by_class_temp = {}
            self.scheduler_logic.solution_by_teacher_temp = {}
            kayit_sayaci = 0
            # 4. Veriyi işle ve Nesneye Çevir
            if isinstance(saved_data, dict):
                for sinif_id_key, days_data in saved_data.items():
                    try:
                        sinif_id = int(sinif_id_key)
                    except: continue
                    if sinif_id not in all_classes: continue
                    sinif = all_classes[sinif_id]
                    # Günleri gez
                    iterator = days_data.items() if isinstance(days_data, dict) else enumerate(days_data)
                    for gun_idx, periods_data in iterator:
                        # Saatleri gez
                        sub_iterator = periods_data.items() if isinstance(periods_data, dict) else enumerate(periods_data)
                        for saat_idx, cell_value in sub_iterator:
                            if not cell_value: continue
                            # Hücre: [ders_id, [hoca_idleri]]
                            ders_id = None
                            ogretmen_ids = []
                            if isinstance(cell_value, (list, tuple)) and len(cell_value) >= 2:
                                ders_id = cell_value[0]
                                raw_t = cell_value[1]
                                ogretmen_ids = raw_t if isinstance(raw_t, list) else [raw_t]
                            if not ders_id or ders_id not in all_courses: continue
                            course = all_courses[ders_id]
                            main_teacher_id = ogretmen_ids[0] if ogretmen_ids else 0
                            teacher = all_teachers.get(main_teacher_id)
                            t_name = teacher.ad_soyad if teacher else "Bilinmiyor"
                            # --- KRİTİK NOKTA: NESNEYİ YENİDEN OLUŞTUR ---
                            entry = ScheduleEntry(
                                id=f"{sinif_id}-{ders_id}-{main_teacher_id}-{gun_idx}-{saat_idx}",
                                teacher_id=main_teacher_id,
                                class_id=sinif_id,
                                course_id=ders_id,
                                day_idx=int(gun_idx),
                                period_idx=int(saat_idx),
                                teacher_name=t_name,
                                class_name=f"{sinif.seviye}/{sinif.sube}",
                                course_abbr=course.kisaltma,
                                course_weekly_hours=course.haftalik_saat
                            )
                            # Öğretmen listesini de ekle (Çoklu öğretmen için)
                            entry.teacher_ids = ogretmen_ids
                            # Logic hafızasına ekle
                            self.scheduler_logic.add_entry_to_memory(entry, int(gun_idx), int(saat_idx))
                            kayit_sayaci += 1
            print(f"   ✓ {kayit_sayaci} adet ders hücresi nesneye çevrildi ve hafızaya yüklendi.")
            # 5. FİNAL VURUŞU: Arayüzün (Grid) anlayacağı formata çevir
            # Logic katmanındaki veriyi alıp self.solution_by_class'a Grid formatında geri yazar.
            self.solution_by_class = self._convert_solution_to_dict()
            print("   ✓ Arayüz verisi güncellendi (Grid Hazır).")
        except Exception as e:
            print(f"❌ Yükleme Hatası: {e}")
            import traceback
            traceback.print_exc()
    def _clear_teacher_constraints(self):
        """Seçili öğretmenin tüm kısıtlamalarını temizler."""
        teacher_id = self.constraint_teacher_selector.currentData()
        if teacher_id is None or teacher_id == -1:
            self.show_themed_messagebox('warning', "Uyarı", "Temizlemek için lütfen bir öğretmen seçin.")
            return
        teacher_name = self.constraint_teacher_selector.currentText()
        reply = self.show_themed_messagebox(
            'question',
            "Onay",
            f"'{teacher_name}' adlı öğretmenin tüm meşgul saat kısıtlamalarını silmek istediğinizden emin misiniz?",
            buttons=QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            default_button=QMessageBox.StandardButton.No
        )
        if reply == QMessageBox.StandardButton.Yes:
            try:
                # Öğretmeni geçici hafızada bul
                teacher_to_update = next(t for t in self.teachers_temp if t.ogretmen_id == teacher_id)
                # Kısıtlamasını boşalt
                teacher_to_update.musait_degil = ""
                # Değişikliği veritabanına kaydet
                database.update_teacher(teacher_to_update)
                # Hafızadaki 'orijinal' durumu da güncelle (Kaydet butonunun aktif olmasını engeller)
                self.teachers_original = deepcopy(self.teachers_temp)
                self._set_teachers_dirty(False)
                # Arayüzü yenile
                self.load_teacher_constraints()
                self.show_themed_messagebox('information', "Başarılı", f"'{teacher_name}' için kısıtlamalar temizlendi.")
            except Exception as e:
                self.show_themed_messagebox('critical', "Hata", "Öğretmen kısıtlamaları temizlenirken hata oluştu:", informative_text=str(e))
    def _clear_class_constraints(self):
        """Seçili sınıfın tüm kısıtlamalarını (kapalı saatler ve kilitli dersler) temizler."""
        class_id = self.constraint_class_selector.currentData()
        if class_id is None or class_id == -1:
            self.show_themed_messagebox('warning', "Uyarı", "Temizlemek için lütfen bir sınıf seçin.")
            return
        class_name = self.constraint_class_selector.currentText()
        reply = self.show_themed_messagebox(
            'question',
            "Onay",
            f"'{class_name}' sınıfının tüm kapalı saatlerini VE kilitli derslerini silmek istediğinizden emin misiniz?",
            buttons=QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            default_button=QMessageBox.StandardButton.No
        )
        if reply == QMessageBox.StandardButton.Yes:
            try:
                # Kapalı saatleri temizle
                database.save_class_constraints(class_id, "")
                # Kilitli dersleri temizle
                database.save_locked_lessons_for_class(class_id, [])
                # Sınıf nesnesini hafızada da güncelle (önemli)
                try:
                    sinif_obj = next(c for c in self.classes_temp if c.sinif_id == class_id)
                    sinif_obj.kapali_saatler = ""
                except StopIteration:
                    pass # Sınıf bulunamadıysa (nadiren), veritabanı kaydı yeterli
                # Arayüzü yenile
                self.load_class_constraints()
                self.show_themed_messagebox('information', "Başarılı", f"'{class_name}' sınıfının kısıtlamaları temizlendi.")
            except Exception as e:
                self.show_themed_messagebox('critical', "Hata", "Sınıf kısıtlamaları temizlenirken hata oluştu:", informative_text=str(e))
    def _update_signature_selectors(self):
        """Tüm imza seçici ComboBox'larını güncel idareci listesiyle doldurur."""
        try:
            admins = database.get_all_admins()
            selectors = [
                (self.class_sig_yardimci_selector, "Müdür Yardımcısı"),
                (self.class_sig_mudur_selector, "Okul Müdürü"),
                (self.teacher_sig_yardimci_selector, "Müdür Yardımcısı"),
                (self.teacher_sig_mudur_selector, "Okul Müdürü")
            ]
            for selector, target_unvan in selectors:
                    self._populate_single_selector(selector, admins, target_unvan)
        except Exception as e:
            print(f"İmza seçiciler güncellenirken hata: {e}")
    def _populate_single_selector(self, selector, admins, target_unvan):
        """Tek bir imza ComboBox'ını doldurur ve varsayılan seçimi yapar."""
        selector.blockSignals(True)
        selector.clear()
        selector.addItem("[İdareci Seçiniz]", -1)
        default_index = 0
        for i, admin in enumerate(admins):
            selector.addItem(admin.ad_soyad, admin.idareci_id)
            # Eğer idarecinin unvanı hedef unvanla eşleşiyorsa, onu varsayılan olarak seç
            if admin.unvan == target_unvan and default_index == 0:
                default_index = i + 1 # +1 çünkü ilk eleman "[Seçiniz]"
        selector.setCurrentIndex(default_index)
        selector.blockSignals(False)
    def update_all_lists_and_selectors(self):
        """Mevcut _temp verilerini kullanarak tüm UI bileşenlerini (listeler, comboboxlar) günceller."""
        print("UI bileşenleri (listeler, seçiciler) güncelleniyor...")
        # _load_..._state fonksiyonlarını çağırmak yerine,
        # doğrudan UI güncelleme fonksiyonlarını çağır:
        self.update_teacher_list()
        self.update_course_list()
        self.update_class_list()
        self.update_admin_list()
        self.update_classroom_list()
        self._load_stajyerler_list()
        self._load_sgk_settings()
        # Kalan orijinal fonksiyon çağrıları:
        self._update_signature_selectors()
        self.update_assign_class_selector()
        self.update_teacher_assign_class_selector()
        self.update_constraint_teacher_selector()
        self.update_scheduler_class_selector()
        self.update_schedule_teacher_selector()
        self.update_scheduler_class_list()
        self.update_constraint_class_selector()
        # Nöbetçi İdareci Seçicilerini Güncelle (SADECE BİR KEZ)
        if hasattr(self, 'admin_selectors'):
            self._populate_admin_selectors()
        # Nöbet Dönemi Seçicisini Güncelle (SADECE BİR KEZ)
        if hasattr(self, 'duty_period_selector'):
             self._populate_duty_period_selector()
             # İlk dönemin tablosunu otomatik yükle (eğer program varsa)
             # NOT: Bu 'schedules' özniteliği 'weekly_daily_schedules' olmalı
             if self.duty_manager.weekly_daily_schedules:
                  self._display_selected_duty_period()
        # Kullanıcı listesini güncelle (SADECE BİR KEZ)
        self._update_user_list()
        self._load_schedule_settings_tab()
        # Okul Bilgileri sekmesini yükle (SADECE BİR KEZ, EN SONDA)
        self._load_school_info_tab()
        print("Yurt Nöbeti modülü arayüzü dolduruluyor...")
        self._populate_yurt_controls()
        self._load_yurt_teacher_list()
        self._setup_yurt_calendar_table()
        self._populate_exam_planner_lists()
    def get_id_from_text(self, item_or_text):
        """
        QTableWidgetItem'dan (veya QListWidgetItem'dan) ID'yi alır.
        TeacherList için QTableWidgetItem, diğerleri için QListWidgetItem metni beklenir.
        """
        if isinstance(item_or_text, QTableWidgetItem):
             # QTableWidgetItem için ID 0. sütunda olmalıdır (TeacherList için)
             try:
                 return int(item_or_text.tableWidget().item(item_or_text.row(), 0).text())
             except (AttributeError, ValueError, IndexError):
                 return None
        # QListWidgetItem metni veya basit metin için (Diğer CRUD sekmeleri için)
        try:
            text = item_or_text.text()
            return int(text.split("##")[-1])
        except (ValueError, IndexError, AttributeError):
            return None
    def update_teacher_list(self):
        self.teacher_list.setRowCount(0)
        day_names = ["Pzt", "Salı", "Çarş", "Perş", "Cuma"]
        # Hariç tutulan öğretmen ID'lerini al
        excluded_ids = self.duty_manager.excluded_teacher_ids
        sorted_teachers = sorted(self.teachers_temp, key=lambda t: locale.strxfrm(t.ad_soyad))
        self.teacher_list.setRowCount(len(sorted_teachers))
        # Sinyalleri durdur (Doldururken 'on_cell_changed' tetiklenmesin)
        self.teacher_list.blockSignals(True) 
        for row, t in enumerate(sorted_teachers):
            # 0. Sütun: ID (KİLİTLİ)
            id_item = QTableWidgetItem(str(t.ogretmen_id))
            id_item.setFlags(Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable) # Editable YOK
            self.teacher_list.setItem(row, 0, id_item)
            # 1. Sütun: Adı Soyadı (DÜZENLENEBİLİR)
            name_item = QTableWidgetItem(t.ad_soyad)
            name_item.setFlags(name_item.flags() | Qt.ItemFlag.ItemIsEditable) 
            self.teacher_list.setItem(row, 1, name_item)
            # 2. Sütun: Nöbet Günleri VEYA Muaf
            duty_days_text = ""
            is_muaf = t.ogretmen_id in excluded_ids
            if is_muaf:
                duty_days_text = "Muaf"
            else:
                days_set = t.get_allowed_duty_days()
                duty_days_text = "Tümü"
                if days_set is not None:
                    allowed_days_list = [day_names[d] for d in sorted(list(days_set))]
                    if allowed_days_list:
                        duty_days_text = ", ".join(allowed_days_list)
            duty_days_item = QTableWidgetItem(duty_days_text)
            if is_muaf:
                # Muaf ise Kırmızı ve KİLİTLİ
                duty_days_item.setForeground(QBrush(QColor("red")))
                duty_days_item.setFlags(duty_days_item.flags() & ~Qt.ItemFlag.ItemIsEditable) 
            else:
                # Değilse DÜZENLENEBİLİR
                duty_days_item.setFlags(duty_days_item.flags() | Qt.ItemFlag.ItemIsEditable)
            self.teacher_list.setItem(row, 2, duty_days_item)
            # 3. Sütun: Branşı (DÜZENLENEBİLİR)
            branch_item = QTableWidgetItem(t.brans)
            branch_item.setFlags(branch_item.flags() | Qt.ItemFlag.ItemIsEditable)
            self.teacher_list.setItem(row, 3, branch_item) 
        self.teacher_list.resizeColumnsToContents()
        self.teacher_list.blockSignals(False) # Sinyalleri tekrar aç
    def update_course_list(self):
        if not hasattr(self, 'course_list'): return
        self.course_list.blockSignals(True) # Sinyalleri durdur
        self.course_list.setSortingEnabled(False)
        self.course_list.setRowCount(0)
        for row, c in enumerate(self.courses_temp):
            self.course_list.insertRow(row)
            # ID (Kilitli)
            id_item = QTableWidgetItem(str(c.ders_id))
            id_item.setFlags(Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable)
            self.course_list.setItem(row, 0, id_item)
            # Diğer Tüm Sütunlar (DÜZENLENEBİLİR)
            # Helper fonksiyon: Item oluştur ve editable yap
            def create_editable_item(text):
                it = NaturalSortTableWidgetItem(str(text))
                it.setFlags(it.flags() | Qt.ItemFlag.ItemIsEditable)
                return it
            self.course_list.setItem(row, 1, create_editable_item(c.ders_adi))
            self.course_list.setItem(row, 2, create_editable_item(c.kisaltma))
            self.course_list.setItem(row, 3, create_editable_item(c.haftalik_saat))
            self.course_list.setItem(row, 4, create_editable_item(c.brans))
            # Tip (Kültür/Meslek) - Manuel yazım yerine 1/0
            tip_text = "Kültür" if c.kultur_dersi_mi else "Meslek/Atölye"
            self.course_list.setItem(row, 5, create_editable_item(tip_text))
            # Zorluk
            z_val = getattr(c, 'zorluk_seviyesi', 1)
            self.course_list.setItem(row, 6, create_editable_item(z_val))
        self.course_list.setSortingEnabled(True)
        self.course_list.blockSignals(False) # Sinyalleri aç
    def update_class_list(self):
        """Sınıf listesini tablo olarak günceller (Doğal Sıralama: 9, 10, 11...)."""
        if not hasattr(self, 'class_list'): return
        self.class_list.setSortingEnabled(False)
        self.class_list.setRowCount(0)
        for row, c in enumerate(self.classes_temp):
            self.class_list.insertRow(row)
            # ID
            id_item = QTableWidgetItem(str(c.sinif_id))
            id_item.setFlags(Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable)
            self.class_list.setItem(row, 0, id_item)
            # Sınıf Adı (Örn: 9/A - Doğal Sıralama Kullanır)
            sinif_adi = f"{c.seviye}/{c.sube}"
            self.class_list.setItem(row, 1, NaturalSortTableWidgetItem(sinif_adi))
            # Seviye (Sayısal)
            self.class_list.setItem(row, 2, NaturalSortTableWidgetItem(str(c.seviye)))
            # Şube
            self.class_list.setItem(row, 3, QTableWidgetItem(c.sube))
            # Öğrenci Sayısı
            self.class_list.setItem(row, 4, NaturalSortTableWidgetItem(str(c.ogrenci_sayisi)))
        self.class_list.setSortingEnabled(True)
    def update_admin_list(self):
        """İdareci listesini tablo olarak günceller."""
        if not hasattr(self, 'admin_list'): return
        self.admin_list.setSortingEnabled(False)
        self.admin_list.setRowCount(0)
        for row, a in enumerate(self.admins_temp):
            self.admin_list.insertRow(row)
            # ID
            id_item = QTableWidgetItem(str(a.idareci_id))
            id_item.setFlags(Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable)
            self.admin_list.setItem(row, 0, id_item)
            # Ad Soyad
            self.admin_list.setItem(row, 1, NaturalSortTableWidgetItem(a.ad_soyad))
            # Unvan
            self.admin_list.setItem(row, 2, QTableWidgetItem(a.unvan))
        self.admin_list.setSortingEnabled(True)
    def update_classroom_list(self):
        """Derslik listesini tablo olarak günceller."""
        if not hasattr(self, 'classroom_list'): return
        self.classroom_list.setSortingEnabled(False)
        self.classroom_list.setRowCount(0)
        for row, c in enumerate(self.classrooms_temp):
            self.classroom_list.insertRow(row)
            # ID
            id_item = QTableWidgetItem(str(c.derslik_id))
            id_item.setFlags(Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable)
            self.classroom_list.setItem(row, 0, id_item)
            # Derslik Adı (Doğal Sıralama Örn: Derslik 9, Derslik 10)
            self.classroom_list.setItem(row, 1, NaturalSortTableWidgetItem(c.derslik_adi))
            # Tip
            self.classroom_list.setItem(row, 2, QTableWidgetItem(c.derslik_tipi))
            # Kapasite
            self.classroom_list.setItem(row, 3, NaturalSortTableWidgetItem(str(c.kapasite)))
        self.classroom_list.setSortingEnabled(True)
    def update_assign_class_selector(self):
        self._update_selector(
            selector=self.assign_class_selector,
            items=database.get_all_classes(),
            placeholder_text="Sınıf Seçiniz...",
            text_provider=lambda c: str(c),
            data_provider=lambda c: c.sinif_id
        )
        self.update_assignment_lists()
    def update_teacher_assign_class_selector(self):
        self._update_selector(
            selector=self.teacher_assign_class_selector,
            items=database.get_all_classes(),
            placeholder_text="Sınıf Seçiniz...",
            text_provider=lambda c: str(c),
            data_provider=lambda c: c.sinif_id
        )
        self.update_teacher_assignment_table()
    def update_constraint_teacher_selector(self):
        # 1. Öğretmenleri veritabanından al (varsayılan olarak ad_soyad'a göre sıralıdır)
        all_teachers = database.get_all_teachers()
        # 2. SADECE BU AÇILIR LİSTE İÇİN, listeyi BRANŞ'a göre (ve ikinci olarak ad_soyad'a göre) yeniden sırala
        try:
            sorted_teachers_by_branch = sorted(all_teachers, key=lambda t: (locale.strxfrm(str(t.brans)), locale.strxfrm(str(t.ad_soyad))))
        except AttributeError:
             # Olası NoneType hatalarını önlemek için güvenli sıralama
             sorted_teachers_by_branch = sorted(all_teachers, key=lambda t: (str(t.brans).lower(), str(t.ad_soyad).lower()))
        # 3. Genel _update_selector fonksiyonunu YENİDEN SIRALANMIŞ liste ile çağır
        self._update_selector(
            selector=self.constraint_teacher_selector,
            items=sorted_teachers_by_branch, # <<< DEĞİŞİKLİK BURADA
            placeholder_text="Öğretmen Seçiniz...",
            text_provider=lambda t: str(t), # Metin (Ad Soyad (Branş))
            data_provider=lambda t: t.ogretmen_id
        )
        self.load_teacher_constraints()
    def update_constraint_class_selector(self):
        self._update_selector(
            selector=self.constraint_class_selector,
            items=database.get_all_classes(),
            placeholder_text="Sınıf Seçiniz...",
            text_provider=lambda c: str(c),
            data_provider=lambda c: c.sinif_id
        )
        self.load_class_constraints()
    def update_scheduler_class_selector(self):
        self._update_selector(
            selector=self.schedule_class_selector,
            items=database.get_all_classes(),
            placeholder_text="Sınıf Seçiniz...",
            text_provider=lambda c: str(c),
            data_provider=lambda c: c.sinif_id
        )
        class_id = self.schedule_class_selector.currentData()
    def load_class_constraints(self):
        """
        (GÜNCELLENDİ) Kısıtlamaları (Kapalı, Kilitli, Staj) yükler
        ve farklı renklerde boyar. (Staj Günü düzeltmesi dahil)
        """
        table = self.class_constraint_table
        selector = self.constraint_class_selector
        lock_selector = self.constraint_lock_course_selector
        self.setup_schedule_table(table)
        lock_selector.clear()
        class_id = selector.currentData()
        if class_id is None or class_id == -1: return
        # --- DÜZELTME BURADA BAŞLIYOR ---
        # 1. Varsayılan modu ekle
        lock_selector.addItem("Saat Kapatma Modu", -1)
        # 2. Staj özelliği seçili mi diye bak
        features = self.visual_settings.get("OkulOzellikleri", {})
        has_staj = features.get("has_staj", False)
        # 3. Eğer MTAL ise, "STAJ GÜNÜ" modunu ekle
        if has_staj:
             lock_selector.addItem("STAJ GÜNÜ (Tüm Gün)", "staj_gunu")
        assigned_courses = database.get_courses_for_class(class_id)
        for course in sorted(assigned_courses, key=lambda x: locale.strxfrm(x.ders_adi)):
            lock_selector.addItem(f"Kilitle: {course.kisaltma} ({course.ders_adi})", course.ders_id)
        try:
            # 1. Sınıf nesnesini al
            sinif_obj = next(c for c in database.get_all_classes() if c.sinif_id == class_id)
            if not sinif_obj: return
            # ... (Fonksiyonun geri kalanı - Kapalı, Staj ve Kilitli dersleri boyama - aynı kalır) ...
            # 2. Kapalı saatleri (Gri) işle
            busy_slots = set()
            if sinif_obj.kapali_saatler:
                for part in sinif_obj.kapali_saatler.split(';'):
                    if ':' not in part: continue
                    day_str, slots_str = part.split(':')
                    for slot_str in slots_str.split(','):
                         if slot_str.strip().isdigit():
                            busy_slots.add((int(day_str), int(slot_str)))
            # 3. Staj günlerini (Mor) işle
            staj_slots = set()
            if sinif_obj.staj_gunleri:
                for part in sinif_obj.staj_gunleri.split(';'):
                    if ':' not in part: continue
                    day_str, slots_str = part.split(':')
                    for slot_str in slots_str.split(','):
                         if slot_str.strip().isdigit():
                            staj_slots.add((int(day_str), int(slot_str)))
            # 4. Kilitli dersleri (Yeşil) işle
            locked_lessons = database.get_locked_lessons_for_class(class_id)
            locked_slots = {} # {(day, period): (ders_id, ders_kisaltma)}
            all_courses_dict = {c.ders_id: c for c in assigned_courses}
            for ders_id, gun_idx, saat_idx in locked_lessons:
                course = all_courses_dict.get(ders_id)
                if course:
                    locked_slots[(gun_idx, saat_idx)] = (ders_id, course.kisaltma)
            # 5. Tabloyu boya (Öncelik sırası: Kilitli > Staj > Kapalı)
            for r in range(table.rowCount()):
                for c in range(1, table.columnCount()):
                    period_idx = c - 1
                    day_idx = r
                    item = table.item(day_idx, c) or QTableWidgetItem("")
                    slot = (day_idx, period_idx)
                    if slot in locked_slots:
                        ders_id, kisaltma = locked_slots[slot]
                        item.setText(kisaltma)
                        item.setData(Qt.ItemDataRole.UserRole, ders_id)
                        item.setBackground(self.locked_lesson_color)
                    elif slot in staj_slots:
                        item.setData(Qt.ItemDataRole.UserRole, "staj_gunu")
                        item.setBackground(self.staj_gunu_color)
                        item.setText("STAJ")
                    elif slot in busy_slots:
                        item.setData(Qt.ItemDataRole.UserRole, "class_closed")
                        item.setBackground(self.class_constraint_color)
                        item.setText("")
                    else:
                        item.setData(Qt.ItemDataRole.UserRole, None)
                        item.setBackground(QColor("white"))
                        item.setText("")
                    table.setItem(day_idx, c, item)
        except StopIteration:
            pass 
        except Exception as e:
            print(f"Sınıf kısıtlamaları yüklenirken hata: {e}")
            import traceback
            traceback.print_exc()
        table.viewport().update()
    def update_schedule_teacher_selector(self):
        self._update_selector(
            selector=self.schedule_teacher_selector,
            items=database.get_all_teachers(),
            placeholder_text="Öğretmen Seçiniz...",
            text_provider=lambda t: str(t),
            data_provider=lambda t: t.ogretmen_id
        )
        self.refresh_schedule_table(self.schedule_teacher_selector.currentData(), 'teacher')
    def update_scheduler_class_list(self):
        if hasattr(self, 'scheduler_class_list'):
            self.scheduler_class_list.clear()
            for c in database.get_all_classes():
                item = QListWidgetItem(str(c))
                item.setData(Qt.ItemDataRole.UserRole, c.sinif_id)
                self.scheduler_class_list.addItem(item)
    def update_assignment_lists(self):
        class_id = self.assign_class_selector.currentData()
        # Diğer sekmelerdeki sınıf seçicileri senkronize etme
        self.teacher_assign_class_selector.blockSignals(True)
        index = self.teacher_assign_class_selector.findData(class_id)
        if index != -1: self.teacher_assign_class_selector.setCurrentIndex(index)
        else: self.teacher_assign_class_selector.setCurrentIndex(0)
        self.teacher_assign_class_selector.blockSignals(False)
        # Listeleri temizle
        self.available_courses_list.clear()
        self.assigned_courses_list.clear()
        if class_id == -1 or class_id is None:
            self.update_teacher_assignment_table()
            return
        all_courses = database.get_all_courses()
        assigned_courses = database.get_courses_for_class(class_id)
        # Tutarlılık için atanmış dersleri isme göre sırala
        assigned_courses.sort(key=lambda c: locale.strxfrm(c.ders_adi))
        assigned_course_ids = {c.ders_id for c in assigned_courses}
        # 1. Adım: Atanmış dersleri numaralandırarak listeye ekle
        for i, course in enumerate(assigned_courses):
            # Numaralı metin oluştur: "1. DERS ADI (KISALTMA)"
            item_text = f"{i + 1}. {course.ders_adi} ({course.kisaltma})"
            item = QListWidgetItem(item_text)
            item.setData(Qt.ItemDataRole.UserRole, course.ders_id)
            self.assigned_courses_list.addItem(item)
        # 2. Adım: Kalan (atanmamış) dersleri diğer listeye ekle
        for course in all_courses:
            if course.ders_id not in assigned_course_ids:
                # --- GÜNCELLEME: Ders Adı (Kısaltma) - SAAT ---
                item_text = f"{course.ders_adi} ({course.kisaltma}) - {course.haftalik_saat} Saat"
                item = QListWidgetItem(item_text)
                item.setData(Qt.ItemDataRole.UserRole, course.ders_id)
                self.available_courses_list.addItem(item)
        self.update_teacher_assignment_table()
    def assign_course_to_class(self):
        class_id = self.assign_class_selector.currentData()
        selected_items = self.available_courses_list.selectedItems()
        if class_id == -1 or not selected_items:
            self.show_themed_messagebox('warning', "Hata", "Lütfen bir sınıf ve atanacak ders seçin.")
            return
        for item in selected_items:
            course_id = item.data(Qt.ItemDataRole.UserRole)
            database.add_course_to_class(class_id, course_id)
        self.update_assignment_lists()
    def remove_course_from_class(self):
        class_id = self.assign_class_selector.currentData()
        selected_items = self.assigned_courses_list.selectedItems()
        if class_id == -1 or not selected_items:
            self.show_themed_messagebox('warning', "Hata", "Lütfen bir sınıf ve çıkarılacak ders seçin.")
            return
        for item in selected_items:
            course_id = item.data(Qt.ItemDataRole.UserRole)
            database.remove_course_from_class(class_id, course_id)
        self.update_assignment_lists()
    def update_teacher_assignment_table(self):
        scroll_bar = self.assignment_table.verticalScrollBar()
        current_scroll = scroll_bar.value() if scroll_bar else 0
        class_id = self.teacher_assign_class_selector.currentData()
        self.assignment_table.setRowCount(0)
        # Mevcut ve doğru olan koyu tema stilini al
        original_stylesheet = self.assignment_table.styleSheet()
        if class_id is None or class_id == -1:
            return
        assigned_courses = database.get_courses_for_class(class_id)
        all_teachers_lookup = {t.ogretmen_id: t for t in database.get_all_teachers()}
        self.assignment_table.setRowCount(len(assigned_courses))
        # Yeni eklenecek buton stillerini biriktirmek için bir liste oluştur
        button_style_parts = []
        for row, course in enumerate(assigned_courses):
            item = QTableWidgetItem(f"{course.ders_adi} ({course.kisaltma})")
            item.setData(Qt.ItemDataRole.UserRole, course.ders_id)
            item.setFlags(item.flags() & ~Qt.ItemFlag.ItemIsEditable)
            self.assignment_table.setItem(row, 0, item)
            assigned_teacher_ids = database.get_teachers_for_class_course(class_id, course.ders_id)
            teacher_names = ", ".join([all_teachers_lookup[tid].ad_soyad for tid in assigned_teacher_ids if tid in all_teachers_lookup])
            is_unassigned = False
            if not teacher_names:
                teacher_names = "Öğretmen Seç..."
                is_unassigned = True
            edit_button = QPushButton(teacher_names)
            button_id = f"teacher_assign_btn_{row}"
            edit_button.setObjectName(button_id)
            edit_button.clicked.connect(lambda _, r=row: self.open_teacher_selection_for_row(r))
            self.assignment_table.setCellWidget(row, 1, edit_button)
            # Buton stil kurallarını oluştur ve listeye ekle
            icon_name = "fa5s.user-edit"
            button_selector = f"QPushButton#{button_id}"
            # GÜNCELLEME: Rengi duruma göre seç
            if is_unassigned:
                # Öğretmen Yoksa -> KIRMIZI TEMA (Açık Kırmızı)
                tema = self.visual_settings.get("StandartButon", {}).get("renkler", {}).get("Kirmizi", {})
                # Varsayılan açık kırmızı tonu (Eğer JSON'da yoksa)
                bg_color = tema.get("background-color", "#E57373") 
                hover_bg_color = tema.get("background-color-hover", "#EF5350")
            else:
                # Öğretmen Varsa -> MAVİ TEMA (Standart)
                tema = self.visual_settings.get("StandartButon", {}).get("renkler", {}).get("Mavi", {})
                bg_color = tema.get("background-color", "#BF3498DB")
                hover_bg_color = tema.get("background-color-hover", "#E63498DB")
            base_style = self.visual_settings.get("StandartButon", {}).get("base", {})
            text_color = base_style.get("color", "white")
            radius = base_style.get("radius", 8)
            button_style_parts.append(f"{button_selector} {{ background-color: {bg_color}; color: {text_color}; border-radius: {radius}px; text-align: left; padding-left: 10px; }}")
            button_style_parts.append(f"{button_selector}:hover {{ background-color: {hover_bg_color}; }}")
            edit_button.setIcon(qta.icon(icon_name))
        # Orijinal tablo stilinin üzerine SADECE yeni buton stillerini ekle
        final_stylesheet = original_stylesheet + " " + " ".join(button_style_parts)
        self.assignment_table.setStyleSheet(final_stylesheet)
        self.assignment_table.resizeColumnsToContents()
        self.assignment_table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        self.assignment_table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        for row in range(self.assignment_table.rowCount()):
            self.assignment_table.setRowHeight(row, 45)
        # Scroll pozisyonunu geri yükle
        if scroll_bar:
            scroll_bar.setValue(current_scroll)
    def open_teacher_selection_for_row(self, row):
        class_id = self.teacher_assign_class_selector.currentData()
        course_item = self.assignment_table.item(row, 0)
        if class_id is None or class_id == -1 or not course_item:
            self.show_themed_messagebox('warning', "Hata", "Önce bir sınıf seçilmelidir.")
            return
        course_id = course_item.data(Qt.ItemDataRole.UserRole)
        # --- DÜZELTME: Öğretmenleri veritabanı yerine hafızadaki GÜNCEL listeden al ---
        all_teachers = self.teachers_temp 
        # --- DÜZELTME SONU ---
        pre_selected_ids = database.get_teachers_for_class_course(class_id, course_id)
        target_branch = None
        try:
            # --- DÜZELTME: Dersleri veritabanı yerine hafızadaki GÜNCEL haritadan al ---
            course_obj = self.courses_temp_map.get(course_id)
            if course_obj:
                target_branch = course_obj.brans
            # --- DÜZELTME SONU ---
        except StopIteration:
            print(f"UYARI: ID'si {course_id} olan ders bulunamadı.")
        # Yeni çift listeli diyalog penceresini aç
        dialog = TeacherSelectionDialog(all_teachers, pre_selected_ids, target_branch, self)
        # Sadece "Kaydet" (Accepted) butonuna basılırsa işlem yap
        if dialog.exec() == QDialog.DialogCode.Accepted:
            selected_ids = dialog.get_selected_teacher_ids()
            # "Kaydet"e basıldı AMA liste boşsa (bir önceki isteğiniz)
            if not selected_ids:
                print(f"Atama penceresi 'Kaydet' ile kapatıldı ancak liste boş. Mevcut atama (varsa) korunuyor.")
                return # Hiçbir şey yapma, mevcut atamayı silme
            # "Kaydet"e basıldı VE liste doluysa veritabanını güncelle
            database.update_teacher_assignments(class_id, course_id, selected_ids)
            # Toplu atama önerisi kontrol et
            if len(selected_ids) == 1:
                teacher = next((t for t in self.teachers_temp if t.ogretmen_id == selected_ids[0]), None)
                course = next((c for c in self.courses_temp if c.ders_id == course_id), None)
                class_obj = next((cl for cl in self.classes_temp if cl.sinif_id == class_id), None)
                if teacher and course and class_obj:
                    self._check_and_offer_bulk_assignment(teacher, course.ders_adi, class_obj)
            self.update_teacher_assignment_table()
    def open_teacher_selection(self, row):
        class_id = self.teacher_assign_class_selector.currentData()
        course_item = self.assignment_table.item(row, 0)
        if class_id == -1 or not course_item:
            return
        course_id = course_item.data(Qt.ItemDataRole.UserRole)
        all_teachers = database.get_all_teachers()
        assigned_teacher_ids = database.get_teachers_for_class_course(class_id, course_id)
        # İlgili dersin branşını bulalım
        target_branch = None
        try:
            # Veritabanından tüm dersleri çekip ilgili dersi buluyoruz
            all_courses = database.get_all_courses()
            course_obj = next(c for c in all_courses if c.ders_id == course_id)
            target_branch = course_obj.brans
        except StopIteration:
            print(f"UYARI: ID'si {course_id} olan ders bulunamadı.")
        dialog = TeacherSelectionDialog(all_teachers, assigned_teacher_ids, target_branch, self)
        if dialog.exec():
            selected_ids = dialog.get_selected_teacher_ids()
            database.update_teacher_assignments(class_id, course_id, selected_ids)
            # Toplu atama önerisi kontrol et
            if len(selected_ids) == 1:
                teacher = next((t for t in self.teachers_temp if t.ogretmen_id == selected_ids[0]), None)
                course = next((c for c in self.courses_temp if c.ders_id == course_id), None)
                class_obj = next((cl for cl in self.classes_temp if cl.sinif_id == class_id), None)
                if teacher and course and class_obj:
                    self._check_and_offer_bulk_assignment(teacher, course.ders_adi, class_obj)
            self.update_teacher_assignment_table()
    def update_teacher_for_course(self, class_id, course_id, teacher_id):
        """Bir ComboBox'tan öğretmen seçimi değiştiğinde veritabanını günceller."""
        if class_id is None or course_id is None or teacher_id is None:
            return
        # Eğer "Öğretmen Seçiniz..." seçeneği seçilirse (ID'si -1), atamayı kaldır.
        teacher_ids_to_save = []
        if teacher_id != -1:
            teacher_ids_to_save.append(teacher_id)
        database.update_teacher_assignments(class_id, course_id, teacher_ids_to_save)
        # Öğretmen ders listesini de güncelle
        if hasattr(self, 'teacher_lesson_list_selector'):
            current_teacher_id = self.teacher_lesson_list_selector.currentData()
            if current_teacher_id == teacher_id or current_teacher_id == -1:
                self.update_teacher_lesson_list()
    def _check_and_offer_bulk_assignment(self, teacher, course_name, current_class):
        """
        Eğer bir derste tek öğretmen varsa, toplu atama önerir.
        Hem dersin branşına hem de öğretmenin branşına bakılır.
        """
        # Bu ders için daha önce uyarı gösterildi mi?
        if self.single_teacher_warnings.get(course_name, False):
            return
        # Bu dersi verebilecek öğretmen sayısını bul
        course_obj = next((c for c in self.courses_temp if c.ders_adi == course_name), None)
        if not course_obj or not course_obj.brans:
            return
        course_branch = course_obj.brans.upper()
        teacher_branch = teacher.brans.upper()
        # Kontrol 1: Öğretmenin branşı, dersin branşıyla uyumlu mu?
        if course_branch not in teacher_branch and teacher_branch not in course_branch:
            return  # Uyumsuz branş, uyarı gösterme
        # Kontrol 2: Bu dersi (dersin branşıyla) verebilecek kaç öğretmen var?
        teachers_with_matching_branch = [
            t for t in self.teachers_temp 
            if course_branch in t.brans.upper() or t.brans.upper() in course_branch
        ]
        if len(teachers_with_matching_branch) != 1:
            return  # Birden fazla veya hiç öğretmen yok
        # TEK ÖĞRETMEN VAR - Toplu atama öner
        self._show_bulk_assignment_dialog(teacher, course_name, current_class)
    def _show_bulk_assignment_dialog(self, teacher, course_name, current_class):
        """
        Toplu atama onay penceresi gösterir.
        """
        from PyQt6.QtWidgets import QDialog, QVBoxLayout, QLabel, QCheckBox, QPushButton, QHBoxLayout
        dialog = QDialog(self)
        dialog.setWindowTitle("Toplu Atama Önerisi")
        dialog.setMinimumWidth(450)
        # YENİ: Arka plan rengini açık yap
        bg_color = self.visual_settings.get('AppContainer', {}).get('MainWindow', {}).get('background-color', '#FFFFFF')
        dialog.setStyleSheet(f"""
            QDialog {{
                background-color: {bg_color};
            }}
            QLabel {{
                color: black;
                background-color: transparent;
            }}
            QCheckBox {{
                color: black;
                background-color: transparent;
            }}
        """)
        layout = QVBoxLayout()
        # Dersin branşını bul
        course_obj = next((c for c in self.courses_temp if c.ders_adi == course_name), None)
        course_branch = course_obj.brans if course_obj else teacher.brans
        message_label = QLabel(
            f"<b>{teacher.ad_soyad}</b> tüm sınıfların <b>{course_name}</b> dersine atansın mı?<br><br>"
            f"<i>Bu okulda <b>{course_name}</b> dersini verebilecek sadece 1 öğretmen var.</i>"
        )
        message_label.setWordWrap(True)
        message_label.setStyleSheet("padding: 15px; font-size: 11pt; color: black;")
        layout.addWidget(message_label)
        # "Bir daha gösterme" checkbox
        dont_show_checkbox = QCheckBox(f"Bir daha gösterme ({course_name} dersi için)")
        dont_show_checkbox.setStyleSheet("padding: 10px; font-size: 10pt; color: black;")
        layout.addWidget(dont_show_checkbox)
        # Butonlar
        button_layout = QHBoxLayout()
        yes_button = QPushButton("✅ Evet, Hepsine Ata")
        yes_button.setStyleSheet("""
            QPushButton {
                background-color: #27AE60;
                color: white;
                padding: 10px 20px;
                font-size: 10pt;
                font-weight: bold;
                border: none;
                border-radius: 5px;
            }
            QPushButton:hover {
                background-color: #229954;
            }
        """)
        no_button = QPushButton("❌ Hayır")
        no_button.setStyleSheet("""
            QPushButton {
                background-color: #95A5A6;
                color: white;
                padding: 10px 20px;
                font-size: 10pt;
                font-weight: bold;
                border: none;
                border-radius: 5px;
            }
            QPushButton:hover {
                background-color: #7F8C8D;
            }
        """)
        button_layout.addWidget(yes_button)
        button_layout.addWidget(no_button)
        layout.addLayout(button_layout)
        dialog.setLayout(layout)
        # Buton olayları
        def on_yes():
            # "Bir daha gösterme" işaretliyse hafızaya kaydet
            if dont_show_checkbox.isChecked():
                self.single_teacher_warnings[course_name] = True
            # Toplu atamayı yap
            self._perform_bulk_assignment(teacher, course_name)
            dialog.accept()
        def on_no():
            # "Bir daha gösterme" işaretliyse hafızaya kaydet
            if dont_show_checkbox.isChecked():
                self.single_teacher_warnings[course_name] = True
            dialog.reject()
        yes_button.clicked.connect(on_yes)
        no_button.clicked.connect(on_no)
        dialog.exec()
    def _perform_bulk_assignment(self, teacher, course_name):
        """
        Bir öğretmeni tüm sınıfların belirli dersine atar.
        """
        print(f"🔄 Toplu atama başlıyor: {teacher.ad_soyad} → Tüm sınıfların {course_name} dersine")
        atama_sayisi = 0
        # Tüm sınıfları gez
        for class_obj in self.classes_temp:
            sinif_adi = f"{class_obj.seviye}/{class_obj.sube} {class_obj.alan}"
            # Bu sınıfın bu dersini bul
            course_exists = False
            # Ortak dersler
            for ortak in class_obj.ortak_dersler:
                if ortak.ders_adi == course_name:
                    course_exists = True
                    break
            # Alan dersleri
            if not course_exists:
                for alan_ders in class_obj.alan_dersleri:
                    if alan_ders.ders_adi == course_name:
                        course_exists = True
                        break
            if not course_exists:
                continue  # Bu sınıfta bu ders yok
            # Dersin ID'sini bul
            course_id = next((c.ders_id for c in self.courses_temp if c.ders_adi == course_name), None)
            if not course_id:
                continue
            # Atama yap (database'e kaydet)
            try:
                # Mevcut atamayı güncelle (üzerine yaz)
                database.update_teacher_assignments(class_obj.sinif_id, course_id, [teacher.ogretmen_id])
                atama_sayisi += 1
                print(f"  ✅ {sinif_adi} → {course_name} → {teacher.ad_soyad}")
            except Exception as e:
                print(f"  ❌ {sinif_adi} atama hatası: {e}")
        # Kullanıcıya bilgi ver
        self.show_themed_messagebox(
            'information',
            "Toplu Atama Tamamlandı",
            f"{teacher.ad_soyad} başarıyla {atama_sayisi} sınıfın {course_name} dersine atandı!",
            informative_text=f"Atama tablosu otomatik olarak güncellenecek."
        )
        # Arayüzü güncelle
        self.update_teacher_assignment_table()
        print(f"✅ Toplu atama tamamlandı: {atama_sayisi} sınıf")
    def clear_selected_class_assignments(self):
        """Seçili sınıfın tüm öğretmen atamalarını siler."""
        class_id = self.teacher_assign_class_selector.currentData()
        if class_id is None or class_id == -1:
            self.show_themed_messagebox('warning', "Uyarı", "Önce bir sınıf seçmelisiniz!")
            return
        # Sınıf adını al
        class_obj = next((c for c in self.classes_temp if c.sinif_id == class_id), None)
        if not class_obj:
            return
        sinif_adi = f"{class_obj.seviye}/{class_obj.sube}"
        # Onay iste
        reply = self.show_themed_messagebox(
            'question',
            "Onay",
            f"{sinif_adi} sınıfının TÜM öğretmen atamaları silinecek!",
            informative_text="Bu işlem geri alınamaz. Devam etmek istiyor musunuz?",
            buttons=QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            default_button=QMessageBox.StandardButton.No
        )
        if reply != QMessageBox.StandardButton.Yes:
            return
        # Sınıfın tüm derslerini al
        try:
            courses = database.get_courses_for_class(class_id)
            silinen_sayi = 0
            for course in courses:
                database.update_teacher_assignments(class_id, course.ders_id, [])
                silinen_sayi += 1
            self.show_themed_messagebox(
                'information',
                "Başarılı",
                f"{sinif_adi} sınıfının {silinen_sayi} dersinin ataması silindi!"
            )
            # Tabloyu güncelle
            self.update_teacher_assignment_table()
        except Exception as e:
            self.show_themed_messagebox(
                'critical',
                "Hata",
                f"Atamalar silinirken hata oluştu!",
                informative_text=str(e)
            )
    def clear_all_class_assignments(self):
        """TÜM sınıfların tüm öğretmen atamalarını siler."""
        # Çift onay iste
        reply1 = self.show_themed_messagebox(
            'warning',
            "⚠️ KRİTİK UYARI",
            "TÜM SINIFLARIN TÜM ÖĞRETMEN ATAMALARI SİLİNECEK!",
            informative_text="Bu işlem GERİ ALINAMAZ!\n\nDevam etmek istediğinizden EMİN misiniz?",
            buttons=QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            default_button=QMessageBox.StandardButton.No
        )
        if reply1 != QMessageBox.StandardButton.Yes:
            return
        # İkinci onay
        reply2 = self.show_themed_messagebox(
            'critical',
            "🔴 SON ONAY",
            "Bu işlem TÜM atamaları silecek!",
            informative_text="Gerçekten devam etmek istiyor musunuz?",
            buttons=QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            default_button=QMessageBox.StandardButton.No
        )
        if reply2 != QMessageBox.StandardButton.Yes:
            return
        try:
            toplam_silinen = 0
            # Tüm sınıfları gez
            for class_obj in self.classes_temp:
                courses = database.get_courses_for_class(class_obj.sinif_id)
                for course in courses:
                    database.update_teacher_assignments(class_obj.sinif_id, course.ders_id, [])
                    toplam_silinen += 1
            self.show_themed_messagebox(
                'information',
                "✅ Tamamlandı",
                f"Toplam {toplam_silinen} atama silindi!",
                informative_text="Tüm sınıfların öğretmen atamaları temizlendi."
            )
            # Tabloyu güncelle
            self.update_teacher_assignment_table()
        except Exception as e:
            self.show_themed_messagebox(
                'critical',
                "Hata",
                f"Atamalar silinirken hata oluştu!",
                informative_text=str(e)
            )
    def add_item(self, item_type):
        try:
            data = None
            if item_type == "teacher":
                dialog = TeacherDialog(None, self)
                if dialog.exec(): data = dialog.get_data()
            elif item_type == "course":
                dialog = CourseDialog(None, self)
                if dialog.exec(): data = dialog.get_data()
            elif item_type == "class":
                dialog = ClassDialog(None, self)
                if dialog.exec(): data = dialog.get_data()
            elif item_type == "admin":
                dialog = AdminDialog(None, self)
                if dialog.exec(): data = dialog.get_data()
            elif item_type == "classroom":
                dialog = DerslikDialog(None, self)
                if dialog.exec(): data = dialog.get_data()
            if data:
                if item_type == "teacher":
                    self.new_teacher_id_counter -= 1
                    new_teacher = Ogretmen(
                        self.new_teacher_id_counter, 
                        data["name"], 
                        data["branch"], 
                        data["unavailability"], 
                        data["duty_days"],
                        data["belletmen_mi"],
                        data["koordinatorluk_saatleri"]
                    )
                    self.teachers_temp.append(new_teacher)
                    self.update_teacher_list()
                    self._set_teachers_dirty()
                elif item_type == "course":
                    self.new_course_id_counter -= 1
                    # Zorluk seviyesini de parametre olarak geçiriyoruz
                    new_course = Ders(
                        self.new_course_id_counter, 
                        data["name"], 
                        data["abbreviation"], 
                        data["hours"], 
                        data["branch"], 
                        data["is_kultur"], 
                        data["derslik_tipi"], 
                        data.get("blok_butunlugu_sart", 0),
                        0, # atolye (varsayılan)
                        data.get("zorluk_seviyesi", 1) # <--- EKLENDİ
                    )
                    self.courses_temp.append(new_course)
                    self.update_course_list()
                    self._set_courses_dirty()
                # --- GÜNCELLENEN KISIM BAŞLANGICI (SINIF VE OTOMATİK DERSLİK) ---
                elif item_type == "class":
                    # 1. Sınıfı Ekle
                    self.new_class_id_counter -= 1
                    new_class = Sinif(self.new_class_id_counter, data["level"], data["branch"], kapali_saatler="", staj_gunleri=data["staj_gunleri"], ogrenci_sayisi=data["student_count"])                    
                    self.classes_temp.append(new_class)
                    self.update_class_list()
                    self._set_classes_dirty()
                    # 2. Otomatik Derslik Ekleme Mantığı
                    sinif_adi = f"{data['level']}/{data['branch']}"
                    # Aynı isimde derslik var mı kontrol et (Çift kaydı önlemek için)
                    derslik_var = any(d.derslik_adi == sinif_adi for d in self.classrooms_temp)
                    if not derslik_var:
                        self.new_classroom_id_counter -= 1
                        # Derslik nesnesi oluştur: (ID, Adı, Kapasite, Tip)
                        # Kapasite olarak sınıf mevcudunu kullanıyoruz.
                        new_classroom = Derslik(
                            self.new_classroom_id_counter, 
                            sinif_adi, 
                            data["student_count"], 
                            "Normal" # Varsayılan tip
                        )
                        self.classrooms_temp.append(new_classroom)
                        # Derslikler listesini ve 'Kaydet' butonunu güncelle
                        self.update_classroom_list()
                        self._set_classrooms_dirty(True)
                        print(f"Otomatik Derslik Eklendi: {sinif_adi}")
                # --- GÜNCELLENEN KISIM BİTİŞİ ---
                elif item_type == "admin":
                    self.new_admin_id_counter -= 1
                    new_admin = Idareci(self.new_admin_id_counter, data["title"], data["name"])
                    self.admins_temp.append(new_admin)
                    self.update_admin_list()
                    self._set_admins_dirty()
                elif item_type == "classroom":
                    self.new_classroom_id_counter -= 1
                    new_classroom = Derslik(
                        self.new_classroom_id_counter, 
                        data["name"], 
                        data["capacity"], 
                        data["type"]
                    )
                    self.classrooms_temp.append(new_classroom)
                    self.update_classroom_list()
                    self._set_classrooms_dirty()
        except Exception as e:
            self.show_themed_messagebox('critical', "Hata", "Yeni kayıt eklenirken bir hata oluştu:", informative_text=str(e))
    def edit_item(self, item_type):
        list_widget = getattr(self, f"{item_type}_list", None)
        if not list_widget: return
        # TABLO SEÇİM MANTIĞI (Satır Seçimi)
        selected_rows = list_widget.selectionModel().selectedRows()
        if not selected_rows:
             self.show_themed_messagebox('warning', "Uyarı", "Lütfen düzenlemek için bir satır seçin.")
             return
        # Seçili satırın 0. sütunundaki ID'yi al
        item_id_str = list_widget.item(selected_rows[0].row(), 0).text()
        try:
            item_id = int(item_id_str)
        except ValueError:
            return
        try:
            item_obj, dialog = None, None
            if item_type == "teacher":
                item_obj = next((t for t in self.teachers_temp if t.ogretmen_id == item_id), None)
                if item_obj: dialog = TeacherDialog(item_obj, self)
            elif item_type == "course":
                item_obj = next((c for c in self.courses_temp if c.ders_id == item_id), None)
                if item_obj: dialog = CourseDialog(item_obj, self)
            elif item_type == "class":
                item_obj = next((c for c in self.classes_temp if c.sinif_id == item_id), None)
                if item_obj: dialog = ClassDialog(item_obj, self)
            elif item_type == "admin":
                item_obj = next((a for a in self.admins_temp if a.idareci_id == item_id), None)
                if item_obj: dialog = AdminDialog(item_obj, self)
            elif item_type == "classroom":
                item_obj = next((c for c in self.classrooms_temp if c.derslik_id == item_id), None)
                if item_obj: dialog = DerslikDialog(item_obj, self)
            if not dialog: return
            if dialog.exec():
                data = dialog.get_data()
                if data:
                    if item_type == "teacher":
                        item_obj.ad_soyad, item_obj.brans, item_obj.musait_degil, item_obj.nobet_gunleri, item_obj.belletmen_mi, item_obj.koordinatorluk_saatleri = ( 
                            data["name"], data["branch"], data["unavailability"], data["duty_days"], data["belletmen_mi"], data["koordinatorluk_saatleri"] 
                        )
                        self.update_teacher_list()
                        self._set_teachers_dirty()
                    elif item_type == "course":
                        item_obj.ders_adi = data["name"]
                        item_obj.kisaltma = data["abbreviation"]
                        item_obj.haftalik_saat = data["hours"]
                        item_obj.brans = data["branch"]
                        item_obj.kultur_dersi_mi = data["is_kultur"]
                        item_obj.gereken_derslik_tipi = data["derslik_tipi"]
                        item_obj.blok_butunlugu_sart = data.get("blok_butunlugu_sart", 0)
                        item_obj.zorluk_seviyesi = data.get("zorluk_seviyesi", 1) # <--- EKLENDİ
                        self.update_course_list()
                        self._set_courses_dirty()
                    elif item_type == "class":
                        # 1. Eski ismi sakla
                        old_class_name = f"{item_obj.seviye}/{item_obj.sube}"
                        # 2. Sınıfı Güncelle
                        item_obj.seviye, item_obj.sube, item_obj.staj_gunleri, item_obj.ogrenci_sayisi = (
                            data["level"], data["branch"], data["staj_gunleri"], data["student_count"]
                        )
                        self.update_class_list()
                        self._set_classes_dirty()
                        # 3. Derslik Senkronizasyonu
                        new_class_name = f"{data['level']}/{data['branch']}"
                        target_classroom = next((c for c in self.classrooms_temp if c.derslik_adi == old_class_name), None)
                        if target_classroom:
                            target_classroom.derslik_adi = new_class_name
                            target_classroom.kapasite = data["student_count"]
                            self.update_classroom_list()
                            self._set_classrooms_dirty(True)
                    elif item_type == "admin":
                        item_obj.unvan, item_obj.ad_soyad = data["title"], data["name"]
                        self.update_admin_list()
                        self._set_admins_dirty()
                    elif item_type == "classroom":
                        item_obj.derslik_adi, item_obj.kapasite, item_obj.derslik_tipi = data["name"], data["capacity"], data["type"]
                        self.update_classroom_list()
                        self._set_classrooms_dirty()
        except Exception as e:
            self.show_themed_messagebox('critical', "Hata", "Kayıt düzenlenirken bir hata oluştu:", informative_text=str(e))
    def delete_item(self, item_type):
        list_widget = getattr(self, f"{item_type}_list", None)
        # TABLO SEÇİM MANTIĞI
        selected_rows = list_widget.selectionModel().selectedRows()
        if not selected_rows:
            self.show_themed_messagebox('warning', "Uyarı", "Lütfen silmek için bir veya daha fazla satır seçin.")
            return
        reply = self.show_themed_messagebox(
            'question',
            'Sil', 
            f"{len(selected_rows)} adet kaydı silmek istediğinizden emin misiniz?",
            buttons=QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            default_button=QMessageBox.StandardButton.No
        )
        if reply == QMessageBox.StandardButton.Yes:
            try:
                selected_ids = []
                # Seçili satırların 0. sütunundan ID'leri topla
                for row_index in sorted([r.row() for r in selected_rows], reverse=True):
                    item_id_str = list_widget.item(row_index, 0).text()
                    if item_id_str:
                         selected_ids.append(int(item_id_str))
                ids_to_delete = set(selected_ids)
                if item_type == "teacher":
                    self.teachers_temp = [t for t in self.teachers_temp if t.ogretmen_id not in ids_to_delete]
                    self.update_teacher_list()
                    self._set_teachers_dirty()
                elif item_type == "course":
                    self.courses_temp = [c for c in self.courses_temp if c.ders_id not in ids_to_delete]
                    self.update_course_list()
                    self._set_courses_dirty()
                elif item_type == "class":
                    # 1. Silinecek İsimleri Bul
                    class_names_to_remove = []
                    for c in self.classes_temp:
                        if c.sinif_id in ids_to_delete:
                            class_names_to_remove.append(f"{c.seviye}/{c.sube}")
                    # 2. Sil
                    self.classes_temp = [c for c in self.classes_temp if c.sinif_id not in ids_to_delete]
                    self.update_class_list()
                    self._set_classes_dirty()
                    # 3. Derslik Senkronizasyonu
                    if class_names_to_remove:
                        self.classrooms_temp = [c for c in self.classrooms_temp if c.derslik_adi not in class_names_to_remove]
                        self.update_classroom_list()
                        self._set_classrooms_dirty(True)
                elif item_type == "admin":
                    self.admins_temp = [a for a in self.admins_temp if a.idareci_id not in ids_to_delete]
                    self.update_admin_list()
                    self._set_admins_dirty()
                elif item_type == "classroom":
                    self.classrooms_temp = [c for c in self.classrooms_temp if c.derslik_id not in ids_to_delete]
                    self.update_classroom_list()
                    self._set_classrooms_dirty()
            except Exception as e:
                self.show_themed_messagebox('critical', "Hata", "Kayıt silinirken bir hata oluştu:", informative_text=str(e))
    def on_teacher_constraint_press(self, row, column):
        if column == 0: return
        if not self.constraint_teacher_selector.currentData() or self.constraint_teacher_selector.currentData() == -1:
            self.show_themed_messagebox('warning', "Uyarı", "Lütfen önce bir öğretmen seçin.")
            return
        self.is_dragging_constraint = True
        item = self.constraint_table.item(row, column)
        if item is None:
            item = QTableWidgetItem("")
            self.constraint_table.setItem(row, column, item)
        # --- YENİ KOD: Modu ve mevcut rengi kontrol et ---
        mode = self.teacher_constraint_mode_selector.currentText()
        current_data = item.data(Qt.ItemDataRole.UserRole)
        if mode == "Müsait Değil":
            # Eğer hücre "unavailable" ise sil, değilse "unavailable" yap
            self.drag_paint_mode = "erase_unavailable" if current_data == "unavailable" else "paint_unavailable"
        elif mode == "Koordinatörlük Görevi":
            # Eğer hücre "koordinatorluk" ise sil, değilse "koordinatorluk" yap
            self.drag_paint_mode = "erase_koordinatorluk" if current_data == "koordinatorluk" else "paint_koordinatorluk"
        # --- YENİ KOD SONU ---
        self.on_teacher_constraint_cell_entered(row, column)   
    def on_teacher_constraint_cell_entered(self, row, column):
        """Sürükleme devam ederken (fare hücreye girdiğinde) boyama/silme işlemi yapar."""
        if not self.is_dragging_constraint: 
            return
        item = self.constraint_table.item(row, column)
        if item is None:
            item = QTableWidgetItem("")
            self.constraint_table.setItem(row, column, item)
        # --- YENİ KOD: Moda göre boya/sil ---
        current_data = item.data(Qt.ItemDataRole.UserRole)
        if self.drag_paint_mode == "paint_unavailable":
            # Koordinatörlüğü ezebilir, ama kilitli dersi (programdan) ezemez
            if current_data != "locked":
                item.setData(Qt.ItemDataRole.UserRole, "unavailable")
                item.setText("X")
        elif self.drag_paint_mode == "erase_unavailable":
            if current_data == "unavailable":
                item.setData(Qt.ItemDataRole.UserRole, None)
                item.setText("")
        elif self.drag_paint_mode == "paint_koordinatorluk":
            if current_data != "locked":
                item.setData(Qt.ItemDataRole.UserRole, "koordinatorluk")
                item.setText("Koor")
        elif self.drag_paint_mode == "erase_koordinatorluk":
            if current_data == "koordinatorluk":
                item.setData(Qt.ItemDataRole.UserRole, None)
                item.setText("")
    def on_teacher_constraint_release(self, event):
        self.is_dragging_constraint = False
        self.drag_paint_mode = None
    def load_teacher_constraints(self):
        """
        (GÜNCELLENDİ) Kısıtlamaları yükler ve Müsait Değil (Kırmızı)
        ve Koordinatörlük (Mavi) olarak iki ayrı renkte boyar.
        """
        self.setup_schedule_table(self.constraint_table)
        teacher_id = self.constraint_teacher_selector.currentData()
        if teacher_id == -1 or teacher_id is None: 
            self.constraint_table.viewport().update()
            return
        try:
            teacher = next(t for t in self.teachers_temp if t.ogretmen_id == teacher_id)
            # 1. Kısıtlı saatleri (Müsait Değil) işle
            busy_slots = set()
            if teacher.musait_degil:
                for part in teacher.musait_degil.split(';'):
                    if ':' not in part: continue
                    day_str, slots_str = part.split(':')
                    for slot_str in slots_str.split(','):
                        if slot_str.strip().isdigit():
                            busy_slots.add((int(day_str), int(slot_str)))
            # 2. Koordinatörlük saatlerini işle
            koor_slots = set()
            if teacher.koordinatorluk_saatleri:
                for part in teacher.koordinatorluk_saatleri.split(';'):
                    if ':' not in part: continue
                    day_str, slots_str = part.split(':')
                    for slot_str in slots_str.split(','):
                        if slot_str.strip().isdigit():
                            koor_slots.add((int(day_str), int(slot_str)))
            # 3. Tabloyu boya
            for r in range(self.constraint_table.rowCount()):
                for c in range(1, self.constraint_table.columnCount()):
                    period_idx = c - 1
                    day_idx = r
                    item = self.constraint_table.item(day_idx, c)
                    if item is None:
                        item = QTableWidgetItem("")
                        self.constraint_table.setItem(day_idx, c, item)
                    slot = (day_idx, period_idx)
                    if slot in busy_slots:
                        item.setData(Qt.ItemDataRole.UserRole, "unavailable") # Kırmızı boya
                        #item.setText("X") # İçine 'X' yaz (isteğe bağlı)
                    elif slot in koor_slots:
                        item.setData(Qt.ItemDataRole.UserRole, "koordinatorluk") # Mavi boya
                        item.setText("Koor") # İçine 'Koor' yaz
                    else:
                        item.setData(Qt.ItemDataRole.UserRole, None) # Rengi temizle
                        item.setText("") # Metni temizle
        except StopIteration:
            pass 
        except Exception as e:
            print(f"Öğretmen kısıtlamaları yüklenirken hata: {e}")
        self.constraint_table.viewport().update()   
    def save_teacher_constraints(self):
        """
        (GÜNCELLENDİ) Kısıtlama tablosundaki değişiklikleri (Müsait Değil ve Koordinatörlük)
        DOĞRUDAN VERİTABANINA kaydeder.
        """
        teacher_id = self.constraint_teacher_selector.currentData()
        if teacher_id is None or teacher_id == -1:
            self.show_themed_messagebox('warning', "Uyarı", "Kaydetmek için lütfen bir öğretmen seçin.")
            return
        # 1. Arayüzdeki tabloyu tara ve iki ayrı kısıtlama listesi oluştur
        unavailable_parts = []
        koordinatorluk_parts = []
        for day_idx in range(self.constraint_table.rowCount()):
            busy_slots = []
            koor_slots = []
            for p_idx in range(1, self.constraint_table.columnCount()):
                item = self.constraint_table.item(day_idx, p_idx)
                if item:
                    data = item.data(Qt.ItemDataRole.UserRole)
                    if data == "unavailable":
                        busy_slots.append(str(p_idx - 1))
                    elif data == "koordinatorluk":
                        koor_slots.append(str(p_idx - 1))
            if busy_slots:
                unavailable_parts.append(f"{day_idx}:{','.join(busy_slots)}")
            if koor_slots:
                koordinatorluk_parts.append(f"{day_idx}:{','.join(koor_slots)}")
        unavailability_str = ";".join(unavailable_parts)
        koordinatorluk_str = ";".join(koordinatorluk_parts)
        try:
            # 2. Güncellenecek öğretmeni GEÇİCİ HAFIZADA (temp) bul
            teacher_to_update = next(t for t in self.teachers_temp if t.ogretmen_id == teacher_id)
            # 3. Öğretmen nesnesinin alanlarını güncelle
            teacher_to_update.musait_degil = unavailability_str
            teacher_to_update.koordinatorluk_saatleri = koordinatorluk_str
            # 4. Veritabanını GÜNCELLE
            if teacher_to_update.ogretmen_id > 0:
                database.update_teacher(teacher_to_update)
            else:
                self.show_themed_messagebox('warning', "Uyarı", "Yeni eklenen bir öğretmenin kısıtlamalarını kaydetmeden önce,\nlütfen 'Veri Yönetimi' sekmesindeki ana 'Kaydet' butonuna basarak\nöğretmeni veritabanına ekleyin.")
                return
            # 5. Başarılı kayıttan sonra, tüm listeleri veritabanıyla senkronize et
            self._load_teachers_state() 
            # 6. Arayüzü hafızadaki son durumla yenile
            self.load_teacher_constraints() 
            self.show_themed_messagebox('information', "Başarılı", f"'{teacher_to_update.ad_soyad}' için kısıtlamalar veritabanına başarıyla kaydedildi.")
        except StopIteration:
            self.show_themed_messagebox('warning', "Uyarı", "Öğretmen verisi bulunamadı. Lütfen 'Veri Yönetimi' sekmesinden öğretmeni kaydedin.")
        except Exception as e:
            self.show_themed_messagebox('critical', "Hata", "Kısıtlamalar kaydedilirken bir hata oluştu:", informative_text=str(e))
# >>> Lejant tablosunun sütun larını ve başlık larını oluşturur.
    def setup_legend_table(self, table_widget):
        """Lejant tablosunun temel yapısını (sütunlar, başlıklar vb.) ayarlar."""
        table_widget.setColumnCount(3) # <<-- Lejant tablosunun sütun sayısı.
        table_widget.setHorizontalHeaderLabels(["DERSİN ADI", "H.D.S.", "ÖĞRETMENİN ADI"])
        table_widget.verticalHeader().setVisible(False)
        table_widget.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)# <<-- İlk sütunun genişliğini esnetir.
        table_widget.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)# <<-- 2. sütunu içeriğe sığdırır
        table_widget.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)# <<-- 3. sütunun genişliğini esnetir
        table_widget.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
    def refresh_legend_table(self, class_id):
        """
        Lejant tablosunu doldurur. 
        ÖZELLİKLER: 
        1. Kırmızı Alarm: HDS ile Yerleşen sayı tutmazsa satır kızarır.
        2. Hover Data: Etkileşimli vurgulama için verileri saklar.
        """
        legend = self.class_schedule_legend
        legend.setRowCount(0)
        if class_id is None or class_id == -1:
            legend.setFixedHeight(0)
            return
        all_teachers_lookup = {t.ogretmen_id: t for t in self.teachers_temp} # Hafızadan al
        # 1. PROGRAMDAKİ GERÇEK YERLEŞEN DERSLERİ SAY
        placed_counts = defaultdict(int)
        if class_id in self.scheduler_logic.solution_by_class_temp:
            grid = self.scheduler_logic.solution_by_class_temp[class_id]
            for day_data in grid.values():
                for period_data in day_data.values():
                    # Hücre içeriği liste olabilir, tek tek say
                    entries = period_data if isinstance(period_data, list) else [period_data]
                    for entry in entries:
                        if entry: placed_counts[entry.course_id] += 1
        # 2. VERİLERİ HAZIRLA
        legend_data = {}
        assigned_courses = database.get_courses_for_class(class_id)
        for course in assigned_courses:
            course_id = course.ders_id
            teacher_ids = database.get_teachers_for_class_course(class_id, course_id)
            if not teacher_ids: continue 
            if course_id not in legend_data:
                ders_bilgi_str = f"{course.ders_adi} ({course.kisaltma})"
                gereken_tip = getattr(course, 'gereken_derslik_tipi', "").strip()
                if gereken_tip and gereken_tip.upper() != "NORMAL":
                    ders_bilgi_str += f" [{gereken_tip.upper()}]"
                legend_data[course_id] = {
                    "course_id": course_id, # Hover için sakla
                    "ders_bilgi": ders_bilgi_str,
                    "hds": course.haftalik_saat,
                    "yerlesen": placed_counts[course_id], # Hesaplanan değer
                    "ogretmenler": set()
                }
            for teacher_id in teacher_ids:
                teacher = all_teachers_lookup.get(teacher_id)
                if teacher:
                    legend_data[course_id]["ogretmenler"].add(teacher.ad_soyad)
        legend.setRowCount(len(legend_data))
        sorted_data = sorted(legend_data.values(), key=lambda x: locale.strxfrm(x['ders_bilgi']))
        # 3. TABLOYU DOLDUR VE RENKLENDİR
        for row, data in enumerate(sorted_data):
            font = QFont()
            font.setPointSize(8) # Biraz daha okunaklı olsun
            # Hata Durumu Kontrolü (Kırmızı Alarm)
            is_error = data["hds"] != data["yerlesen"]
            bg_color = QColor("#FFCCCC") if is_error else QColor("white") # Açık Kırmızı veya Beyaz
            text_color = QColor("red") if is_error else QColor("black")
            # Ders Adı
            item_ders = QTableWidgetItem(data["ders_bilgi"])
            item_ders.setData(Qt.ItemDataRole.UserRole, data["course_id"]) # HOVER İÇİN ÖNEMLİ
            item_ders.setBackground(bg_color)
            item_ders.setForeground(text_color)
            item_ders.setFont(font)
            legend.setItem(row, 0, item_ders)
            # Saat (HDS / Yerleşen)
            saat_text = f"{data['hds']}"
            if is_error:
                saat_text = f"{data['hds']} (Y:{data['yerlesen']})" # Hata varsa detay göster
            item_hds = QTableWidgetItem(saat_text)
            item_hds.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            item_hds.setBackground(bg_color)
            item_hds.setForeground(text_color)
            item_hds.setFont(font)
            legend.setItem(row, 1, item_hds)
            # Öğretmenler
            ogretmen_isimleri = ", ".join(sorted(list(data["ogretmenler"]), key=locale.strxfrm))
            item_ogretmen = QTableWidgetItem(ogretmen_isimleri)
            item_ogretmen.setBackground(bg_color)
            item_ogretmen.setForeground(text_color)
            item_ogretmen.setFont(font)
            legend.setItem(row, 2, item_ogretmen)
        # Yükseklik Ayarı
        for row in range(legend.rowCount()):
            legend.setRowHeight(row, 24)
        h = legend.horizontalHeader().height() + 4
        for i in range(legend.rowCount()):
            h += legend.rowHeight(i)
        legend.setFixedHeight(h)
    def _on_legend_item_entered(self, item):
        """
        Lejant tablosunda bir dersin üzerine gelindiğinde,
        yukarıdaki ana program tablosunda o dersi vurgular (Highlight).
        """
        schedule_table = self.class_schedule_table
        if not item or not schedule_table: return
        # 1. Lejanttaki satırdan Course ID'yi bul
        row = item.row()
        id_item = self.class_schedule_legend.item(row, 0) # ID 0. sütundaki item'ın verisinde saklı
        target_course_id = id_item.data(Qt.ItemDataRole.UserRole)
        if not target_course_id: return
        # 2. Ana Tabloyu Tara ve Eşleşenleri Boya
        highlight_color = QColor("#FFF59D") # Açık Sarı Vurgu Rengi
        # Performans için: Önceki boyamaları temizlemek yerine
        # sadece o an tabloyu yenilemek daha temizdir, ama titreme yapabilir.
        # Bu yüzden manuel boyama yapıyoruz.
        # Önce tabloyu varsayılan renklerine döndür (Temizle)
        # Not: Bu işlem biraz maliyetli olabilir, ama PyQt hızlıdır.
        # Alternatif: Son boyananları bir listede tutup sadece onları geri alabiliriz.
        # Şimdilik temiz bir görüntü için refresh_schedule_table çağırıyoruz.
        # (Eğer çok titreme yaparsa sadece renk değişimi yapan bir kod yazarız)
        self.refresh_schedule_table(self.schedule_class_selector.currentData(), 'class')
        # Şimdi Eşleşenleri Sarı Yap
        for r in range(schedule_table.rowCount()):
            for c in range(1, schedule_table.columnCount()):
                cell_item = schedule_table.item(r, c)
                if not cell_item: continue
                # Hücre verisini al (ScheduleEntry)
                entry = cell_item.data(Qt.ItemDataRole.UserRole)
                if entry and hasattr(entry, 'course_id'):
                    if entry.course_id == target_course_id:
                        # EŞLEŞTİ! Rengi değiştir
                        cell_item.setBackground(highlight_color)
                        # Fontu da kalın yapabiliriz
                        f = cell_item.font()
                        f.setBold(True)
                        cell_item.setFont(f)
    def _populate_scheduler_logic_from_solution(self):
        """
        (FİNAL DÜZELTME v9 - BLOK DOLDURMA MODU)
        Gelen ders nesnelerini alıp, SÜRELERİ KADAR sonraki hücreleri de doldurur.
        Örn: 2 saatlik ders 1. saate gelirse, 2. saati de otomatik doldurur.
        """
        print("\n" + "="*50)
        print("🚀 VERİ AKTARIMI: BLOK DOLDURMA MODU")
        print("="*50)
        # Hafızayı temizle
        self.scheduler_logic.solution_by_class_temp = {}
        self.scheduler_logic.solution_by_teacher_temp = {}
        if not self.solution_by_class:
            return
        all_entries = []
        # --- ADIM 1: Düzleştirme (Flattening) ---
        for class_key, class_data in self.solution_by_class.items():
            if isinstance(class_data, list):
                for item in class_data:
                    if isinstance(item, scheduler_logic.ScheduleEntry): all_entries.append(item)
            elif isinstance(class_data, dict):
                for k1, v1 in class_data.items():
                    if isinstance(v1, scheduler_logic.ScheduleEntry): all_entries.append(v1)
                    elif isinstance(v1, dict):
                         for k2, v2 in v1.items():
                             if isinstance(v2, scheduler_logic.ScheduleEntry): all_entries.append(v2)
        print(f"📦 Toplam Ana Blok Sayısı: {len(all_entries)}")
        # --- ADIM 2: Yerleştirme ve Genişletme ---
        total_slots_filled = 0
        for entry in all_entries:
            try:
                # Koordinatları ve Süreyi Al
                start_day = entry.day_idx
                start_period = entry.period_idx
                # DİKKAT: scheduler.py'de 'course_weekly_hours' alanına 'duration' (blok süresi) atanmıştı.
                # Eğer 0 veya hatalı gelirse en az 1 kabul et.
                duration = getattr(entry, 'course_weekly_hours', 1)
                if duration < 1: duration = 1
                # İsimleri tamamla (Görsel için)
                if not entry.course_abbr or entry.course_abbr == "???":
                    c_obj = self.courses_temp_map.get(entry.course_id)
                    entry.course_abbr = c_obj.kisaltma if c_obj else "???"
                    # Gerçek haftalık saati buraya yazarsak karışıklık olabilir, 
                    # o yüzden sadece görsel metinleri düzeltelim.
                if not entry.class_name or entry.class_name == "BİLİNMİYOR":
                    cl_obj = self.classes_temp_map.get(entry.class_id)
                    entry.class_name = f"{cl_obj.seviye}/{cl_obj.sube}" if cl_obj else "BİLİNMİYOR"
                if not entry.teacher_name or entry.teacher_name == "BİLİNMİYOR":
                     t_obj = self.teachers_temp_map.get(entry.teacher_id)
                     entry.teacher_name = t_obj.ad_soyad if t_obj else "BİLİNMİYOR"
                # --- KRİTİK DÖNGÜ: Süre kadar ilerleyerek doldur ---
                for i in range(duration):
                    current_period = start_period + i
                    # Güvenlik: Gün sınırını aşma
                    if current_period >= self.num_schedule_periods:
                        print(f"⚠️ UYARI: Ders taşması engellendi (Sınıf {entry.class_id}, Gün {start_day}, Saat {current_period})")
                        continue
                    # Bu slot için yeni bir kopya oluştur (Referans karışmasın)
                    slot_entry = copy.copy(entry)
                    slot_entry.period_idx = current_period # Saati güncelle
                    # 1. Sınıf Programına Ekle
                    self.scheduler_logic.add_entry_to_memory(slot_entry, start_day, current_period)
                    # 2. Öğretmen Programına Ekle (Ana Öğretmen)
                    self._add_entry_to_teacher_memory(entry.teacher_id, slot_entry, start_day, current_period)
                    # 3. Ortak Öğretmenleri Ekle
                    if hasattr(entry, 'teacher_ids') and entry.teacher_ids:
                        for tid in entry.teacher_ids:
                            if tid != entry.teacher_id:
                                t_entry = copy.copy(slot_entry)
                                t_entry.teacher_id = tid
                                self._add_entry_to_teacher_memory(tid, t_entry, start_day, current_period)
                    total_slots_filled += 1
            except Exception as e: 
                print(f"❌ Yerleştirme Hatası: {e}")
        print("-" * 50)
        print(f"📊 SONUÇ: {total_slots_filled} adet ders saati (slot) dolduruldu.")
        print(f"ℹ️ (Beklenen 1142'ye yakın olmalı)")
        print("=" * 50 + "\n")
    def _add_entry_to_teacher_memory(self, teacher_id, entry, day, period):
        """Yardımcı fonksiyon: Öğretmen hafızasına güvenli ekleme"""
        if teacher_id not in self.scheduler_logic.solution_by_teacher_temp:
            self.scheduler_logic.solution_by_teacher_temp[teacher_id] = {}
        if day not in self.scheduler_logic.solution_by_teacher_temp[teacher_id]:
            self.scheduler_logic.solution_by_teacher_temp[teacher_id][day] = {}
        self.scheduler_logic.solution_by_teacher_temp[teacher_id][day][period] = entry
    def run_scheduler(self):
        selected_items = self.scheduler_class_list.selectedItems()
        if not selected_items:
            self.show_themed_messagebox('warning', "Hata", "Lütfen en az bir sınıf seçin.")
            return
        selected_class_ids = [item.data(Qt.ItemDataRole.UserRole) for item in selected_items]
        # 2. Ayarları Topla
        options = scheduler.ScheduleOptions(
            max_time_seconds=self.sched_time_slider.value(),
            teacher_max_daily_hours=self.sched_daily_limit_spin.value(), 
            num_days=self.num_schedule_days,
            num_periods=self.num_schedule_periods
        )
        try:
            print(f"Garson Ordusu göreve çağrılıyor... (Süre: {options.max_time_seconds}s)")
            # --- ADIM 1: Scheduler'ı Çalıştır ---
            solution_data, message = scheduler.create_schedule_with_assignments(options)
            if not solution_data or not solution_data.get('by_class'):
                print("❌ Çözüm bulunamadı veya boş döndü.")
                self.show_themed_messagebox('warning', "Başarısız", f"Çözüm Bulunamadı:\n{message}")
                return
            # --- ADIM 2: Veriyi Hazırla ---
            raw_data = solution_data.get('by_class', {})
            self.solution_by_class = raw_data
            self._populate_scheduler_logic_from_solution() 
            # --- ADIM 3: Veritabanına KAYDET ---
            try:
                print(f"📦 Veriler veritabanına kaydediliyor... (Veri: {len(raw_data)} sınıf)")
                # 1. SQL Veritabanına Kaydet
                save_success = database.save_schedule(raw_data)
                if not save_success:
                    raise Exception("Veritabanına kayıt işleminden 'False' döndü.")
                # ----------------------------------------------------------------
                # 🔥 KRİTİK HAMLE: ESKİ JSON DOSYALARINI TEMİZLE
                # Program açılışta DB yerine JSON okuduğu için (ve JSON boş kaldığı için)
                # eski JSON dosyasını siliyoruz ki program DB'den okumaya zorlansın.
                # ----------------------------------------------------------------
                print("🧹 Temizlik: Eski çözüm dosyaları (JSON) siliniyor...")
                try:
                    # Mevcut klasördeki tüm _solution.json biten dosyaları bul
                    json_files = glob.glob("*_solution.json")
                    for jf in json_files:
                        try:
                            os.remove(jf)
                            print(f"   -> Silindi: {jf}")
                        except:
                            pass
                except Exception as e_del:
                    print(f"⚠️ JSON silme uyarısı: {e_del}")
                # ----------------------------------------------------------------
                print("✓ Kayıt ve Temizlik işlemi tamamlandı.")
            except Exception as e:
                print(f"❌ Kayıt Hatası: {e}")
                import traceback
                traceback.print_exc()
                self.show_themed_messagebox('critical', "Kayıt Hatası", f"Hata:\n{e}")
                return 
            # --- ADIM 4: Arayüzü Güncelle ---
            self.show_themed_messagebox('information', "Başarılı", f"İşlem Tamamlandı!\n{message}")
            print("🔄 Arayüz verileri veritabanından taze olarak yeniden yükleniyor...")
            self._load_saved_schedule() 
            self._populate_scheduler_logic_from_solution() 
            current_class_id = self.schedule_class_selector.currentData()
            if current_class_id and current_class_id != -1:
                self.refresh_schedule_table(current_class_id, 'class')
                self.refresh_legend_table(current_class_id)
            current_teacher_id = self.schedule_teacher_selector.currentData()
            if current_teacher_id and current_teacher_id != -1:
                self.refresh_schedule_table(current_teacher_id, 'teacher')
        except Exception as e:
            self.show_themed_messagebox('critical', "Kritik Hata", 
                                        "Program çalışırken beklenmedik bir hata oluştu.", 
                                        informative_text=self._format_exception_details(e))
            import traceback
            traceback.print_exc()    
    def _validate_before_schedule(self, selected_class_ids):
        """
        Çizelge oluşturmadan önce veri bütünlüğünü kontrol eder.
        Returns: Hata listesi (boşsa sorun yok)
        """
        errors = []
        # 1. Öğretmen atanmamış dersler kontrolü
        for class_id in selected_class_ids:
            class_obj = next((c for c in self.classes_temp if c.sinif_id == class_id), None)
            if not class_obj:
                continue
            sinif_adi = f"{class_obj.seviye}/{class_obj.sube}"
            courses = database.get_courses_for_class(class_id)
            for course in courses:
                teacher_ids = database.get_teachers_for_class_course(class_id, course.ders_id)
                if not teacher_ids:
                    errors.append(f"❌ {sinif_adi} - {course.ders_adi} dersine öğretmen atanmamış!")
        # 2. Öğretmen kısıtlama çakışması kontrolü
        for teacher in self.teachers_temp:
            if teacher.musait_degil or teacher.koordinatorluk_saatleri:
                busy_str = (teacher.musait_degil or "") + ";" + (teacher.koordinatorluk_saatleri or "")
                try:
                    day_slots = {}
                    for part in busy_str.split(';'):
                        if ':' not in part:
                            continue
                        day_str, slots_str = part.split(':')
                        day_idx = int(day_str)
                        if day_idx not in day_slots:
                            day_slots[day_idx] = []
                        for slot_str in slots_str.split(','):
                            if slot_str:
                                period_idx = int(slot_str)
                                if period_idx in day_slots[day_idx]:
                                    errors.append(f"⚠️ {teacher.ad_soyad}: Çakışan kısıtlama (Gün {day_idx}, Saat {period_idx})")
                                day_slots[day_idx].append(period_idx)
                except Exception as e:
                    errors.append(f"⚠️ {teacher.ad_soyad}: Geçersiz kısıtlama formatı ({str(e)})")
        # 3. Sınıf kısıtlama kontrolü
        for class_id in selected_class_ids:
            class_obj = next((c for c in self.classes_temp if c.sinif_id == class_id), None)
            if not class_obj:
                continue
            sinif_adi = f"{class_obj.seviye}/{class_obj.sube}"
            if class_obj.kapali_saatler or class_obj.staj_gunleri:
                closed_str = (class_obj.kapali_saatler or "") + ";" + (class_obj.staj_gunleri or "")
                try:
                    for part in closed_str.split(';'):
                        if ':' not in part:
                            continue
                        day_str, slots_str = part.split(':')
                        day_idx = int(day_str)
                        for slot_str in slots_str.split(','):
                            if slot_str:
                                period_idx = int(slot_str)
                                if period_idx >= self.num_schedule_periods:
                                    errors.append(f"⚠️ {sinif_adi}: Geçersiz saat indeksi ({period_idx})")
                except Exception as e:
                    errors.append(f"⚠️ {sinif_adi}: Geçersiz kısıtlama formatı ({str(e)})")
        # 4. Haftalık ders saati kontrolü
        for class_id in selected_class_ids:
            class_obj = next((c for c in self.classes_temp if c.sinif_id == class_id), None)
            if not class_obj:
                continue
            sinif_adi = f"{class_obj.seviye}/{class_obj.sube}"
            courses = database.get_courses_for_class(class_id)
            total_hours = sum(course.haftalik_saat for course in courses)
            available_slots = self.num_schedule_days * self.num_schedule_periods
            # Kapalı saatleri çıkar
            if class_obj.kapali_saatler or class_obj.staj_gunleri:
                closed_str = (class_obj.kapali_saatler or "") + ";" + (class_obj.staj_gunleri or "")
                closed_count = 0
                try:
                    for part in closed_str.split(';'):
                        if ':' in part:
                            _, slots_str = part.split(':')
                            closed_count += len([s for s in slots_str.split(',') if s])
                except:
                    pass
                available_slots -= closed_count
            if total_hours > available_slots:
                errors.append(f"⚠️ {sinif_adi}: Toplam ders saati ({total_hours}) müsait saatten ({available_slots}) fazla!")
        # 5. Ortak Boşluk Kontrolü (Ölümcül Kilitlenme Analizi)
        # Sınıfın kapalı olduğu saatler ile öğretmenin kapalı olduğu saatler çakışıyor mu?
        # Tüm öğretmenlerin meşguliyet haritasını çıkar
        teacher_busy_map = {}
        for teacher in self.teachers_temp:
            busy_set = set()
            if teacher.musait_degil or teacher.koordinatorluk_saatleri:
                busy_total = (teacher.musait_degil or "") + ";" + (teacher.koordinatorluk_saatleri or "")
                for part in busy_total.split(';'):
                    if ':' in part:
                        d_str, slots = part.split(':')
                        for s in slots.split(','):
                            if s.isdigit(): busy_set.add((int(d_str), int(s)))
            teacher_busy_map[teacher.ogretmen_id] = busy_set
        # Her sınıfın derslerini kontrol et
        for class_id in selected_class_ids:
            class_obj = next((c for c in self.classes_temp if c.sinif_id == class_id), None)
            if not class_obj: continue
            # Sınıfın kapalı saatleri
            class_closed_set = set()
            if class_obj.kapali_saatler or class_obj.staj_gunleri:
                class_total = (class_obj.kapali_saatler or "") + ";" + (class_obj.staj_gunleri or "")
                for part in class_total.split(';'):
                    if ':' in part:
                        d_str, slots = part.split(':')
                        for s in slots.split(','):
                            if s.isdigit(): class_closed_set.add((int(d_str), int(s)))
            # Sınıfın derslerini ve atanan öğretmenleri al
            courses = database.get_courses_for_class(class_id)
            total_slots = self.num_schedule_days * self.num_schedule_periods
            for course in courses:
                teacher_ids = database.get_teachers_for_class_course(class_id, course.ders_id)
                for tid in teacher_ids:
                    teacher_busy = teacher_busy_map.get(tid, set())
                    # Sınıfın VE Öğretmenin kapalı olduğu toplam saat sayısı
                    combined_busy = class_closed_set.union(teacher_busy)
                    # Geriye kalan boş saat sayısı, dersin haftalık saatinden az mı?
                    available_slots = total_slots - len(combined_busy)
                    if available_slots < course.haftalik_saat:
                        errors.append(
                            f"⛔ KİLİTLENME: {class_obj} - {course.ders_adi} dersi yerleşemez!\n"
                            f"   Öğretmen ({tid}) ve Sınıf kısıtlamaları nedeniyle sadece {available_slots} saat boş yer var.\n"
                            f"   Dersin ihtiyacı: {course.haftalik_saat} saat."
                        )
        return errors
    def analyze_infeasibility_reasons(self, selected_class_ids, strict_mode=False):
        """
        INFEASIBLE hatasının nedenini bulmak için detaylı analiz yapar.
        (GÜNCELLENDİ v6: Scheduler ile %100 uyumlu Ortak Gün Analizi)
        """
        print(f"\n🔍 KISITLAMA ANALİZİ (Strict Mode: {strict_mode})...\n")
        issues_found = []
        all_assignments = database.get_assignments()
        all_courses = {c.ders_id: c for c in self.courses_temp}
        all_teachers = {t.ogretmen_id: t for t in self.teachers_temp}
        # 1. Verileri Hazırla
        class_data = {}
        for cid in selected_class_ids:
            c_obj = self.classes_temp_map.get(cid)
            closed_slots = set()
            staj_days = set()
            if c_obj:
                # Staj
                if c_obj.staj_gunleri:
                    for part in c_obj.staj_gunleri.split(';'):
                        if ':' in part:
                            d, _ = part.split(':')
                            if d.isdigit(): staj_days.add(int(d))
                # Kapalı Saatler
                if c_obj.kapali_saatler:
                    for part in c_obj.kapali_saatler.split(';'):
                        if ':' in part:
                            d, s = part.split(':')
                            if d.isdigit():
                                for x in s.split(','):
                                    if x.strip(): closed_slots.add((int(d), int(x)))
            class_data[cid] = {'staj': staj_days, 'closed': closed_slots}
        teacher_data = {}
        for tid, tobj in all_teachers.items():
            busy_slots = set()
            full_str = (tobj.musait_degil or "") + ";" + (tobj.koordinatorluk_saatleri or "")
            if full_str:
                for part in full_str.split(';'):
                    if ':' in part:
                        d, s = part.split(':')
                        if d.isdigit():
                            for x in s.split(','):
                                if x.strip(): busy_slots.add((int(d), int(x)))
            teacher_data[tid] = busy_slots
        # 2. Analiz
        for class_id, course_id, teacher_id in all_assignments:
            if class_id not in selected_class_ids or teacher_id == 0: continue
            course = all_courses.get(course_id)
            teacher = all_teachers.get(teacher_id)
            klass = self.classes_temp_map.get(class_id)
            if not course or not teacher: continue
            c_info = class_data.get(class_id, {'staj': set(), 'closed': set()})
            t_busy = teacher_data.get(teacher_id, set())
            # Ortak Günleri Bul
            available_days = set()
            max_contiguous_per_day = {}
            for d in range(self.num_schedule_days):
                if d in c_info['staj']: continue # Staj günü iptal
                # O günkü açık slotları say
                daily_slots = []
                for p in range(self.num_schedule_periods):
                    if (d, p) not in c_info['closed'] and (d, p) not in t_busy:
                        daily_slots.append(p)
                # En az 2 saat boşluk varsa "Müsait Gün" say
                if len(daily_slots) >= 2:
                    available_days.add(d)
                    # Blok kontrolü için en uzun zinciri bul
                    if daily_slots:
                        curr, maxn = 1, 1
                        for i in range(len(daily_slots)-1):
                            if daily_slots[i+1] == daily_slots[i] + 1: curr += 1
                            else: maxn = max(maxn, curr); curr = 1
                        maxn = max(maxn, curr)
                        max_contiguous_per_day[d] = maxn
                    else:
                        max_contiguous_per_day[d] = 0
            # --- KURALLAR ---
            if course.haftalik_saat == 5:
                # Eğer ortak gün sayısı < 2 ise -> HATA
                if len(available_days) < 2:
                    issues_found.append(
                        f"⛔ 5 SAAT GÜN YETERSİZ: {klass} - {course.ders_adi} ({teacher.ad_soyad})\n"
                        f"   Bu ders için en az 2 ORTAK gün gerekiyor.\n"
                        f"   Sınıf ve Öğretmen kısıtlamaları yüzünden sadece {len(available_days)} gün uygun."
                    )
                # Eğer tam 2 gün varsa -> Biri 3 saat BLOK olmalı
                elif len(available_days) == 2 and strict_mode:
                    can_fit_3_block = any(s >= 3 for s in max_contiguous_per_day.values())
                    if not can_fit_3_block:
                        issues_found.append(
                            f"⛔ 5 SAAT BLOK HATASI: {klass} - {course.ders_adi} ({teacher.ad_soyad})\n"
                            f"   Sadece 2 ortak gün var ({list(available_days)}). 5 saati sığdırmak için 3+2 şart.\n"
                            f"   Ancak ne öğretmende ne sınıfta o günlerde 3 saat ARALIKSIZ boşluk yok.\n"
                            f"   (Mevcut en uzun bloklar: {max_contiguous_per_day})"
                        )
        return issues_found
    def _enhance_scheduler_error_message(self, original_message, selected_class_ids):
        """
        Scheduler'dan gelen genel hata mesajını detaylandırır.
        """
        enhanced = original_message + "\n\n📋 Olası Sebepler:\n\n"
        # Öğretmen yoğunluğu analizi
        teacher_workload = {}
        for class_id in selected_class_ids:
            courses = database.get_courses_for_class(class_id)
            for course in courses:
                teacher_ids = database.get_teachers_for_class_course(class_id, course.ders_id)
                for tid in teacher_ids:
                    if tid not in teacher_workload:
                        teacher_workload[tid] = 0
                    teacher_workload[tid] += course.haftalik_saat
        # Aşırı yüklü öğretmenler
        overloaded = []
        max_weekly = self.num_schedule_days * self.num_schedule_periods
        for tid, hours in teacher_workload.items():
            teacher = next((t for t in self.teachers_temp if t.ogretmen_id == tid), None)
            if teacher and hours > max_weekly * 0.8:  # %80'den fazla
                overloaded.append(f"  • {teacher.ad_soyad}: {hours} saat/hafta")
        if overloaded:
            enhanced += "⚠️ Aşırı yüklü öğretmenler:\n" + "\n".join(overloaded) + "\n\n"
        # Kısıtlama yoğunluğu
        highly_constrained = []
        for teacher in self.teachers_temp:
            if teacher.ogretmen_id in teacher_workload:
                busy_str = (teacher.musait_degil or "") + ";" + (teacher.koordinatorluk_saatleri or "")
                if busy_str.count(',') > 10:  # 10'dan fazla meşgul saat
                    highly_constrained.append(f"  • {teacher.ad_soyad}: Çok fazla kısıtlama var")
        if highly_constrained:
            enhanced += "⚠️ Kısıtlaması yoğun öğretmenler:\n" + "\n".join(highly_constrained) + "\n\n"
        enhanced += "💡 Öneriler:\n"
        enhanced += "  • Bazı dersleri farklı öğretmenlere atamayı deneyin\n"
        enhanced += "  • Öğretmen kısıtlamalarını azaltın\n"
        enhanced += "  • Sınıf kısıtlamalarını gözden geçirin\n"
        enhanced += "  • Haftalık ders saatlerini kontrol edin"
        return enhanced
    def _format_exception_details(self, exception):
        """
        Python exception'ını kullanıcı dostu formata çevirir.
        """
        import traceback
        error_type = type(exception).__name__
        error_msg = str(exception)
        # Stack trace'in son satırını al
        tb_lines = traceback.format_tb(exception.__traceback__)
        last_call = tb_lines[-1].strip() if tb_lines else "Bilinmiyor"
        formatted = f"🔴 Hata Tipi: {error_type}\n\n"
        formatted += f"📝 Mesaj: {error_msg}\n\n"
        formatted += f"📍 Konum: {last_call}\n\n"
        # Yaygın hatalara özel açıklamalar
        if "KeyError" in error_type:
            formatted += "💡 Açıklama: Veritabanında eksik veri olabilir. Öğretmen/Ders/Sınıf verilerini kontrol edin."
        elif "IndexError" in error_type:
            formatted += "💡 Açıklama: Geçersiz indeks. Ders saati ayarlarını kontrol edin."
        elif "ValueError" in error_type:
            formatted += "💡 Açıklama: Geçersiz veri formatı. Kısıtlama formatlarını kontrol edin."
        elif "AttributeError" in error_type:
            formatted += "💡 Açıklama: Eksik veri alanı. Veritabanı yapısını kontrol edin."
        else:
            formatted += "💡 Önerme: Veritabanı bütünlüğünü ve atama durumunu kontrol edin."
        return formatted
    def save_solution(self):
        """
        (GÜNCELLENMİŞ v3 - DEVRE DIŞI BIRAKILDI)
        Eskiden JSON dosyası oluşturup karışıklığa sebep oluyordu.
        Artık sadece kullanıcıya bilgi veriyor veya veritabanı kaydını tetikliyor.
        """
        print("ℹ️ Bilgi: JSON dosyasına kaydetme devre dışı bırakıldı (Veri çakışmasını önlemek için).")
        print("   Veriler 'run_scheduler' içinde doğrudan veritabanına (SQL) kaydedildi.")
        # Eğer manuel sürükle-bırak yaptıysanız ve kaydet butonuna bastıysanız,
        # veritabanını güncellemek için database.save_schedule çağırmalıyız.
        try:
            import database
            # Logic'teki güncel durumu al
            current_data = self._convert_solution_to_dict() # Veya self.solution_by_class
            if current_data:
                print("📦 Manuel değişiklikler veritabanına güncelleniyor...")
                database.save_schedule(current_data)
                self.show_themed_messagebox('information', "Başarılı", "Program veritabanına kaydedildi.")
            else:
                print("⚠️ Kaydedilecek veri yok.")
        except Exception as e:
            print(f"❌ Kayıt Hatası: {e}")
            self.show_themed_messagebox('critical', "Hata", f"Veritabanı güncellenemedi:\n{e}")
    def _run_schedule_validation(self):
        """
        (v2 - Çoklu Öğretmen Destekli)
        Tüm programı veritabanı gereksinimlerine karşı doğrular.
        """
        errors = []
        print("\n--- Program Doğrulaması Başlatılıyor ---")
        # 1. GEREKSİNİMLERİ (VERİTABANI) TOPLA (Değişiklik Yok)
        try:
            all_courses = {c.ders_id: c for c in database.get_all_courses()}
            all_assignments = database.get_assignments()
            required_counts = {} # {(class, course, teacher): saat}
            print(f"Veritabanından {len(all_assignments)} atama okundu.")
            for class_id, course_id, teacher_id in all_assignments:
                if teacher_id == 0: continue
                course = all_courses.get(course_id)
                if not course:
                    errors.append(f"[Veritabanı Hatası] Ataması yapılan ID:{course_id} dersi, 'dersler' tablosunda bulunamadı.")
                    continue
                key = (class_id, course_id, teacher_id)
                required_counts[key] = course.haftalik_saat
            print(f"Veritabanı gereksinimleri hesaplandı: {len(required_counts)} farklı (sınıf, ders, öğretmen) kombinasyonu.")
        except Exception as e:
            # QMessageBox.critical(self, "Doğrulama Hatası", f"Veritabanı gereksinimleri okunurken bir hata oluştu: {e}") # <<< ESKİ
            self.show_themed_messagebox('critical', "Doğrulama Hatası", "Veritabanı gereksinimleri okunurken bir hata oluştu:", informative_text=str(e)) # <<< YENİ
            return
        # 2. MEVCUT DURUMU (PROGRAM HAFIZASI) TOPLA (GÜNCELLENMİŞ)
        actual_counts = {} # {(class, course, teacher): sayi}
        print("Program hafızası (scheduler_logic) taranıyor...")
        # scheduler_logic'in sınıf programını tara
        for class_id, day_data in self.scheduler_logic.solution_by_class_temp.items():
            for day_idx, period_data in day_data.items():
                for period_idx, cell_content in period_data.items():
                    # Hücre içeriği artık bir liste olabilir
                    entries = cell_content if isinstance(cell_content, list) else [cell_content]
                    for entry in entries:
                        if entry: # None kontrolü (boş hücreler için)
                            key = (entry.class_id, entry.course_id, entry.teacher_id)
                            actual_counts[key] = actual_counts.get(key, 0) + 1
        print(f"Programdaki ders sayıları hesaplandı: {len(actual_counts)} farklı (sınıf, ders, öğretmen) kombinasyonu.")
        # 3. KARŞILAŞTIR VE RAPORLA (Değişiklik Yok)
        class_map = self.classes_temp_map
        teacher_map = self.teachers_temp_map
        all_keys = set(required_counts.keys()) | set(actual_counts.keys())
        print(f"Karşılaştırılacak toplam {len(all_keys)} anahtar bulundu.")
        if not all_keys:
            self.show_themed_messagebox('information', "Doğrulama Sonucu", "Program boş veya veritabanında atanmış ders yok. Kontrol edilecek bir veri bulunamadı.") # <<< YENİ
            return
        error_count = 0
        for class_id, course_id, teacher_id in sorted(list(all_keys)):
            req_hours = required_counts.get((class_id, course_id, teacher_id), 0)
            act_hours = actual_counts.get((class_id, course_id, teacher_id), 0)
            c_name = str(class_map.get(class_id, f"SınıfID:{class_id}"))
            t_obj = teacher_map.get(teacher_id)
            t_name = t_obj.ad_soyad if t_obj else f"ÖğrtID:{teacher_id}"
            d_obj = all_courses.get(course_id)
            d_name = d_obj.kisaltma if d_obj else f"DersID:{course_id}"
            ders_str = f"<b>[{c_name} | {d_name} | {t_name}]</b>"
            if req_hours > 0 and act_hours == 0:
                errors.append(f"<b>[EKSİK DERS]</b> {ders_str}<br>&nbsp;&nbsp;Programda hiç yer almıyor (Gereken: {req_hours} saat).")
                error_count += 1
            elif req_hours == 0 and act_hours > 0:
                errors.append(f"<b>[FAZLA DERS]</b> {ders_str}<br>&nbsp;&nbsp;Programda yer alıyor ancak veritabanında ataması yok (Bulunan: {act_hours} saat).")
                error_count += 1
            elif req_hours != act_hours:
                errors.append(f"<b>[SAAT UYUŞMAZLIĞI]</b> {ders_str}<br>&nbsp;&nbsp;Gereken: {req_hours} saat, Programdaki: {act_hours} saat.")
                error_count += 1
        # 4. Raporu Göster (Değişiklik Yok)
        print(f"Doğrulama tamamlandı. {error_count} hata bulundu.")
        if not errors:
            report_text = f"✓ <b>Tebrikler!</b> Programınızda herhangi bir çakışma, eksik veya fazla ders bulunamadı.<br><br>Tüm atamalar (toplam {len(all_keys)} adet) veritabanı gereksinimleriyle eşleşiyor."
            dialog = ValidationReportDialog(report_text, self)
            dialog.setWindowTitle("Doğrulama Başarılı") # Başlığı değiştirelim
            dialog.exec() # <<< YENİ
        else:
            report_text = f"Program doğrulamasında aşağıdaki <b>{len(errors)} adet sorun</b> bulundu:<br><br><hr>" + "<br><br>".join(errors)
            dialog = ValidationReportDialog(report_text, self)
            dialog.exec()
        print("--- Program Doğrulaması Tamamlandı ---")    
    def find_lesson_at_slot(self, day, period):
            """ Belirtilen gün ve saatte herhangi bir sınıfta ders olup olmadığını bulur. """
            if self.solution_by_class:
                for class_id, grid in self.solution_by_class.items():
                    # O gün ve saatteki ders verisini al
                    if grid and len(grid) > period and len(grid[period]) > day and grid[period][day] is not None:
                        lesson_data = grid[period][day]
                        # Bir ders bulundu, dersin kendi bilgilerini ve ait olduğu sınıfı döndür
                        course_id, teacher_id = lesson_data
                        return (class_id, course_id, teacher_id)
            return None # O saatte hiçbir ders bulunamadı
    def handle_placement_click(self, row, column):
        """Eğer panoda bir ders varsa, tıklanan hücreye yerleştirme işlemini başlatır."""
        if self.clipboard_lesson is None or column == 0:
            return
        print(f"Panodaki ders ({self.clipboard_lesson}) {row}, {column} hücresine yerleştirilmeye çalışılıyor.")
        # YENİ KOORDİNAT SİSTEMİ
        dest_day = row
        dest_period = column - 1
        teacher_id = self.schedule_teacher_selector.currentData()
        teacher_grid = self.solution_by_teacher.get(teacher_id)
        p_class_id, p_course_id = self.clipboard_lesson
        destination_lesson = teacher_grid[dest_period][dest_day]
        # 1. Tıklanan hücreyi panodaki dersle güncelle
        self.solution_by_teacher[teacher_id][dest_period][dest_day] = (p_class_id, p_course_id)
        p_class_schedule = self.solution_by_class.get(p_class_id)
        if p_class_schedule:
            p_class_schedule[dest_period][dest_day] = (p_course_id, teacher_id)
        # 2. Tıklanan hücrede başka bir ders varsa, onu yeni pano dersi yap
        if destination_lesson:
            print("Hücre doluydu, içindeki ders panoya alındı (zincir devam ediyor).")
            dest_class_id, dest_course_id = destination_lesson
            dest_class_schedule = self.solution_by_class.get(dest_class_id)
            if dest_class_schedule:
                dest_class_schedule[dest_period][dest_day] = None
            self.clipboard_lesson = destination_lesson
        else:
            print("Hücre boştu, yerleştirme tamamlandı.")
            self.clipboard_lesson = None
            self.p_m_yardimcisi = None
            self.p_mudur = None
            QApplication.restoreOverrideCursor()
        self.save_solution()
        self.display_schedule_for_teacher()
        # display_schedule_for_class artık yok, refresh_schedule_table kullanılıyor
        self.refresh_schedule_table(self.schedule_class_selector.currentData())
    def enter_placement_mode(self, lesson_to_place):
        """Panoya bir ders koyar ve 'yerleştirme modu'nu başlatır."""
        self.clipboard_lesson = lesson_to_place
        QApplication.setOverrideCursor(Qt.CursorShape.DragMoveCursor)  # Fare imlecini taşıma ikonuna çevir
        self.show_themed_messagebox('information', "Yerleştirme Modu",
                                f"Bir ders panoya alındı.\n"
                                f"Şimdi bu dersi yerleştirmek için programdaki bir hücreye tıklayın.\n\n"
                                f"İşlemi iptal etmek için 'Esc' tuşuna basın.")
    def cancel_placement(self):
        """Yerleştirme modunu iptal eder."""
        if self.clipboard_lesson:
            print("Yerleştirme modu iptal edildi.")
            self.clipboard_lesson = None
            QApplication.restoreOverrideCursor()
            self.show_themed_messagebox('warning', "İptal Edildi",
                                "Yerleştirme modu iptal edildi.\n"
                                "Panodaki dersin programda bir yeri olmayabilir, lütfen kontrol edin!")
            self.display_schedule_for_teacher() # Tabloyu yenile
    def keyPressEvent(self, event):
        """'Esc' tuşuna basıldığında yerleştirme modunu iptal eder."""
        if event.key() == Qt.Key.Key_Escape and self.clipboard_lesson is not None:
            self.cancel_placement()
        else:
            # Diğer klavye olaylarının normal çalışması için
            super().keyPressEvent(event)
    def save_class_schedule_settings(self):
        class_id = self.schedule_class_selector.currentData()
        if class_id is None or class_id == -1:
            self.show_themed_messagebox('warning', "Uyarı", "Kaydetmek için lütfen bir sınıf seçin.")
            return
        # 1. Kapalı saatleri (gri hücreler) topla ve kaydet
        kapali_saatler_parts = []
        for day_idx in range(self.class_schedule_table.columnCount()):
            # Sadece arka planı kapalı rengi olan hücrelerin satır indekslerini topla
            slots = [str(p_idx) for p_idx in range(self.class_schedule_table.rowCount())
                     if self.class_schedule_table.item(p_idx, day_idx) and
                        self.class_schedule_table.item(p_idx, day_idx).background().color() == self.class_constraint_color]
            if slots:
                kapali_saatler_parts.append(f"{day_idx}:{','.join(slots)}")
        kapali_saatler_str = ";".join(kapali_saatler_parts)
        database.save_class_constraints(class_id, kapali_saatler_str)
        # 2. Kilitli dersleri (mavi hücreler) topla ve kaydet
        locked_lessons = []
        for r in range(self.class_schedule_table.rowCount()):
            for c in range(self.class_schedule_table.columnCount()):
                item = self.class_schedule_table.item(r, c)
                if item and item.background().color() == self.locked_lesson_color:
                    ders_id = item.data(Qt.ItemDataRole.UserRole)
                    if ders_id:
                        locked_lessons.append((ders_id, c, r)) # (ders_id, gun_idx, saat_idx)
        database.save_locked_lessons_for_class(class_id, locked_lessons)
        self.show_themed_messagebox('information', "Başarılı", "Sınıf ayarları (kapalı saatler ve kilitli dersler) kaydedildi.")
        # Görünümü yenileyerek verilerin doğru yüklendiğinden emin ol
        self.display_schedule_for_class()
    def randomly_assign_teachers(self):
        reply = self.show_themed_messagebox(
            'question',
            'Onay', 
            "Bu işlem, öğretmen atanmamış TÜM derslere rastgele öğretmenler atayacaktır.\n\n"
            "Eğer dersin branşında öğretmen bulunamazsa, FARKLI BİR BRANŞTAN rastgele bir öğretmen atanacaktır.\n\n"
            "Mevcut atamalar etkilenmez. Devam edilsin mi?",
            buttons=QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No, 
            default_button=QMessageBox.StandardButton.No
        )
        if reply == QMessageBox.StandardButton.No:
            return
        try:
            # --- PERFORMANS İYİLEŞTİRMESİ: Verileri en başta tek seferde çek ---
            all_classes = database.get_all_classes()
            all_teachers = database.get_all_teachers()
            all_courses_dict = {c.ders_id: c for c in database.get_all_courses()}
            all_assignments_raw = database.get_assignments()
            if not all_teachers:
                self.show_themed_messagebox('warning', "Hata", "Veritabanında hiç öğretmen kaydı bulunamadı. Atama yapılamaz.") # <<< YENİ
                return
            # --- Verileri hafızada işleerek hızlı erişim sağla ---
            teachers_by_branch = {}
            for teacher in all_teachers:
                if teacher.brans not in teachers_by_branch:
                    teachers_by_branch[teacher.brans] = []
                teachers_by_branch[teacher.brans].append(teacher)
            # Halihazırda öğretmeni olan (dolu) dersleri bir sete kaydet: (sinif_id, ders_id)
            filled_slots = {(cid, did) for cid, did, oid in all_assignments_raw if oid != 0}
            # Her sınıfa hangi derslerin atandığını bir sözlüğe kaydet
            courses_by_class = {}
            for cid, did, _ in all_assignments_raw:
                if cid not in courses_by_class:
                    courses_by_class[cid] = set()
                courses_by_class[cid].add(did)
            # Raporlama için değişkenler
            total_assigned_count = 0
            mismatched_assignments_report = {} 
            # --- ANA DÖNGÜ: Artık veritabanı sorgusu yok ---
            for sinif in all_classes:
                class_id = sinif.sinif_id
                assigned_course_ids = courses_by_class.get(class_id, set())
                for course_id in assigned_course_ids:
                    # Kontrolü veritabanı yerine hafızadaki set üzerinden yap
                    if (class_id, course_id) in filled_slots:
                        continue
                    course = all_courses_dict.get(course_id)
                    if not course:
                        continue
                    suitable_teachers = teachers_by_branch.get(course.brans)
                    assigned_teacher = None
                    is_mismatched = False
                    if suitable_teachers:
                        assigned_teacher = random.choice(suitable_teachers)
                    else:
                        assigned_teacher = random.choice(all_teachers)
                        is_mismatched = True
                    database.update_teacher_assignments(class_id, course.ders_id, [assigned_teacher.ogretmen_id])
                    total_assigned_count += 1
                    if is_mismatched:
                        class_name = str(sinif)
                        if class_name not in mismatched_assignments_report:
                            mismatched_assignments_report[class_name] = []
                        mismatched_assignments_report[class_name].append(f"'{course.ders_adi}' dersine -> {assigned_teacher.ad_soyad} ({assigned_teacher.brans}) atandı.")
            # --- Raporlama ---
            message = f"İşlem tamamlandı.\nToplam {total_assigned_count} derse rastgele öğretmen atandı."
            if mismatched_assignments_report:
                message += "\n\nUygun branş bulunamadığı için aşağıdaki derslere FARKLI BRANŞLARDAN öğretmenler atanmıştır:"
                for class_name, assignments in sorted(mismatched_assignments_report.items(), key=lambda item: locale.strxfrm(item[0])):
                    message += f"\n\nSınıf: {class_name}"
                    for text in assignments:
                        message += f"\n- {text}"
            dialog = ValidationReportDialog(message.replace("\n", "<br>"), self)
            dialog.setWindowTitle("Toplu Atama Sonucu") # <<< YENİ
            dialog.exec() # <<< YENİ
            self.update_teacher_assignment_table()
        except Exception as e:
            self.show_themed_messagebox('critical', "Hata", "Rastgele atama sırasında bir hata oluştu:", informative_text=str(e)) # <<< YENİ
    def update_class_schedule_legend(self, class_id):
        self.class_schedule_legend.clear()
        assignments = [a for a in database.get_assignments() if a[0] == class_id and a[2] != 0]
        if not assignments: return
        all_courses = {c.ders_id: c for c in database.get_all_courses()}
        all_teachers = {t.ogretmen_id: t for t in database.get_all_teachers()}
        legend_items = []
        for c_id, course_id, teacher_id in assignments:
            course = all_courses.get(course_id)
            teacher = all_teachers.get(teacher_id)
            if course and teacher:
                text = f"{course.kisaltma} ({course.ders_adi}) - {teacher.ad_soyad}"
                legend_items.append(text)
        legend_items.sort()
        self.class_schedule_legend.addItems(legend_items)
    # --- YENİ YARDIMCI FONKSİYON: Lejant Verisini Toplar ---
    def get_legend_data_for_class(self, class_id):
        """
        (DÜZELTİLMİŞ v2)
        Lejant verisini toplar, derslik tipini [LAB] olarak ekler ve
        KeyError hatasını (ders_id vs ders_adi) düzeltir.
        """
        if class_id is None or class_id == -1: return []
        legend_data_map = {}
        # Düzeltme: Veritabanından değil, hafızadaki (temp) haritadan oku
        assigned_courses = database.get_courses_for_class(class_id) # Bu hala DB'den okuyabilir, sorun değil
        all_teachers_lookup = {t.ogretmen_id: t for t in self.teachers_temp}
        for course in assigned_courses:
            teacher_ids = database.get_teachers_for_class_course(class_id, course.ders_id)
            if not teacher_ids: continue
            # --- DÜZELTME BURADA BAŞLIYOR ---
            if course.ders_id not in legend_data_map:
                # 1. Normal ders bilgisini al
                ders_bilgi_str = f"{course.ders_adi} ({course.kisaltma})"
                # 2. models.py'den gelen yeni alanı kontrol et
                gereken_tip = course.gereken_derslik_tipi.strip()
                if gereken_tip and gereken_tip.upper() != "NORMAL":
                    # 3. Gerekliyse, parantez içinde tipi ekle
                    ders_bilgi_str += f" [{gereken_tip.upper()}]" # Örn: [LABORATUVAR]
                # HATA BURADAYDI: Anahtar 'course.ders_adi' değil, 'course.ders_id' olmalı
                legend_data_map[course.ders_id] = { # <<< DÜZELTİLDİ
                    "ders_bilgi": ders_bilgi_str, 
                    "hds": course.haftalik_saat,
                    "ogretmenler": set()
                }
            # Bu blok artık doğru anahtarı (course.ders_id) bulacak
            for teacher_id in teacher_ids:
                teacher = all_teachers_lookup.get(teacher_id)
                if teacher:
                    legend_data_map[course.ders_id]["ogretmenler"].add(teacher.ad_soyad)
            # --- DÜZELTME SONU ---
        # Son veriyi işle ve sırala (Bu kısım aynı)
        final_data = []
        for data in legend_data_map.values():
            data["ogretmenler"] = ", ".join(sorted(list(data["ogretmenler"]), key=locale.strxfrm))
            final_data.append(data)
        return sorted(final_data, key=lambda x: locale.strxfrm(x['ders_bilgi']))
    # --- YENİ FONKSİYON 1: Sadece Sayfa Bilgilerini Günceller ---
    def update_schedule_page_info(self, class_id):
        """Program sayfasındaki statik etiketleri (Sınıf Adı, Tarih, Rehber Öğretmen vb.) günceller."""
        class_name = "Sınıf Seçiniz..."
        guidance_teacher_name = "[Belirtilmemiş]" # Varsayılan değer
        if class_id and class_id != -1:
            try:
                # Sınıf adını hafızadaki geçici listeden al
                sinif_obj = next(c for c in self.classes_temp if c.sinif_id == class_id)
                class_name = str(sinif_obj)
                # --- İSTENEN DEĞİŞİKLİK BURADA ---
                # Veritabanından bu sınıfın "Rehberlik" dersine atanan öğretmeni sorgula
                teacher_name_from_db = database.get_guidance_teacher_for_class(class_id)
                # Eğer bir öğretmen bulunduysa, varsayılan metni onun adıyla değiştir
                if teacher_name_from_db:
                    guidance_teacher_name = teacher_name_from_db
            except StopIteration:
                pass 
        self.schedule_class_name_label.setText(f"Sınıfın Adı : {class_name}")
        self.schedule_class_teacher_label.setText(f"Sınıf Rehber Öğretmeni : {guidance_teacher_name}")
        current_date = date.today().strftime("%d/%m/%Y")
        self.schedule_date_label.setText(f"Tarih : {current_date}")    
        def _on_schedule_class_changed(self):
            """Sınıf seçimi combobox'ı değiştiğinde tetiklenir."""
            class_id = self.schedule_class_selector.currentData()
            self.update_schedule_page_info(class_id)
            self.refresh_schedule_table(class_id, 'class') # 'class' parametresini eklemek iyi bir alışkanlıktır
            self.refresh_legend_table(class_id)
    def _on_schedule_class_changed(self):
        """Sınıf seçimi combobox'ı değiştiğinde tetiklenir."""
        class_id = self.schedule_class_selector.currentData()
        self.update_schedule_page_info(class_id)
        self.refresh_schedule_table(class_id, 'class')
        self.refresh_legend_table(class_id)
    def update_teacher_schedule_page_info(self, teacher_id):
        """Öğretmen programı sayfasındaki statik etiketleri günceller."""
        teacher_name = "[Seçilmedi]"
        guidance_class = "[Yok]"
        duty_info = ": [Belirlenecek]" # Nöbet için yer tutucu
        if teacher_id and teacher_id != -1:
            try:
                # Hafızadaki _temp listesinden öğretmeni bul
                teacher_obj = next(t for t in self.teachers_temp if t.ogretmen_id == teacher_id)
                teacher_name = teacher_obj.ad_soyad
                # Veritabanından rehberlik sınıfını sorgula
                guidance_class = database.get_guidance_class_for_teacher(teacher_id) or "[Yok]"
                # İleride nöbet bilgisi de buradan sorgulanacak
                # duty_info = get_duty_info_for_teacher(teacher_id) or ": [Belirlenecek]"
            except StopIteration:
                teacher_name = "[Hata: Bulunamadı]"
        # Etiketleri güncelle
        if hasattr(self, 'schedule_teacher_name_label'):
            # Hizalama için boşlukları koru
            self.schedule_teacher_name_label.setText(f"Adı Soyadı           : {teacher_name}")
        if hasattr(self, 'schedule_teacher_guidance_label'):
            self.schedule_teacher_guidance_label.setText(f"Sınıf Rehber Öğrt. : {guidance_class}")
        if hasattr(self, 'teacher_schedule_duty_label'):
            # Hizalama için boşlukları koru
            self.teacher_schedule_duty_label.setText(f"Nöbet Günü           {duty_info}")
        # Tarih etiketi aynı
        current_date = date.today().strftime("%d/%m/%Y")
        if hasattr(self, 'teacher_schedule_date_label'):
            self.teacher_schedule_date_label.setText(f"Tarih : {current_date}")
    def refresh_schedule_table(self, target_id, target_type='class'):
        """
        (GÜNCELLENDİ v8 - Sayaç Düzeltmesi) 
        Toplam ders sayısı artık ekrandaki kutulardan değil, 
        doğrudan veritabanı atamalarından hesaplanır.
        """
        table = self.class_schedule_table if target_type == 'class' else self.teacher_schedule_table
        self.setup_schedule_table(table)
        if target_id is None or target_id == -1:
            header_height = table.horizontalHeader().height()
            table.setFixedHeight(header_height + 4)
            if target_type == 'class':
                self.total_lessons_label.setText("TOPLAM DERS SAYISI : 0")
            return
        # =====================================================
        # 1. KISITLAMALARI TOPLA (Aynı)
        # =====================================================
        teacher_constraints = {}
        class_constraints = {}
        if target_type == 'teacher':
            try:
                teacher = next((t for t in self.teachers_temp if t.ogretmen_id == target_id), None)
                if teacher:
                    if teacher.musait_degil:
                        for part in teacher.musait_degil.split(';'):
                            if ':' not in part: continue
                            day_str, slots_str = part.split(':')
                            for slot in slots_str.split(','):
                                if slot.strip():
                                    teacher_constraints[(int(day_str), int(slot.strip()))] = {
                                        "type": "musait_degil", "text": "", "color": self.unavailability_color
                                    }
                    if teacher.koordinatorluk_saatleri:
                        for part in teacher.koordinatorluk_saatleri.split(';'):
                            if ':' not in part: continue
                            day_str, slots_str = part.split(':')
                            for slot in slots_str.split(','):
                                if slot.strip():
                                    key = (int(day_str), int(slot.strip()))
                                    if key not in teacher_constraints:  
                                        teacher_constraints[key] = {
                                            "type": "koordinatorluk", "text": "Koor", "color": self.koordinatorluk_color
                                        }
            except: pass
        elif target_type == 'class':
            try:
                sinif = next((c for c in self.classes_temp if c.sinif_id == target_id), None)
                if sinif:
                    if sinif.kapali_saatler:
                        for part in sinif.kapali_saatler.split(';'):
                            if ':' not in part: continue
                            day_str, slots_str = part.split(':')
                            for slot in slots_str.split(','):
                                if slot.strip():
                                    class_constraints[(int(day_str), int(slot.strip()))] = {
                                        "type": "kapali", "text": "Kapalı", "color": self.class_constraint_color
                                    }
                    if sinif.staj_gunleri:
                        for part in sinif.staj_gunleri.split(';'):
                            if ':' not in part: continue
                            day_str, slots_str = part.split(':')
                            for slot in slots_str.split(','):
                                if slot.strip():
                                    key = (int(day_str), int(slot.strip()))
                                    if key not in class_constraints:
                                        class_constraints[key] = {
                                            "type": "staj", "text": "STAJ", "color": self.staj_gunu_color
                                        }
                locked = database.get_locked_lessons_for_class(target_id)
                for ders_id, gun, saat in locked:
                    course_obj = self.courses_temp_map.get(ders_id)
                    abbr = course_obj.kisaltma if course_obj else "Kilit"
                    class_constraints[(gun, saat)] = {
                        "type": "locked", "text": abbr, "color": self.locked_lesson_color
                    }
            except: pass
        # =====================================================
        # 2. TABLOYU DOLDUR
        # =====================================================
        solution_data = (self.scheduler_logic.solution_by_class_temp if target_type == 'class' else self.scheduler_logic.solution_by_teacher_temp)
        target_grid = solution_data.get(target_id, {})
        # Hücrelerin içindeki boşlukları sıfırla (CSS)
        # Bu, metnin hücreye tam sığmasını sağlar
        # table.setStyleSheet("QTableWidget::item { padding: 0px; margin: 0px; }") # Tüm tabloya uygula (init'te olsa daha iyi)
        for day_idx in self.scheduler_logic.DAYS:
            for period_idx in self.scheduler_logic.TIME_SLOTS:
                col_idx = period_idx + 1
                item = table.item(day_idx, col_idx)
                if not item:
                    item = QTableWidgetItem("")
                    table.setItem(day_idx, col_idx, item)
                bg_color = QColor("white")
                cell_text = ""
                constraint_info = None
                if target_type == 'teacher':
                    constraint_info = teacher_constraints.get((day_idx, period_idx))
                elif target_type == 'class':
                    constraint_info = class_constraints.get((day_idx, period_idx))
                if constraint_info:
                    bg_color = constraint_info["color"]
                    cell_text = constraint_info["text"]
                item.setBackground(bg_color)
                cell_content = target_grid.get(day_idx, {}).get(period_idx)
                if cell_content:
                    if not constraint_info or (constraint_info and constraint_info.get("type") != "locked"):
                         item.setBackground(QColor("white"))
                    elif constraint_info and constraint_info.get("type") == "locked":
                         item.setBackground(self.locked_lesson_color)
                    font = table.font()
                    font.setPointSize(8)
                    item.setFont(font)
                    if target_type == 'class':
                        entries = cell_content if isinstance(cell_content, list) else [cell_content]
                        first_entry_for_drag = None                      
                        # Benzersiz Ders Adlarını ve Öğretmenleri Topla
                        course_names = set()
                        teacher_names = []
                        for entry in entries:
                            if not first_entry_for_drag: first_entry_for_drag = entry
                            course_names.add(entry.course_abbr)
                            t_last = entry.teacher_name.split(' ')[-1] if entry.teacher_name else '???'
                            teacher_names.append(t_last)
                        # Ders Adı (Üstte, tek satır)
                        # Öğretmenler (Altta, alt alta)
                        course_str = "/".join(sorted(list(course_names)))
                        teachers_str = "\n".join(teacher_names)
                        display_text = f"{course_str}\n{teachers_str}"
                        if len(teacher_names) > 1:
                            font.setPointSize(7)
                            item.setFont(font)
                        item.setText(display_text)
                        item.setData(Qt.ItemDataRole.UserRole, first_entry_for_drag)
                    else:
                        entry = cell_content
                        item.setText(f"{entry.class_name}\n{entry.course_abbr}")
                        item.setData(Qt.ItemDataRole.UserRole, entry)
                else:
                    item.setText(cell_text)
                    item.setData(Qt.ItemDataRole.UserRole, None)
                item.setTextAlignment(Qt.AlignmentFlag.AlignCenter | Qt.AlignmentFlag.AlignVCenter)
        # =====================================================
        # 3. EKSİK DERS ANALİZİ VE TOPLAM SAYI (GÜNCELLENDİ)
        # =====================================================
        if target_type == 'class':
            try:
                # A) OLMASI GEREKEN (Veritabanı)
                assigned_courses = database.get_courses_for_class(target_id)
                total_required = sum(c.haftalik_saat for c in assigned_courses)
                # B) YERLEŞEN (Tablo/Izgara)
                total_placed = 0
                placed_counts_by_course = {} # {ders_adi: saat}
                if target_grid:
                    for d in self.scheduler_logic.DAYS:
                        for p in self.scheduler_logic.TIME_SLOTS:
                            cell = target_grid.get(d, {}).get(p)
                            if cell:
                                # Cell bir liste olabilir veya tek obje
                                entries = cell if isinstance(cell, list) else [cell]
                                for entry in entries:
                                    total_placed += 1
                                    # HATA DÜZELTMESİ: course_name yoksa veritabanı haritasından adını bul
                                    if hasattr(entry, 'course_name'):
                                        c_name = entry.course_name
                                    else:
                                        # Entry içinde isim yoksa, ID'den bul
                                        c_obj = self.courses_temp_map.get(entry.course_id)
                                        c_name = c_obj.ders_adi if c_obj else "Bilinmiyor"
                                    placed_counts_by_course[c_name] = placed_counts_by_course.get(c_name, 0) + 1
                # C) FARK ANALİZİ (Eksik Dersleri Bul)
                missing_info = []
                for course in assigned_courses:
                    required = course.haftalik_saat
                    placed = placed_counts_by_course.get(course.ders_adi, 0)
                    if placed < required:
                        diff = required - placed
                        missing_info.append(f"{course.kisaltma}: -{diff}")
                # D) ETİKETİ GÜNCELLE
                if total_placed == total_required:
                    # Her şey tamamsa yeşil yap
                    self.total_lessons_label.setStyleSheet("color: green; font-weight: bold;")
                    self.total_lessons_label.setText(f"TOPLAM DERS SAYISI : {total_required} (Tamamlandı)")
                else:
                    # Eksik varsa kırmızı yap ve detay ver
                    missing_str = ", ".join(missing_info)
                    self.total_lessons_label.setStyleSheet("color: red; font-weight: bold;")
                    self.total_lessons_label.setText(f"HEDEF: {total_required} | YERLEŞEN: {total_placed} | EKSİK: {total_required - total_placed} ({missing_str})")
            except Exception as e:
                print(f"Toplam ders analizi hatası: {e}")
                self.total_lessons_label.setText("TOPLAM DERS SAYISI : -")
        if target_type == 'teacher' and hasattr(self, 'teacher_total_lessons_label'):
            # Öğretmen sayacı (Basit tutuyoruz)
            total = sum(len(d) for d in target_grid.values()) if target_grid else 0
            self.teacher_total_lessons_label.setText(f"TOPLAM DERS SAYISI : {total}")
        if table.rowCount() > 0:
            fixed_row_height = 60 
            for i in range(table.rowCount()):
                table.setRowHeight(i, fixed_row_height)
            header_height = table.horizontalHeader().height()
            total_rows_height = table.rowCount() * fixed_row_height
            table.setFixedHeight(header_height + total_rows_height + 4)
    def go_to_tab(self, index):
        # Ana uygulama sayfasına geçiş yap
        self.stack.setCurrentWidget(self.app_scroll_area)
        if index == 3: # Nöbet Programı sekmesinin indeksi
            self._sync_teachers_to_duty_manager()
        # Butona göre istenen ana sekmeyi aç
        self.content_stack.setCurrentIndex(index)
    def _open_move_lesson_dialog(self, table, row, col):
        """(YENİ VERSİYON) Sağ tık menüsünden çağrılır ve ders taşıma penceresini açar."""
        period, day = col - 1, row
        # 1. Taşınacak dersi al
        lesson_info = self._get_lesson_info_at(table, day, period)
        if not lesson_info or 'entry_object' not in lesson_info: 
            return
        source_entry = lesson_info['entry_object']
        # 2. Diyalog penceresini aç
        dialog = MoveLessonDialog(lesson_info, self.period_times_list, self) # <<< YENİ ARGÜMAN EKLENDİ
        if dialog.exec():
            new_day, new_period = dialog.get_selected_slot()
            # 3. Eğer kullanıcı farklı bir yer seçtiyse, yeni beyni çalıştır
            if new_day != day or new_period != period:
                success, message, chain_log = self.scheduler_logic.move_entry_with_displacement(
                    source_entry,
                    new_day,
                    new_period
                )
                # 4. Sonucu göster ve arayüzü yenile
                log_text = "\n".join(chain_log)
                if success:
                    self.show_themed_messagebox('information', "Taşıma Başarılı", message, informative_text=f"İşlem detayları:\n{log_text}") # <<< YENİ
                else:
                    self.show_themed_messagebox('warning', "Taşıma Başarısız", message, informative_text=f"İşlem detayları:\n{log_text}") # <<< YENİ
                self.refresh_schedule_table(self.schedule_teacher_selector.currentData(), 'teacher')
                self.refresh_schedule_table(self.schedule_class_selector.currentData(), 'class')
    def _get_lesson_info_at(self, table, day, period):
        """
        Belirtilen hücredeki ScheduleEntry nesnesini alır ve
        eski fonksiyonlarla uyumluluk için bir sözlüğe dönüştürür.
        """
        item = table.item(day, period + 1)
        if not item:
            return None
        # Hücrenin verisinden ScheduleEntry nesnesini al
        entry = item.data(Qt.ItemDataRole.UserRole)
        if not isinstance(entry, ScheduleEntry):
            return None
        # Eski kodların (örn: sağ tık menüsü) bozulmaması için
        # ScheduleEntry nesnesini bir sözlüğe dönüştürerek döndür
        return {
            'entry_object': entry, # <-- YENİ: Asıl nesneye direkt erişim
            'class_id': entry.class_id, 
            'course_id': entry.course_id, 
            'teacher_id': entry.teacher_id,
            'day': entry.day_idx, 
            'period': entry.period_idx,
            'class_name': entry.class_name,
            'course_name': self.courses_temp_map.get(entry.course_id).ders_adi, # Haritadan al
            'course_abbr': entry.course_abbr,
            'teacher_name': entry.teacher_name
        }
    def _backup_data(self):
        """KULLANICININ verilerini (veritabanı ve TÜM JSON dosyaları) bir zip dosyasına yedekler."""
        try:
            # Yedeklenecek dosyaların yollarını al (Artık self.xxx_path'ten)
            files_to_backup = []
            # 1. Kullanıcıya Özel Dosyalar
            if self.db_path and os.path.exists(self.db_path):
                files_to_backup.append(self.db_path)
            else:
                self.show_themed_messagebox('critical', "Yedekleme Hatası", "Ana veritabanı dosyası bulunamadı. Yedekleme yapılamaz.")
                return
            if self.settings_path and os.path.exists(self.settings_path): 
                files_to_backup.append(self.settings_path)
            if self.solution_path and os.path.exists(self.solution_path): 
                files_to_backup.append(self.solution_path)
            if self.duty_settings_path and os.path.exists(self.duty_settings_path): 
                files_to_backup.append(self.duty_settings_path)
            if self.duty_assign_path and os.path.exists(self.duty_assign_path): 
                files_to_backup.append(self.duty_assign_path)
            # 2. Ortak Kullanıcı Dosyası
            users_path = resource_path('kullanici_giris.json')
            if os.path.exists(users_path): 
                files_to_backup.append(users_path)
            if len(files_to_backup) <= 1: 
                self.show_themed_messagebox('warning', "Yedekleme Uyarısı", "Veritabanı dışında yedeklenecek ek veri dosyası bulunamadı.")
            # Zaman damgası ve kaydetme yeri sorma kısmı aynı
            timestamp = datetime.now().strftime("%Y%m%d-%H%M")
            # Yedek adını kullanıcı adıyla etiketle
            default_filename = resource_path(f"yedek_{self.current_username}_{timestamp}.zip")
            save_path, _ = QFileDialog.getSaveFileName(
                self,
                "Yedek Dosyasını Kaydet",
                default_filename,
                "Zip Dosyaları (*.zip)"
            )
            # Zip dosyası oluşturma kısmı aynı
            if save_path:
                with zipfile.ZipFile(save_path, 'w', zipfile.ZIP_DEFLATED) as zf:
                    print(f"--- Yedeklenecek Dosyalar ({len(files_to_backup)} adet): ---")
                    for file in files_to_backup:
                        base_name = os.path.basename(file)
                        zf.write(file, base_name)
                        print(f"  + {base_name} eklendi.")
                    print("---------------------------------------")
                self.show_themed_messagebox('information', "Başarılı", "Yedekleme başarıyla tamamlandı.", informative_text=f"Dosya: {save_path}")
        except Exception as e:
            self.show_themed_messagebox('critical', "Yedekleme Hatası", "Yedekleme sırasında beklenmedik bir hata oluştu:", informative_text=str(e))
            import traceback
            traceback.print_exc()
    def _handle_intelligent_drop(self, source_day, source_period_col, target_day, target_period_col):
        """
        Sürükle-bırak işlemini yakalar ve scheduler_logic'e devreder. (GÜNCELLENMİŞ)
        """
        source_period = source_period_col - 1
        target_period = target_period_col - 1
        # 1. Taşınan dersin bilgilerini al
        lesson_info = self._get_lesson_info_at(self.teacher_schedule_table, source_day, source_period)
        if not lesson_info or 'entry_object' not in lesson_info:
            print("Sürüklenen kaynak ders bulunamadı.")
            return
        source_entry = lesson_info['entry_object']
        # 2. Scheduler Logic'i Çalıştır
        success, message, chain_log = self.scheduler_logic.move_entry_with_displacement(
            source_entry,
            target_day,      # target_day_idx
            target_period    # target_period_idx
        )
        # 3. Sonucu Kullanıcıya Göster (YENİ STİLİZE EDİLMİŞ BLOK)
        log_text = "\n".join(chain_log) if chain_log else ""
        if success:
            # "Geri Al" seçeneği sunmak için Ok | Cancel butonlarını kullan
            ret = self.show_themed_messagebox(
                'information',
                "Taşıma Başarılı",
                message,
                informative_text=f"İşlem detayları:\n{log_text}",
                buttons=QMessageBox.StandardButton.Ok | QMessageBox.StandardButton.Cancel, # Ok="Tamam", Cancel="Geri Al"
                default_button=QMessageBox.StandardButton.Ok
            )
            # "Geri Al" (Cancel) butonuna basıldıysa
            if ret == QMessageBox.StandardButton.Cancel:
                print("Kullanıcı 'Geri Al' seçti. İşlem geri alınıyor...")
                self.scheduler_logic._rollback_state() # <<< YENİ: Mantığı geri al
                # Arayüzü eski haline döndürmek için yenile
                self.refresh_schedule_table(self.schedule_teacher_selector.currentData(), 'teacher')
                self.refresh_schedule_table(self.schedule_class_selector.currentData(), 'class')
                return # Taşıma işlemini tamamla
        else:
            # Başarısız olduysa sadece 'Tamam' butonu göster
            self.show_themed_messagebox(
                'warning',
                "Taşıma Başarısız",
                message,
                informative_text=f"İşlem detayları:\n{log_text}"
            )
        # 4. Arayüzü Yenile (Eğer "Geri Al" denmediyse)
        # Değişikliği veritabanına kaydet
        if success:
            try:
                database.save_schedule(self._convert_solution_to_dict())
            except Exception as e:
                print(f"Program kaydedilirken hata: {e}")
        self.refresh_schedule_table(self.schedule_teacher_selector.currentData(), 'teacher')
        self.refresh_schedule_table(self.schedule_class_selector.currentData(), 'class')
    def _convert_solution_to_dict(self) -> dict:
        """
        scheduler_logic'teki veriyi veritabanına kaydedilebilir formata (Grid/Liste) çevirir.
        DÜZELTME: Veritabanı 'save_schedule' fonksiyonu Liste beklediği için Sözlük yerine Liste döndürülecek.
        """
        # Beklenen Format: {class_id: [ [Period 0 Days...], [Period 1 Days...] ] }
        result_grid_by_class = {}
        num_days = self.scheduler_logic.DAYS[-1] + 1 if self.scheduler_logic.DAYS else 5
        num_periods = self.scheduler_logic.TIME_SLOTS[-1] + 1 if self.scheduler_logic.TIME_SLOTS else 10
        for class_id, day_data in self.scheduler_logic.solution_by_class_temp.items():
            # Boş bir ızgara (grid) oluştur: [Periods][Days]
            grid = [[None for _ in range(num_days)] for _ in range(num_periods)]
            for day_idx, period_data in day_data.items():
                for period_idx, cell_content in period_data.items():
                    # Hücre içeriği bir liste (ScheduleEntry listesi)
                    entries = cell_content if isinstance(cell_content, list) else [cell_content]
                    if entries: # Liste doluysa
                        # İlk dersin bilgisini al (Genelde hepsi aynı ders olur)
                        first_entry = entries[0]
                        current_course_id = first_entry.course_id
                        # O saatteki tüm öğretmenlerin ID'lerini topla
                        teachers_in_slot = [e.teacher_id for e in entries]
                        # Veritabanı formatına uygun tuple: (ders_id, [ogretmen_idleri])
                        if teachers_in_slot:
                            grid[period_idx][day_idx] = (current_course_id, sorted(teachers_in_slot))
            result_grid_by_class[class_id] = grid
        return result_grid_by_class
    def _handle_single_drop(self, source_day, source_period_col, target_day, target_period_col):
        """
        (YENİ AD: Eski _handle_intelligent_drop)
        Tekil sürükle-bırak işlemini yakalar ve scheduler_logic'e devreder.
        """
        source_period = source_period_col - 1
        target_period = target_period_col - 1
        # 1. Taşınan dersin bilgilerini al (Sadece öğretmen tablosundan)
        lesson_info = self._get_lesson_info_at(self.teacher_schedule_table, source_day, source_period)
        if not lesson_info or 'entry_object' not in lesson_info:
            print("Sürüklenen kaynak ders bulunamadı.")
            return
        source_entry = lesson_info['entry_object']
        # 2. Yeni Beyni (Scheduler Logic) Çalıştır
        success, message, chain_log = self.scheduler_logic.move_entry_with_displacement(
            source_entry,
            target_day,      # target_day_idx
            target_period    # target_period_idx
        )
        # 3. Sonucu Kullanıcıya Göster
        log_text = "\n".join(chain_log) if chain_log else ""
        # --- ESKİ KOD BAŞLANGICI ---
        # msg_box = QMessageBox(self)
        # msg_box.setText(message)
        # msg_box.setInformativeText(f"İşlem detayları:\n{log_text}")
        # undo_button = None
        # if success:
        #    msg_box.setIcon(QMessageBox.Icon.Information)
        #    msg_box.setWindowTitle("Taşıma Başarılı")
        #    undo_button = msg_box.addButton("Geri Al (İptal)", QMessageBox.ButtonRole.RejectRole)
        #    msg_box.addButton("Tamam", QMessageBox.ButtonRole.AcceptRole)
        # else:
        #    msg_box.setIcon(QMessageBox.Icon.Warning)
        #    msg_box.setWindowTitle("Taşıma Başarısız")
        #    msg_box.addButton("Tamam", QMessageBox.ButtonRole.AcceptRole)
        # ret = msg_box.exec()
        # if success and msg_box.clickedButton() == undo_button:
        # --- ESKİ KOD SONU ---
        if success:
            ret = self.show_themed_messagebox(
                'information',
                "Taşıma Başarılı",
                message,
                informative_text=f"İşlem detayları:\n{log_text}",
                buttons=QMessageBox.StandardButton.Ok | QMessageBox.StandardButton.Cancel, # Ok="Tamam", Cancel="Geri Al"
                default_button=QMessageBox.StandardButton.Ok
            )
            # "Geri Al" (Cancel) butonuna basıldıysa
            if ret == QMessageBox.StandardButton.Cancel:
                print("Kullanıcı 'Geri Al' seçti. İşlem geri alınıyor...")
                self.scheduler_logic._rollback_state() 
                self.refresh_schedule_table(self.schedule_teacher_selector.currentData(), 'teacher')
                self.refresh_schedule_table(self.schedule_class_selector.currentData(), 'class')
                return
        else:
            self.show_themed_messagebox(
                'warning',
                "Taşıma Başarısız",
                message,
                informative_text=f"İşlem detayları:\n{log_text}"
            )
        # 4. Arayüzü Yenile
        self.refresh_schedule_table(self.schedule_teacher_selector.currentData(), 'teacher')
        self.refresh_schedule_table(self.schedule_class_selector.currentData(), 'class')
    def _handle_block_drop(self, source_row1, source_col1, source_row2, source_col2,
                       target_row1, target_col1, target_row2, target_col2):
        """
        (YENİ - Blok Taşıma İçin)
        İki saatlik bir ders bloğunu sürükle-bırak ile taşır.
        """
        print("\n--- _handle_block_drop BAŞLADI ---")
        print(f"  Kaynak1: Gün={source_row1}, Periyot={source_period1}")
        print(f"  Kaynak2: Gün={source_row2}, Periyot={source_period2}")
        print(f"  Hedef1: Gün={target_row1}, Periyot={target_period1}")
        print(f"  Hedef2: Gün={target_row2}, Periyot={target_period2}")
        lesson_info1 = self._get_lesson_info_at(self.teacher_schedule_table, source_row1, source_period1)
        lesson_info2 = self._get_lesson_info_at(self.teacher_schedule_table, source_row2, source_period2)
        if lesson_info1 and 'entry_object' in lesson_info1:
            print(f"  Taşınan Blok Parça 1: {lesson_info1['entry_object']}")
        else:
            print("  !!! Taşınan blok parça 1 bilgisi ALINAMADI !!!")
        if lesson_info2 and 'entry_object' in lesson_info2:
            print(f"  Taşınan Blok Parça 2: {lesson_info2['entry_object']}")
        else:
            print("  !!! Taşınan blok parça 2 bilgisi ALINAMADI !!!")
        source_period1 = source_col1 - 1
        source_period2 = source_col2 - 1
        target_period1 = target_col1 - 1
        target_period2 = target_col2 - 1
        # 1. Taşınan bloğun ilk parçasının bilgilerini al (Sadece öğretmen tablosundan)
        lesson_info1 = self._get_lesson_info_at(self.teacher_schedule_table, source_row1, source_period1)
        # İkinci parçanın bilgilerini de alalım (doğrulama için)
        lesson_info2 = self._get_lesson_info_at(self.teacher_schedule_table, source_row2, source_period2)
        if not lesson_info1 or 'entry_object' not in lesson_info1 or \
        not lesson_info2 or 'entry_object' not in lesson_info2:
            self.show_themed_messagebox('critical', "Blok Taşıma Hatası", "Sürüklenen blok ders bilgileri alınamadı.")
            return
        source_entry1 = lesson_info1['entry_object']
        source_entry2 = lesson_info2['entry_object']
        # Güvenlik kontrolü: Gerçekten aynı ders/öğretmen bloğu mu?
        if not (source_entry1.course_id == source_entry2.course_id and
                source_entry1.teacher_id == source_entry2.teacher_id and
                source_entry1.class_id == source_entry2.class_id and
                source_entry1.day_idx == source_entry2.day_idx and # Aynı gün olmalılar
                abs(source_entry1.period_idx - source_entry2.period_idx) == 1): # Bitişik olmalılar
            self.show_themed_messagebox('warning', "Blok Taşıma Uyarısı", "Sürüklenen iki ders tutarlı bir blok oluşturmuyor.")
            return
        # Hedef koordinatların tutarlı olduğundan emin ol (aynı gün, bitişik saat)
        if not (target_row1 == target_row2 and abs(target_period1 - target_period2) == 1):
            self.show_themed_messagebox('warning', "Geçersiz Hedef", "Blok dersler sadece aynı gün içindeki bitişik saatlere taşınabilir.")
            return
        # 2. Yeni Beyni (Scheduler Logic) Çalıştır
        # ÖNEMLİ: Zincirleme mantığı zaten partnerleri bulup birlikte hareket ettirmeye
        # çalışacağı için, SADECE bloğun İLK parçasını (daha erken saatte olanı)
        # hedefin İLK saatine (daha erken olana) taşımayı denememiz yeterli.
        first_source_entry = source_entry1 if source_entry1.period_idx < source_entry2.period_idx else source_entry2
        first_target_day = target_row1 # target_row1 ve target_row2 aynı
        first_target_period = min(target_period1, target_period2)
        success, message, chain_log = self.scheduler_logic.move_entry_with_displacement(
            first_source_entry, # Sadece ilk parçayı gönder
            first_target_day,
            first_target_period
        )
        # 3. Sonucu Kullanıcıya Göster
        log_text = "\n".join(chain_log)
        if success:
            self.show_themed_messagebox('information', "Blok Taşıma Başarılı", message, informative_text=f"İşlem detayları:\n{log_text}") # <<< YENİ
        else:
            self.show_themed_messagebox('warning', "Blok Taşıma Başarısız", message, informative_text=f"İşlem detayları:\n{log_text}") # <<< YENİ
        # 4. Arayüzü Yenile
        self.refresh_schedule_table(self.schedule_teacher_selector.currentData(), 'teacher')
        self.refresh_schedule_table(self.schedule_class_selector.currentData(), 'class')
    def _open_exclude_teachers_dialog(self):
        """ Nöbetten hariç tutulacak öğretmenleri seçme dialog'unu açar. """
        # Dialog'a göndermek için güncel öğretmen listesini ve hariç tutulanları al
        # ÖNEMLİ: Ana uygulamadaki öğretmen listesini (teachers_temp) kullanalım
        all_teachers = self.teachers_temp
        excluded_ids_set = self.duty_manager.excluded_teacher_ids # Set olarak al
        dialog = ExcludedTeacherDialog(all_teachers, excluded_ids_set, self)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            # Seçilen yeni ID listesini al
            new_excluded_ids = dialog.get_selected_ids()
            # DutyScheduleManager'ı güncelle
            self.duty_manager.set_excluded_teachers(new_excluded_ids)
            # Değişikliği kaydet (opsiyonel ama önerilir)
            self._save_duty_assignments_state() # Kaydetme fonksiyonunu da güncelleyeceğiz
            self.show_themed_messagebox(
                'information',
                "Güncellendi",
                f"{len(new_excluded_ids)} öğretmen nöbetten hariç tutuldu."
            )
    def create_exam_planner_tab(self):
        """
        Aşama 3: Kelebek Sistemi (Sınav Planlama) için ana arayüz sekmesini oluşturur.
        """
        tab = QWidget()
        main_layout = QVBoxLayout(tab)
        # 1. Başlık
        header_label = QLabel("Kelebek Sistemi Sınav Planlaması")
        apply_styles_from_config(header_label, ['ProgramSayfasi', 'PageTitle'], self.visual_settings)
        header_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        main_layout.addWidget(header_label)
        # 2. Ana İçerik Alanı (Yatay)
        content_layout = QHBoxLayout()
        main_layout.addLayout(content_layout, 1) # Esneyen alan
        # 3. Sol Taraf (Ayarlar)
        settings_group = QGroupBox("1. Sınav Ayarları")
        apply_styles_from_config(settings_group, ['SinavPlanlama', 'GroupBox'], self.visual_settings)
        settings_layout = QFormLayout(settings_group)
        # Sınav Günü
        self.exam_day_selector = NoScrollComboBox()
        self.exam_day_selector.addItems(["Pazartesi", "Salı", "Çarşamba", "Perşembe", "Cuma"]) # Dinamik değil, sabit
        apply_styles_from_config(self.exam_day_selector, ['ProgramSayfasi', 'ComboBox'], self.visual_settings)
        settings_layout.addRow("Sınav Günü:", self.exam_day_selector)
        # Sınav Saati
        self.exam_period_selector = NoScrollComboBox()
        # Bu listeyi, bir sonraki adımda dinamik saat listemizle dolduracağız
        apply_styles_from_config(self.exam_period_selector, ['ProgramSayfasi', 'ComboBox'], self.visual_settings)
        settings_layout.addRow("Sınav Saati:", self.exam_period_selector)
        # Gözetmen Atama Yöntemi
        self.exam_auto_teacher_check = QCheckBox("Gözetmenleri programdan otomatik bul (Önerilen)")
        self.exam_auto_teacher_check.setChecked(True)
        self.exam_auto_teacher_check.setStyleSheet("color: black; font-weight: bold;")
        settings_layout.addRow(self.exam_auto_teacher_check)
        content_layout.addWidget(settings_group, 1) # Sol taraf (dar)
        # 4. Orta Taraf (Sınava Girecekler ve Salonlar)
        lists_layout = QHBoxLayout()
        # Sınava Girecek Seviyeler
        levels_group = QGroupBox("2. Sınava Girecek Seviyeler")
        apply_styles_from_config(levels_group, ['SinavPlanlama', 'GroupBox'], self.visual_settings)
        levels_v_layout = QVBoxLayout(levels_group)
        self.exam_levels_list = QListWidget()
        self.exam_levels_list.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        apply_styles_from_config(self.exam_levels_list, ['SinavPlanlama', 'ListWidget'], self.visual_settings)
        levels_v_layout.addWidget(self.exam_levels_list)
        # Sınav Salonları (Derslikler)
        classrooms_group = QGroupBox("3. Sınav Salonları (Derslikler)")
        apply_styles_from_config(classrooms_group, ['SinavPlanlama', 'GroupBox'], self.visual_settings)
        classrooms_v_layout = QVBoxLayout(classrooms_group)
        self.exam_classrooms_list = QListWidget()
        self.exam_classrooms_list.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        apply_styles_from_config(self.exam_classrooms_list, ['SinavPlanlama', 'ListWidget'], self.visual_settings)
        classrooms_v_layout.addWidget(self.exam_classrooms_list)
        lists_layout.addWidget(levels_group)
        lists_layout.addWidget(classrooms_group)
        content_layout.addLayout(lists_layout, 3) # Orta taraf (geniş)
        # 5. Alt Buton
        self.exam_plan_button = QPushButton("Sınav Planını Oluştur")
        apply_styles_from_config(
            self.exam_plan_button, 
            {"base": "StandartButon.base", "renk_temasi": "Yesil", "icon": "fa5s.cogs", "font-size": 14}, 
            self.visual_settings
        )
        self.exam_plan_button.clicked.connect(self._run_exam_planner)
        main_layout.addWidget(self.exam_plan_button)
        return tab
    def _is_teacher_available_at_slot(self, teacher: Ogretmen, day_idx: int, period_idx: int) -> bool:
        """
        Bir öğretmenin, kısıtlamalarına (Müsait Değil, Koordinatörlük) göre
        belirli bir gün/saatte 'müsait' olup olmadığını kontrol eder.
        """
        # (Bu, scheduler.py'deki mantığın bir benzeridir)
        total_busy_slots_str = (teacher.musait_degil or "") + ";" + (teacher.koordinatorluk_saatleri or "")
        if not total_busy_slots_str:
            return True # Kısıtlama yoksa müsaittir
        try:
            for part in total_busy_slots_str.split(';'):
                if ':' not in part: continue
                day_str, slots_str = part.split(':')
                if not day_str.isdigit() or int(day_str) != day_idx:
                    continue # Bu, aradığımız gün değil
                # Aradığımız günü bulduk, saatleri kontrol et
                for slot_str in slots_str.split(','):
                    if not slot_str.isdigit(): continue
                    if int(slot_str) == period_idx:
                        return False # Kısıtlama bulundu, müsait DEĞİL
            return True # O gün için kısıtlama bulundu ama bu saatte değil
        except Exception as e:
            print(f"HATA: Öğretmen {teacher.ad_soyad} kısıtlaması okunurken: {e}")
            return True # Hata olursa, müsait varsay
    def _populate_exam_planner_lists(self):
        """
        Aşama 3: 'Sınav Planlama' sekmesindeki listeleri (Saat, Seviye, Salon) doldurur.
        """
        if not hasattr(self, 'exam_period_selector'):
            return # Arayüz henüz yüklenmediyse çık
        # 1. Sınav Saati
        self.exam_period_selector.blockSignals(True)
        self.exam_period_selector.clear()
        # Saat listesini (dinamik saat güncellemesinden sonra) self.period_times_list'ten al
        for i in range(self.num_schedule_periods):
            try:
                start_time = self.period_times_list[i][0]
                self.exam_period_selector.addItem(f"{i+1}. Saat ({start_time})", i) # Veri: Periyot indeksi
            except (IndexError, TypeError):
                self.exam_period_selector.addItem(f"{i+1}. Saat", i)
        self.exam_period_selector.blockSignals(False)
        # 2. Sınav Seviyeleri (Sınıflardan al)
        self.exam_levels_list.clear()
        try:
            # Mevcut tüm sınıflardan benzersiz seviyeleri bul
            all_levels = sorted(list({c.seviye for c in self.classes_temp}))
            for level in all_levels:
                item = QListWidgetItem(f"{level}. Sınıflar")
                item.setData(Qt.ItemDataRole.UserRole, level) # Veri: Seviye (int)
                self.exam_levels_list.addItem(item)
        except Exception as e:
            print(f"HATA: Sınav seviyeleri listesi doldurulurken: {e}")
        # 3. Sınav Salonları (Dersliklerden al)
        self.exam_classrooms_list.clear()
        try:
            # Sadece atölye olmayan, normal derslikleri al (veya tümünü)
            # Şimdilik tümünü alalım:
            sorted_classrooms = sorted(self.classrooms_temp, key=lambda c: locale.strxfrm(c.derslik_adi))
            for classroom in sorted_classrooms:
                item = QListWidgetItem(f"{classroom.derslik_adi} (Kapasite: {classroom.kapasite})")
                item.setData(Qt.ItemDataRole.UserRole, classroom.derslik_id) # Veri: Derslik ID
                self.exam_classrooms_list.addItem(item)
        except Exception as e:
            print(f"HATA: Sınav salonları listesi doldurulurken: {e}")
    def _run_exam_planner(self):
        """
        Aşama 4: 'Planla' butonuna basıldığında Kelebek Algoritmasını çalıştırır.
        (v2 - Gerçek Öğrenci Veritabanını Kullanır)
        """
        print("Sınav planlama algoritması başlatıldı (v2 - Gerçek Öğrenci)...")
        GOZETMEN_PER_SALON = 1 # Her salona atanacak gözetmen sayısı
        try:
            # 1. GİRDİLERİ TOPLA
            day_idx = self.exam_day_selector.currentIndex()
            period_idx = self.exam_period_selector.currentData()
            selected_levels_items = self.exam_levels_list.selectedItems()
            selected_classrooms_items = self.exam_classrooms_list.selectedItems()
            is_auto_teacher = self.exam_auto_teacher_check.isChecked()
            if not selected_levels_items:
                self.show_themed_messagebox('warning', "Eksik Bilgi", "Lütfen sınava girecek en az bir seviye seçin (örn: 9. Sınıflar).")
                return
            if not selected_classrooms_items:
                self.show_themed_messagebox('warning', "Eksik Bilgi", "Lütfen sınavın yapılacağı en az bir salon (derslik) seçin.")
                return
            selected_levels = {item.data(Qt.ItemDataRole.UserRole) for item in selected_levels_items}
            selected_classroom_ids = {item.data(Qt.ItemDataRole.UserRole) for item in selected_classrooms_items}
            # 2. KAPASİTE ve GERÇEK ÖĞRENCİ HAVUZU HESAPLAMA
            student_pool = [] # (Ogrenci Nesnesi, Sınıf Adı)
            classes_in_exam_ids = set() # Sınava giren sınıfların ID'leri
            # Sınıf haritasını al (Hızlı erişim için)
            class_map = self.classes_temp_map
            for sinif_id, sinif_obj in class_map.items():
                if sinif_obj.seviye in selected_levels:
                    classes_in_exam_ids.add(sinif_id)
                    # Bu sınıfın GERÇEK öğrencilerini veritabanından çek
                    students_in_class = database.get_students_by_class_id(sinif_id)
                    if not students_in_class:
                        print(f"UYARI: {sinif_obj} sınıfı seçildi ancak 'Öğrenci Aktarma' sekmesinde hiç öğrencisi görünmüyor.")
                    for student in students_in_class:
                        student_pool.append( (student, str(sinif_obj)) ) # (Ogrenci, "9/A")
            total_student_count = len(student_pool)
            total_capacity = 0
            selected_classrooms = [] # (Derslik Nesnesi, Kapasite)
            for room_id in selected_classroom_ids:
                if room_id in self.classrooms_temp_map:
                    room = self.classrooms_temp_map[room_id]
                    total_capacity += room.kapasite
                    selected_classrooms.append( (room, room.kapasite) )
            if total_student_count == 0:
                self.show_themed_messagebox('warning', "Öğrenci Bulunamadı",
                    "Seçtiğiniz seviyelerde hiç öğrenci bulunamadı.\n\nLütfen 'Veri Yönetimi -> Sınıflar -> Öğrenci Aktarma' sekmesinden e-Okul listenizi yüklediğinizden emin olun.")
                return
            if total_capacity < total_student_count:
                self.show_themed_messagebox('warning', "Kapasite Yetersiz",
                    f"Seçilen seviyelerde toplam {total_student_count} öğrenci var.\n"
                    f"Ancak seçtiğiniz salonların toplam kapasitesi sadece {total_capacity}.\n"
                    f"Lütfen daha fazla salon ekleyin.")
                return
            # 3. GÖZETMEN HAVUZU OLUŞTURMA (Otomatikse)
            available_teachers_pool = set() # Set (ID'leri tutar)
            if is_auto_teacher:
                print(f"Otomatik gözetmen aranıyor (Gün: {day_idx}, Saat: {period_idx})")
                # ÖNCELİK 1: Sınavdaki sınıflara o an dersi olan öğretmenler
                print("  Öncelik 1: Dersteki öğretmenler aranıyor...")
                for teacher_id, schedule in self.scheduler_logic.solution_by_teacher_temp.items():
                    entry = schedule.get(day_idx, {}).get(period_idx)
                    # O saatte dersi varsa VE o ders sınava giren sınıflardan birindeyse
                    if entry and entry.class_id in classes_in_exam_ids:
                        available_teachers_pool.add(teacher_id)
                print(f"  Öncelik 1 sonucu: {len(available_teachers_pool)} öğretmen bulundu.")
                # ÖNCELİK 2: O gün/saat kısıtlaması olmayan diğer tüm öğretmenler
                print("  Öncelik 2: Kısıtlaması olmayan diğer öğretmenler aranıyor...")
                # Kalan tüm öğretmenleri (henüz havuzda olmayan) al
                remaining_teacher_ids = {t.ogretmen_id for t in self.teachers_temp} - available_teachers_pool
                for teacher_id in remaining_teacher_ids:
                    # Nöbetten 'Hariç Tutulan' öğretmenleri atla
                    if teacher_id in self.duty_manager.excluded_teacher_ids:
                        continue
                    teacher_obj = self.teachers_temp_map.get(teacher_id)
                    if not teacher_obj:
                        continue
                    # Yeni yardımcı fonksiyonu kullanarak kısıtlamasını kontrol et
                    if self._is_teacher_available_at_slot(teacher_obj, day_idx, period_idx):
                        available_teachers_pool.add(teacher_id) # Havuza ekle
                print(f"  Öncelik 2 sonrası toplam havuz: {len(available_teachers_pool)} öğretmen.")
            needed_teachers = len(selected_classrooms) * GOZETMEN_PER_SALON
            if len(available_teachers_pool) < needed_teachers:
                reply = self.show_themed_messagebox('question', "Gözetmen Yetersiz",
                    f"Bu sınav için {needed_teachers} gözetmen gerekiyor, ancak programdan otomatik olarak sadece {len(available_teachers_pool)} öğretmen bulundu.\n\n"
                    "Yine de devam edilsin mi?",
                    buttons=QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                    default_button=QMessageBox.StandardButton.No
                )
                if reply == QMessageBox.StandardButton.No: return
            # 4. KELEBEK DAĞITIMI YAP
            print("Kelebek sistemi uygulanıyor (Gerçek öğrenci havuzu karıştırılıyor)...")
            random.shuffle(student_pool) # <-- GERÇEK OTURMA DÜZENİ BURADA OLUŞUYOR
            teacher_pool_list = list(available_teachers_pool)
            random.shuffle(teacher_pool_list)
            final_plan = {} # { "Salon Adı": {"gozetmenler": [], "ogrenciler": [(Ogrenci, SınıfAdı), ...]} }
            student_index = 0
            teacher_index = 0
            selected_classrooms.sort(key=lambda x: x[1], reverse=True)
            for room_obj, capacity in selected_classrooms:
                room_name = room_obj.derslik_adi
                final_plan[room_name] = {"gozetmenler": [], "ogrenciler": []}
                # Öğrencileri yerleştir
                for _ in range(capacity):
                    if student_index < len(student_pool):
                        final_plan[room_name]["ogrenciler"].append(student_pool[student_index])
                        student_index += 1
                    else:
                        break # Öğrenci kalmadı
                # Gözetmenleri yerleştir
                for _ in range(GOZETMEN_PER_SALON):
                    if teacher_index < len(teacher_pool_list):
                        teacher_id = teacher_pool_list[teacher_index]
                        teacher_name = self.teachers_temp_map[teacher_id].ad_soyad
                        final_plan[room_name]["gozetmenler"].append(teacher_name)
                        teacher_index += 1
                    else:
                        final_plan[room_name]["gozetmenler"].append("[EKSİK GÖZETMEN]")
            # 5. SONUCU GÖSTER (Aşama 5)
            print("Planlama tamamlandı. Sonuç ekranı oluşturuluyor...")
            self._show_exam_plan_results(final_plan)
        except Exception as e:
            self.show_themed_messagebox('critical', "Planlama Hatası", "Sınav planlaması sırasında beklenmedik bir hata oluştu:", informative_text=str(e))
            import traceback
            traceback.print_exc()
    def _create_sgk_stajyer_tab(self):
            """ 'SGK İşlemleri' için ana arayüz sekmesini oluşturur. """
            tab = QWidget()
            main_layout = QVBoxLayout(tab)
            # 1. Başlık
            header_label = QLabel("SGK e-Bildirge Stajyer Yönetimi")
            apply_styles_from_config(header_label, ['ProgramSayfasi', 'PageTitle'], self.visual_settings)
            header_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
            main_layout.addWidget(header_label)
            # SGK Ayarları Formu ---
            settings_group = QGroupBox("SGK e-Bildirge İşyeri Bilgileri")
            apply_styles_from_config(settings_group, ['SinavPlanlama', 'GroupBox'], self.visual_settings)
            settings_layout = QFormLayout(settings_group)
            self.sgk_sicil_input = QLineEdit()
            self.sgk_vergi_input = QLineEdit()
            self.sgk_isyeri_sifre_input = QLineEdit()
            self.sgk_isyeri_sifre_input.setEchoMode(QLineEdit.EchoMode.Password)
            self.sgk_sistem_sifre_input = QLineEdit()
            self.sgk_sistem_sifre_input.setEchoMode(QLineEdit.EchoMode.Password)
            self.sgk_araci_input = QLineEdit()
            self.sgk_araci_input.setText("000")
            self.sgk_kontrol_input = QLineEdit()
            # Stilleri uygula
            for inp in [self.sgk_sicil_input, self.sgk_vergi_input, self.sgk_isyeri_sifre_input,
                        self.sgk_sistem_sifre_input, self.sgk_araci_input, self.sgk_kontrol_input]:
                apply_styles_from_config(inp, ['LoginPanel', 'InputFields'], self.visual_settings)
            settings_layout.addRow("İşyeri SGK Sicil No:", self.sgk_sicil_input)
            settings_layout.addRow("İşyeri Vergi No (TCK):", self.sgk_vergi_input)
            settings_layout.addRow("E-Bildirge İşyeri Şifresi:", self.sgk_isyeri_sifre_input)
            settings_layout.addRow("E-Bildirge Sistem Şifresi:", self.sgk_sistem_sifre_input)
            settings_layout.addRow("XML Aracı No (Genelde 000):", self.sgk_araci_input)
            settings_layout.addRow("XML Kontrol No (Opsiyonel):", self.sgk_kontrol_input)
            # Kaydet Butonu
            save_settings_btn = QPushButton("💾 SGK Ayarlarını Kaydet")
            apply_styles_from_config(save_settings_btn, {"base": "StandartButon.base", "renk_temasi": "Mavi"}, self.visual_settings)
            save_settings_btn.clicked.connect(self._save_sgk_settings)
            settings_layout.addRow(save_settings_btn)
            main_layout.addWidget(settings_group)
            # 2. Butonlar
            buttons_layout = QHBoxLayout()     
            self.sgk_add_btn = QPushButton(" Yeni Stajyer Ekle")
            apply_styles_from_config(self.sgk_add_btn, ['VeriYonetimi', 'Buttons', 'AddButton'], self.visual_settings)
            self.sgk_add_btn.clicked.connect(self._add_stajyer)        
            self.sgk_edit_btn = QPushButton(" Seçili Stajyeri Düzenle")
            apply_styles_from_config(self.sgk_edit_btn, ['VeriYonetimi', 'Buttons', 'EditButton'], self.visual_settings)
            self.sgk_edit_btn.clicked.connect(self._edit_stajyer)
            self.sgk_del_btn = QPushButton(" Seçili Stajyeri Sil")
            apply_styles_from_config(self.sgk_del_btn, ['VeriYonetimi', 'Buttons', 'DeleteButton'], self.visual_settings)
            self.sgk_del_btn.clicked.connect(self._delete_stajyer)
            buttons_layout.addWidget(self.sgk_add_btn)
            buttons_layout.addWidget(self.sgk_edit_btn)
            buttons_layout.addWidget(self.sgk_del_btn)
            buttons_layout.addStretch()       
            self.sgk_xml_btn = QPushButton(" SGK XML Oluştur")
            xml_btn_style = {"base": "StandartButon.base", "renk_temasi": "Yesil", "icon": "fa5s.file-code"}
            apply_styles_from_config(self.sgk_xml_btn, xml_btn_style, self.visual_settings)
            self.sgk_xml_btn.setToolTip("Listedeki TÜM stajyerler için SGK e-Bildirge XML dosyasını oluşturur.")
            self.sgk_xml_btn.clicked.connect(self._generate_sgk_xml)
            buttons_layout.addWidget(self.sgk_xml_btn)
            main_layout.addLayout(buttons_layout)
            # 3. Stajyer Tablosu
            self.stajyer_table = QTableWidget()
            self.stajyer_table.setColumnCount(7) # ID, TCK, Ad, Soyad, Meslek Kodu, Ücret, Gün
            self.stajyer_table.setHorizontalHeaderLabels([
                "ID", "TC Kimlik No", "Adı", "Soyadı", "Meslek Kodu", "Ücret (PEK)", "Prim Günü"
            ])
            apply_styles_from_config(self.stajyer_table, ['Atamalar', 'DerseOgretmenAtama', 'TableWidget'], self.visual_settings)
            self.stajyer_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
            self.stajyer_table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
            self.stajyer_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
            # Sütun genişlikleri
            self.stajyer_table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents) # ID
            self.stajyer_table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch) # TCK
            self.stajyer_table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch) # Ad
            self.stajyer_table.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeMode.Stretch) # Soyad
            self.stajyer_table.horizontalHeader().setSectionResizeMode(4, QHeaderView.ResizeMode.ResizeToContents)
            self.stajyer_table.horizontalHeader().setSectionResizeMode(5, QHeaderView.ResizeMode.ResizeToContents)
            self.stajyer_table.horizontalHeader().setSectionResizeMode(6, QHeaderView.ResizeMode.ResizeToContents)
            self.stajyer_table.doubleClicked.connect(self._edit_stajyer)
            main_layout.addWidget(self.stajyer_table) 
            return tab
    def _load_sgk_settings(self):
        """Veritabanından SGK ayarlarını çeker ve formu doldurur."""
        if not hasattr(self, 'sgk_sicil_input'):
            return
        try:
            settings = database.get_settings().to_dict()
            self.sgk_sicil_input.setText(settings.get('sgk_sicil_no', ''))
            self.sgk_vergi_input.setText(settings.get('sgk_vergi_no', ''))
            self.sgk_isyeri_sifre_input.setText(settings.get('sgk_isyeri_sifresi', ''))
            self.sgk_sistem_sifre_input.setText(settings.get('sgk_sistem_sifresi', ''))
            self.sgk_araci_input.setText(settings.get('sgk_araci_no', '000'))
            self.sgk_kontrol_input.setText(settings.get('sgk_kontrol_no', ''))
        except Exception as e:
            print(f"SGK ayarları yüklenirken hata: {e}")
    def _load_stajyerler_list(self):
        """
        API'den tüm stajyer öğrencileri çeker ve
        'SGK İşlemleri' sekmesindeki QTableWidget'ı doldurur.
        """
        if not hasattr(self, 'stajyer_table'):
            return # Arayüz hazır değilse çık
        try:
            # Veritabanından stajyer listesini çek
            stajyer_list = database.get_all_stajyerler()
            self.stajyer_table.setRowCount(len(stajyer_list))
            for row, stajyer in enumerate(stajyer_list):
                # StajyerOgrenci nesnesinden değerleri al
                stajyer_id = stajyer.stajyer_id
                tck_no = stajyer.tck_no
                ad = stajyer.ad
                soyad = stajyer.soyad
                meslek_kodu = stajyer.meslek_kodu
                ucret = stajyer.ucret
                prim_gunu = stajyer.prim_gunu
                # ID
                id_item = QTableWidgetItem(str(stajyer_id))
                id_item.setData(Qt.ItemDataRole.UserRole, stajyer_id) # ID'yi veriye sakla
                id_item.setFlags(id_item.flags() & ~Qt.ItemFlag.ItemIsEditable)
                # Diğer alanlar
                tck_item = QTableWidgetItem(tck_no)
                ad_item = QTableWidgetItem(ad)
                soyad_item = QTableWidgetItem(soyad)
                meslek_kodu_item = QTableWidgetItem(meslek_kodu)
                ucret_item = QTableWidgetItem(f"{ucret:.2f} TL") # Formatlı
                prim_gunu_item = QTableWidgetItem(str(prim_gunu))
                # Tüm hücreleri düzenlenemez yap
                for item in [tck_item, ad_item, soyad_item, meslek_kodu_item, ucret_item, prim_gunu_item]:
                    item.setFlags(item.flags() & ~Qt.ItemFlag.ItemIsEditable)
                self.stajyer_table.setItem(row, 0, id_item)
                self.stajyer_table.setItem(row, 1, tck_item)
                self.stajyer_table.setItem(row, 2, ad_item)
                self.stajyer_table.setItem(row, 3, soyad_item)
                self.stajyer_table.setItem(row, 4, meslek_kodu_item)
                self.stajyer_table.setItem(row, 5, ucret_item)
                self.stajyer_table.setItem(row, 6, prim_gunu_item)
            self.stajyer_table.resizeRowsToContents()
            print(f"SGK Stajyer tablosu, {len(stajyer_list)} kayıt ile güncellendi.")
        except Exception as e:
            print(f"HATA: Stajyer listesi yüklenirken: {e}")
            self.stajyer_table.setRowCount(0)
    def _show_exam_plan_results(self, final_plan: Dict):
        """
        Aşama 5 (Kalıcı): Planlama sonucunu yeni ExamPlanResultDialog diyalogunda gösterir.
        """
        try:
            # Yeni (v2) diyalog sınıfını çağır
            dialog = ExamPlanResultDialog(final_plan, self) # self = parent (MainWindow)
            dialog.exec()
        except Exception as e:
            self.show_themed_messagebox('critical', "Sonuç Ekranı Hatası",
                                        "Sınav planı oluşturuldu ancak sonuç ekranı gösterilirken bir hata oluştu:",
                                        informative_text=str(e))
            import traceback
            traceback.print_exc()
    def _add_stajyer(self):
        """ 'Yeni Stajyer Ekle' butonuna basıldığında StajyerDialog'u açar. """
        dialog = StajyerDialog(None, self) # Yeni kayıt için stajyer=None
        if dialog.exec() == QDialog.DialogCode.Accepted:
            data = dialog.get_data()
            if data:
                try:
                    # StajyerOgrenci nesnesi oluştur
                    stajyer = StajyerOgrenci(
                        stajyer_id=-1,  # Yeni kayıt için geçici ID
                        ad=data['ad'],
                        soyad=data['soyad'],
                        tck_no=data['tck_no'],
                        meslek_kodu=data.get('meslek_kodu', ''),
                        ucret=data.get('ucret', 0.0),
                        prim_gunu=data.get('prim_gunu', 0),
                        ise_giris_ggaa=data.get('ise_giris_ggaa', ''),
                        isten_cikis_ggaa=data.get('isten_cikis_ggaa', ''),
                        eksik_gun=data.get('eksik_gun', 0),
                        eksik_gun_nedeni=data.get('eksik_gun_nedeni', ''),
                        isten_cikis_nedeni=data.get('isten_cikis_nedeni', '')
                    )
                    # Veritabanına ekle
                    new_id = database.add_stajyer(stajyer)
                    if new_id:
                        self.show_themed_messagebox('information', "Başarılı", f"Stajyer '{data['ad']} {data['soyad']}' başarıyla eklendi.")
                        self._load_stajyerler_list() # Tabloyu yenile
                    else:
                        self.show_themed_messagebox('warning', "Kayıt Hatası", f"TC Kimlik No '{data['tck_no']}' zaten kayıtlı.")
                except ValueError as e:
                    # TCK No validasyon hatası
                    self.show_themed_messagebox('warning', "Geçersiz TCK No", str(e))
                except Exception as e:
                    self.show_themed_messagebox('critical', "Hata", f"Stajyer ekleme işlemi sırasında bir hata oluştu: {str(e)}")
    def _edit_stajyer(self):
        """ 'Seçili Stajyeri Düzenle' butonuna basıldığında StajyerDialog'u açar. """
        selected_items = self.stajyer_table.selectedItems()
        if not selected_items:
            self.show_themed_messagebox('warning', "Uyarı", "Lütfen düzenlemek için bir stajyer seçin.")
            return
        try:
            selected_row = selected_items[0].row()
            stajyer_id = self.stajyer_table.item(selected_row, 0).data(Qt.ItemDataRole.UserRole)
            # API'den veya veritabanından tam stajyer nesnesini almamız lazım
            # Ama şimdilik basitçe tablo verisinden bir StajyerOgrenci oluşturalım:
            stajyer_obj = StajyerOgrenci(
                stajyer_id=stajyer_id,
                tck_no=self.stajyer_table.item(selected_row, 1).text(),
                ad=self.stajyer_table.item(selected_row, 2).text(),
                soyad=self.stajyer_table.item(selected_row, 3).text(),
                meslek_kodu=self.stajyer_table.item(selected_row, 4).text(),
                ucret=float(self.stajyer_table.item(selected_row, 5).text().split(" ")[0]),
                prim_gunu=int(self.stajyer_table.item(selected_row, 6).text()),
                # Not: Diğer alanlar (ise_giris vb.) eksik olacak.
                # Daha sağlam bir yöntem, API'den /stajyer/{id} GET isteği yapmaktır.
                # Şimdilik bu alanları boş varsayalım:
                ise_giris_ggaa="", isten_cikis_ggaa="", eksik_gun=0, 
                eksik_gun_nedeni="", isten_cikis_nedeni=""
            )
            dialog = StajyerDialog(stajyer_obj, self)
            if dialog.exec() == QDialog.DialogCode.Accepted:
                data = dialog.get_data()
                if data:
                    try:
                        # StajyerOgrenci nesnesi oluştur (güncellenmiş verilerle)
                        stajyer = StajyerOgrenci(
                            stajyer_id=stajyer_id,
                            ad=data['ad'],
                            soyad=data['soyad'],
                            tck_no=data['tck_no'],
                            meslek_kodu=data.get('meslek_kodu', ''),
                            ucret=data.get('ucret', 0.0),
                            prim_gunu=data.get('prim_gunu', 0),
                            ise_giris_ggaa=data.get('ise_giris_ggaa', ''),
                            isten_cikis_ggaa=data.get('isten_cikis_ggaa', ''),
                            eksik_gun=data.get('eksik_gun', 0),
                            eksik_gun_nedeni=data.get('eksik_gun_nedeni', ''),
                            isten_cikis_nedeni=data.get('isten_cikis_nedeni', '')
                        )
                        # Veritabanında güncelle
                        success = database.update_stajyer(stajyer)
                        if success:
                            self.show_themed_messagebox('information', "Başarılı", f"Stajyer '{data['ad']} {data['soyad']}' başarıyla güncellendi.")
                            self._load_stajyerler_list() # Tabloyu yenile
                        else:
                            self.show_themed_messagebox('warning', "Kayıt Hatası", f"TC Kimlik No '{data['tck_no']}' zaten başka bir kayıtta mevcut.")
                    except ValueError as e:
                        # TCK No validasyon hatası
                        self.show_themed_messagebox('warning', "Geçersiz TCK No", str(e))
                    except Exception as e:
                        self.show_themed_messagebox('critical', "Hata", f"Stajyer güncelleme işlemi sırasında bir hata oluştu: {str(e)}")
        except Exception as e:
            self.show_themed_messagebox('critical', "Hata", f"Stajyer düzenleme işlemi sırasında bir hata oluştu: {str(e)}")
    def _delete_stajyer(self):
        """ 'Seçili Stajyeri Sil' butonuna basıldığında kaydı siler. """
        selected_items = self.stajyer_table.selectedItems()
        if not selected_items:
            self.show_themed_messagebox('warning', "Uyarı", "Lütfen silmek için bir stajyer seçin.")
            return
        try:
            selected_row = selected_items[0].row()
            stajyer_id = self.stajyer_table.item(selected_row, 0).data(Qt.ItemDataRole.UserRole)
            stajyer_ad = self.stajyer_table.item(selected_row, 2).text()
            stajyer_soyad = self.stajyer_table.item(selected_row, 3).text()
            reply = self.show_themed_messagebox(
                'question',
                "Silme Onayı",
                f"'{stajyer_ad} {stajyer_soyad}' adlı stajyeri silmek istediğinizden emin misiniz?",
                buttons=QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                default_button=QMessageBox.StandardButton.No
            )
            if reply == QMessageBox.StandardButton.Yes:
                try:
                    success = database.delete_stajyer(stajyer_id)
                    if success:
                        self.show_themed_messagebox('information', "Başarılı", f"Stajyer başarıyla silindi.")
                        self._load_stajyerler_list() # Tabloyu yenile
                    else:
                        self.show_themed_messagebox('critical', "Hata", f"Stajyer silinemedi.")
                except Exception as e:
                    self.show_themed_messagebox('critical', "Hata", f"Stajyer silinirken bir hata oluştu: {str(e)}")
        except Exception as e:
            self.show_themed_messagebox('critical', "Hata", f"Stajyer silme işlemi sırasında bir hata oluştu: {str(e)}")
    def _save_sgk_settings(self):
        """SGK ayarlarını veritabanına kaydeder."""
        try:
            # Verileri al
            sgk_data = {
                "sgk_sicil_no": self.sgk_sicil_input.text().strip(),
                "sgk_vergi_no": self.sgk_vergi_input.text().strip(),
                "sgk_isyeri_sifresi": self.sgk_isyeri_sifre_input.text().strip(),
                "sgk_sistem_sifresi": self.sgk_sistem_sifre_input.text().strip(),
                "sgk_araci_no": self.sgk_araci_input.text().strip() or "000",
                "sgk_kontrol_no": self.sgk_kontrol_input.text().strip()
            }
            # Zorunlu alanları kontrol et
            if not sgk_data["sgk_sicil_no"] or not sgk_data["sgk_araci_no"]:
                self.show_themed_messagebox('warning', "Eksik Bilgi", 
                    "İşyeri SGK Sicil No ve Aracı No alanları zorunludur.")
                return
            # Veritabanına kaydet (mevcut ayarları güncelle)
            current_settings = database.get_settings().to_dict()
            current_settings.update(sgk_data)
            database.update_settings(current_settings)
            self.show_themed_messagebox('information', "Başarılı", 
                "SGK ayarları başarıyla kaydedildi.")
        except Exception as e:
            self.show_themed_messagebox('critical', "Hata", 
                f"SGK ayarları kaydedilirken bir hata oluştu: {str(e)}")
    def _generate_sgk_xml(self):
        """'SGK XML Oluştur' butonuna basıldığında tetiklenir. Kullanıcıdan Yıl/Ay bilgisi alır ve API'den XML içeriğini ister.
        """
        print("SGK XML oluşturma işlemi başlatıldı (API aracılığıyla)...")       
        # 1. Kullanıcıdan Yıl ve Ay bilgisi al
        try:
            current_year = datetime.now().year
            current_month = datetime.now().month
            if current_month == 1:
                default_year = current_year - 1
                default_month = 12
            else:
                default_year = current_year
                default_month = current_month - 1
            yil, ok1 = QInputDialog.getInt(self, "Bordro Yılı", "Lütfen Bordro Yılını (YYYY) girin:", default_year, 2020, 2050)
            if not ok1: return
            ay, ok2 = QInputDialog.getInt(self, "Bordro Ayı", "Lütfen Bordro Ayını (1-12) girin:", default_month, 1, 12)
            if not ok2: return
        except Exception as e:
            self.show_themed_messagebox('critical', "Giriş Hatası", f"Yıl/Ay alınırken bir hata oluştu: {str(e)}")
            return
        try:
            # 2. Veritabanından ayarları ve stajyer listesini çek
            print(f"Veritabanından {yil}/{ay} dönemi için SGK XML oluşturuluyor...")
            # Ayarları al (dict formatında)
            ayarlar_dict = database.get_settings().to_dict()
            # AyarlarModel nesnesine dönüştür (utils.create_sgk_xml bunu bekliyor)
            ayarlar = AyarlarModel(type('obj', (object,), {
                'keys': lambda: ayarlar_dict.keys(),
                '__getitem__': lambda self, key: ayarlar_dict[key]
            })())
            # Stajyer listesini al
            stajyer_listesi = database.get_all_stajyerler()
            # 3. Verileri Doğrula
            if not ayarlar.sgk_sicil_no or not ayarlar.sgk_araci_no:
                self.show_themed_messagebox('warning', "Eksik SGK Ayarları", 
                    "SGK XML dosyası oluşturmak için önce işyeri bilgilerini girmelisiniz.",
                    informative_text="Lütfen 'SGK Ayarları' bölümünden 'İşyeri SGK Sicil No' ve 'Aracı No' alanlarını doldurun.")
                return
            if not stajyer_listesi:
                self.show_themed_messagebox('warning', "Veri Yok", 
                    "Sistemde XML oluşturulacak stajyer öğrenci kaydı bulunamadı.",
                    informative_text="Lütfen önce 'Ekle' butonunu kullanarak stajyer öğrenci ekleyin.")
                return
            # Stajyerlerin verilerini kontrol et
            for stajyer in stajyer_listesi:
                if not stajyer.meslek_kodu or stajyer.meslek_kodu.strip() == "":
                    self.show_themed_messagebox('warning', "Eksik Veri", 
                        f"{stajyer.ad} {stajyer.soyad} için meslek kodu eksik!",
                        informative_text="Lütfen tüm stajyerlerin meslek kodunu girin.")
                    return
            # 4. XML oluştur (utils.create_sgk_xml fonksiyonunu kullan)
            import utils
            xml_content = utils.create_sgk_xml(ayarlar, stajyer_listesi, yil, ay)
            # 5. Dosyayı Kaydet
            default_filename = resource_path(f"SGK_EBildirge_{yil}_{ay:02d}.xml")
            save_path, _ = QFileDialog.getSaveFileName(
                self,
                "SGK XML Dosyasını Kaydet",
                default_filename,
                "XML Dosyaları (*.xml)"
            )
            if save_path:
                # XML'i ISO-8859-9 (Turkish) formatında kaydet
                with open(save_path, 'w', encoding='ISO-8859-9') as f:
                    f.write(xml_content)
                self.show_themed_messagebox('information', "Başarılı",
                    f"SGK XML dosyası başarıyla oluşturuldu.",
                    informative_text=f"Dosya: {save_path}")
        except ValueError as e:
            # Meslek kodu eksikliği gibi doğrulama hataları
            self.show_themed_messagebox('warning', "Veri Hatası", str(e))
        except Exception as e:
            # Diğer beklenmedik hatalar (dosya yazma izni vb.)
            self.show_themed_messagebox('critical', "XML Oluşturma Hatası", 
                "XML dosyası oluşturulurken beklenmedik bir hata oluştu:", 
                informative_text=str(e))
            import traceback
            traceback.print_exc()
    def _create_class_management_tab(self, title):
        """
        "Sınıflar" ana sekmesini (artık bir QTabWidget) oluşturur ve
        içine "Sınıf Listesi" ve "Öğrenci Aktarma" alt sekmelerini ekler.
        """
        class_tab_widget = QTabWidget()
        apply_styles_from_config(class_tab_widget, ['Kisitlamalar', 'SubTabWidget'], self.visual_settings)
        # Alt Sekme 1: Sınıf Listesi
        class_list_subtab = self._create_class_list_subtab(title)
        class_tab_widget.addTab(class_list_subtab, "Sınıf Listesi")
        # Alt Sekme 2: Öğrenci Aktarma
        student_import_subtab = self._create_student_import_subtab()
        class_tab_widget.addTab(student_import_subtab, "Öğrenci Aktarma (e-Okul)")
        return class_tab_widget
    def _create_class_list_subtab(self, title):
        tab = QWidget()
        layout = QVBoxLayout(tab)
        header_label = QLabel(f"Kayıtlı {title}")
        apply_styles_from_config(header_label, ['VeriYonetimi', 'HeaderLabel'], self.visual_settings)
        # --- SINIF LİSTESİ TABLOYA DÖNÜŞTÜRÜLDÜ ---
        list_widget = QTableWidget()
        list_widget.setColumnCount(5) # ID, Sınıf Adı, Seviye, Şube, Öğrenci
        list_widget.setHorizontalHeaderLabels(["ID", "Sınıf Adı", "Seviye", "Şube", "Mevcut"])
        list_widget.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        list_widget.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        list_widget.setSortingEnabled(True) # Sıralama Aktif
        list_widget.verticalHeader().setVisible(False)
        list_widget.horizontalHeader().setStretchLastSection(True)
        setattr(self, "class_list", list_widget)
        apply_styles_from_config(list_widget, ['VeriYonetimi', 'ListWidget'], self.visual_settings)
        list_widget.itemSelectionChanged.connect(self._load_students_for_selected_class)
        # Çift tıklama ile düzenleme fonksiyonunu bağla
        list_widget.itemChanged.connect(lambda item: self.on_cell_changed(item, "class"))
        buttons = QHBoxLayout()
        add_btn, edit_btn, del_btn, save_btn = QPushButton(), QPushButton(), QPushButton(), QPushButton()
        apply_styles_from_config(add_btn, ['VeriYonetimi', 'Buttons', 'AddButton'], self.visual_settings)
        apply_styles_from_config(edit_btn, ['VeriYonetimi', 'Buttons', 'EditButton'], self.visual_settings)
        apply_styles_from_config(del_btn, ['VeriYonetimi', 'Buttons', 'DeleteButton'], self.visual_settings)
        apply_styles_from_config(save_btn, ['VeriYonetimi', 'Buttons', 'SaveButton'], self.visual_settings)
        buttons.addWidget(add_btn); buttons.addWidget(edit_btn); buttons.addWidget(del_btn)
        buttons.addSpacing(10)
        buttons.addWidget(save_btn)
        buttons.addStretch()
        import_student_btn = QPushButton(" Öğrenci Aktar (Excel)")
        import_student_btn.setToolTip("Seçili sınıfa e-Okul'dan öğrenci listesi aktarır.")
        apply_styles_from_config(import_student_btn, {"base": "StandartButon.base", "renk_temasi": "Mavi", "icon": "fa5s.file-import"}, self.visual_settings)
        import_student_btn.clicked.connect(self._handle_import_for_selected_class)
        clear_student_btn = QPushButton(" Öğrencileri Sil")
        clear_student_btn.setToolTip("Seçili sınıfa ait TÜM öğrencileri siler.")
        apply_styles_from_config(clear_student_btn, {"base": "StandartButon.base", "renk_temasi": "Kirmizi", "icon": "fa5s.user-times"}, self.visual_settings)
        clear_student_btn.clicked.connect(self._handle_clear_for_selected_class)
        buttons.addWidget(import_student_btn)
        buttons.addWidget(clear_student_btn)
        self.class_save_btn = save_btn
        self.class_save_btn.clicked.connect(self._save_classes)
        save_btn.setDisabled(True)
        add_btn.clicked.connect(lambda: self.add_item("class"))
        edit_btn.clicked.connect(lambda: self.edit_item("class"))
        del_btn.clicked.connect(lambda: self.delete_item("class"))
        layout.addWidget(header_label)
        layout.addLayout(buttons)
        layout.addWidget(list_widget)
        return tab 
    def _create_student_import_subtab(self):
        """
        "Öğrenci Aktarma (e-Okul)" alt sekmesinin arayüzünü oluşturur.
        (GÜNCELLENDİ: Butonlar kaldırıldı, sadece talimat ve liste kaldı)
        """
        tab = QWidget()
        main_layout = QHBoxLayout(tab) 
        main_layout.setSpacing(20)
        # 1. Sol Taraf: Kontroller ve Bilgi
        left_layout = QVBoxLayout()
        # Talimat Metni
        info_label = QLabel(
            "<b>e-Okul'dan Öğrenci Nasıl Aktarılır?</b><br><br>"
            "1. Sol taraftaki '<b>Sınıf Listesi</b>' sekmesine tıklayın.<br>"
            "2. Öğrenci eklemek istediğiniz sınıfı (örn: '9/A') seçin.<br>"
            "3. '<b>Öğrenci Aktar (Excel)</b>' butonuna tıklayın.<br>"
            "4. e-Okul'dan o sınıf için indirdiğiniz Excel raporunu seçin.<br><br>"
            "<b>Rapor Formatı (ÖNEMLİ):</b><br>"
            "Seçtiğiniz Excel dosyası, görseldeki gibi '<b>Okul Numarası</b>' (veya 'Okul No') ve '<b>Adı Soyadı</b>' sütunlarını içermelidir.<br><br>"
            "<b>Eşleşme:</b><br>"
            "Sistem, seçtiğiniz sınıfla (örn: '9/A') Excel'deki öğrencileri otomatik olarak eşleştirir. Excel'de 'Sınıfı' sütunu aranmaz."
        )
        info_label.setWordWrap(True)
        info_label.setStyleSheet("color: black; background-color: #E0E9F5; padding: 10px; border-radius: 5px;")
        left_layout.addWidget(info_label)
        left_layout.addStretch()
        # 2. Sağ Taraf: Seçili Sınıfın Öğrenci Listesi
        right_layout = QVBoxLayout()
        self.student_list_header = QLabel("Lütfen 'Sınıf Listesi' sekmesinden bir sınıf seçin")
        apply_styles_from_config(self.student_list_header, ['VeriYonetimi', 'HeaderLabel'], self.visual_settings)
        self.student_list_table = QTableWidget()
        self.student_list_table.setColumnCount(2)
        self.student_list_table.setHorizontalHeaderLabels(["Okul No", "Adı Soyadı"])
        apply_styles_from_config(self.student_list_table, ['Atamalar', 'DerseOgretmenAtama', 'TableWidget'], self.visual_settings)
        self.student_list_table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        self.student_list_table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        right_layout.addWidget(self.student_list_header)
        right_layout.addWidget(self.student_list_table)
        main_layout.addLayout(left_layout, 2)
        main_layout.addLayout(right_layout, 3)
        return tab
    def _load_students_for_selected_class(self):
        """
        'Sınıf Listesi' sekmesinde seçilen sınıfın öğrencilerini
        'Öğrenci Aktarma' sekmesindeki tabloya yükler.
        """
        if not hasattr(self, 'class_list') or not hasattr(self, 'student_list_table'):
            return # Arayüz henüz hazır değil
        selected_item = self.class_list.currentItem()
        table = self.student_list_table
        if not selected_item:
            self.student_list_header.setText("Sınıf Seçiniz...")
            table.setRowCount(0)
            return
        class_id = selected_item.data(Qt.ItemDataRole.UserRole)
        class_name = selected_item.text().split("##")[0]
        # Veritabanından (Aşama 1'de eklediğimiz) öğrencileri çek
        students = database.get_students_by_class_id(class_id)
        self.student_list_header.setText(f"'{class_name}' Sınıfı Öğrenci Listesi ({len(students)} Öğrenci)")
        table.setRowCount(len(students))
        for row, student in enumerate(students):
            no_item = QTableWidgetItem(student.ogrenci_no)
            name_item = QTableWidgetItem(student.ad_soyad)
            table.setItem(row, 0, no_item)
            table.setItem(row, 1, name_item)
        table.resizeRowsToContents()
    def _handle_import_for_selected_class(self):
        """
        'Sınıf Listesi' sekmesindeki 'Öğrenci Aktar' butonunu yönetir.
        Seçili sınıfı bulur ve Excel ayrıştırıcıyı çağırır.
        """
        if not hasattr(self, 'class_list'): return
        selected_item = self.class_list.currentItem()
        if not selected_item:
            self.show_themed_messagebox('warning', "Sınıf Seçilmedi", "Lütfen önce 'Sınıf Listesi'nden öğrenci aktarmak istediğiniz sınıfı seçin.")
            return
        class_id = selected_item.data(Qt.ItemDataRole.UserRole)
        class_name = selected_item.text().split("##")[0]
        if class_id < 0:
            self.show_themed_messagebox('warning', "Sınıf Kaydedilmemiş",
                f"'{class_name}' sınıfı henüz veritabanına kaydedilmemiş.\n\n"
                "Lütfen önce 'Kaydet' butonuna basarak sınıf listesini kaydedin, ardından tekrar deneyin.")
            return
        # 1. Dosya seçme
        file_path, _ = QFileDialog.getOpenFileName(
            self,
            f"'{class_name}' Sınıfı İçin e-Okul Excel Raporunu Seçin",
            resource_path(""),
            "Excel Dosyaları (*.xlsx *.xls)"
        )
        if not file_path:
            return
        # 2. Yeni ayrıştırıcıyı çağır
        try:
            success, message = self._parse_student_excel_for_class(file_path, class_id, class_name)
            if success:
                self.show_themed_messagebox('information', "Aktarım Tamamlandı", message)
                self._load_students_for_selected_class() # Tabloyu yenile
            else:
                self.show_themed_messagebox('critical', "Aktarım Hatası", message)
        except ImportError:
             self.show_themed_messagebox('critical', "Eksik Kütüphane", "Excel dosyalarını okumak için 'openpyxl' kütüphanesi gereklidir.")
        except Exception as e:
            self.show_themed_messagebox('critical', "Excel Okuma Hatası", "Dosya okunurken beklenmedik bir hata oluştu:", informative_text=str(e))
            import traceback
            traceback.print_exc()
    def _parse_student_excel_for_class(self, file_path: str, class_id: int, class_name: str) -> Tuple[bool, str]:
        """
        (YENİ) Belirli bir sınıf için Excel'i okur.
        Artık 'Sınıfı' sütununu aramaz, sadece 'Okul No' ve 'Adı Soyadı' arar.
        """
        wb = openpyxl.load_workbook(file_path, data_only=True)
        ws = wb.active
        # Sütun Eşleştirme (Görseldeki formata göre güncellendi)
        header_map = {}
        # 'numarası' kelimesi 'Okul Numarası'nı, 'okul no' ise 'Okul No'yu yakalar
        headers_to_find = {'numarası': 'no', 'okul no': 'no', 'adı soyadı': 'ad'}
        for cell in ws[1]: # İlk satırı tara
            if cell.value:
                header_text = str(cell.value).strip().lower()
                for key, map_key in headers_to_find.items():
                    if key in header_text:
                        header_map[map_key] = cell.column - 1 # 0-indeksli
        if 'no' not in header_map or 'ad' not in header_map:
            return False, "Excel dosyasında 'Okul Numarası' (veya 'Okul No') ve 'Adı Soyadı' sütun başlıkları bulunamadı."
        # Veri Okuma
        students_to_add = [] # (ogrenci_no, ad_soyad, sinif_id)
        skipped_count = 0
        for row in ws.iter_rows(min_row=2, values_only=True):
            try:
                no = str(row[header_map['no']]).strip()
                ad = str(row[header_map['ad']]).strip()
                if not no or not ad:
                    continue 
                # Sınıf ID'si dışarıdan (parametre olarak) geldiği için
                # Excel'den 'Sınıfı' sütununu okumaya gerek kalmadı.
                students_to_add.append((no, ad, class_id))
            except Exception:
                skipped_count += 1
                continue
        if not students_to_add:
            return False, "Excel dosyasında geçerli öğrenci verisi bulunamadı."
        # Onay İste
        reply = self.show_themed_messagebox('question', "Onay",
            f"Excel'den {len(students_to_add)} öğrenci bulundu.\n\n"
            f"Bu işlem, SADECE '{class_name}' sınıfının mevcut öğrenci listesini SİLECEK ve bu yeni listeyi ekleyecektir.\n\n"
            f"Devam etmek istiyor musunuz?",
            buttons=QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            default_button=QMessageBox.StandardButton.No
        )
        if reply == QMessageBox.StandardButton.No:
            return False, "İşlem kullanıcı tarafından iptal edildi."
        # Önce SADECE o sınıfı sil, sonra yenileri ekle
        database.clear_students_for_class(class_id)
        added_count = database.add_student_batch(students_to_add)
        message = f"'{class_name}' sınıfı için aktarım tamamlandı.\n\n• {added_count} öğrenci eklendi."
        if skipped_count > 0:
            message += f"\n• {skipped_count} satır hatalı veri nedeniyle atlandı."
        return True, message
    def _get_egitim_ogretim_yili(self, tarih: date) -> str:
        """Verilen tarihe göre '2025-2026' formatında eğitim-öğretim yılını döndürür."""
        yil = tarih.year
        ay = tarih.month
        # Eylül (9. ay) veya sonrası ise
        if ay >= 9:
            return f"{yil}-{yil + 1}"
        # Eylül'den önce ise (Ocak-Ağustos)
        else:
            return f"{yil - 1}-{yil}"
    def _get_full_duty_title(self, selector, is_yurt=False) -> Tuple[str, str]:
        """
        (GÜNCELLENDİ - Kural #1 Haftalık/Aylık Başlık)
        1. Kurala göre tam başlığı ve (varsa) tarihi döndürür.
        (OKUL ADI 2025-2026 EĞİTİM ÖĞRETİM YILI [HAFTALIK/KASIM AYI] NÖBET ÇİZELGESİ, date)
        """
        okul_adi = self.visual_settings.get("OkulAdi", "OKUL ADI GİRİLMEDİ").upper()
        # 1. Tarihi ve Dönem Metnini Al
        tarih_obj = date.today()
        donem_metni = ""
        if is_yurt:
            yil = self.yurt_year_spinbox.value()
            ay = self.yurt_month_selector.currentData()
            ay_metni = self.yurt_month_selector.currentText().upper()
            if ay:
                tarih_obj = date(yil, ay, 1)
            donem_metni = f"{ay_metni} AYI"
        else:
            # Gündüz Nöbeti
            # Tarihi al (eğitim yılı hesaplaması için)
            selected_index = selector.currentData()
            if selected_index != -1 and self.duty_first_start_date:
                tarih_obj = self.duty_first_start_date + timedelta(weeks=selected_index)
            # Rotasyon modunu kontrol et (KURAL #2)
            is_weekly_rotation = "Haftalık" in self.duty_manager.current_rotation_mode
            if is_weekly_rotation:
                donem_metni = "HAFTALIK" # Sadece "HAFTALIK" yaz
            else:
                # Aylık mod: Combobox'tan dönemi al
                combo_text = selector.currentText()
                if " (Sınav Haftası)" in combo_text:
                    donem_metni = "SINAV HAFTASI"
                # "Ay" veya ay isimlerini (Ocak, Şubat vb.) içeren combobox metnini ara
                elif "Ay" in combo_text or any(ay_adi in combo_text for ay_adi in ["Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran", "Temmuz", "Ağustos", "Eylül", "Ekim", "Kasım", "Aralık"]):
                    # "Eylül 2025 (01/09/2025 - 26/09/2025)"
                    donem_metni = combo_text.split('(')[0].strip().upper() + " AYI"
        # 2. Eğitim Yılını Hesapla
        egitim_yili = self._get_egitim_ogretim_yili(tarih_obj)
        # 3. Başlığı Birleştir
        full_title = f"{okul_adi} {egitim_yili} EĞİTİM ÖĞRETİM YILI {donem_metni} NÖBET ÇİZELGESİ"
        return full_title, tarih_obj
    def add_centered_text(self, scene, text, rect, font, color=Qt.GlobalColor.black):
        """Metni bir QRectF'in ortasına hizalanmış olarak sahneye ekler."""
        text_item = scene.addText(text, font)
        text_item.setDefaultTextColor(color)
        text_rect = text_item.boundingRect()
        text_item.setPos(rect.left() + (rect.width() - text_rect.width()) / 2, rect.top() + (rect.height() - text_rect.height()) / 2)
        return text_item
    def add_wrapped_text(self, scene, text, rect, font, color=Qt.GlobalColor.black):
        """Metni bir QRectF içine kaydırarak (wrap) sahneye ekler."""
        text_item = scene.addText(text, font)
        text_item.setDefaultTextColor(color)
        text_item.setTextWidth(rect.width())
        text_item.setPos(rect.topLeft())
        return text_item
    def _handle_clear_for_selected_class(self):
        """'Sınıf Listesi' sekmesindeki 'Öğrencileri Sil' butonunu yönetir."""
        if not hasattr(self, 'class_list'): return
        selected_item = self.class_list.currentItem()
        if not selected_item:
            self.show_themed_messagebox('warning', "Sınıf Seçilmedi", "Lütfen önce 'Sınıf Listesi'nden öğrencilerini silmek istediğiniz sınıfı seçin.")
            return
        class_id = selected_item.data(Qt.ItemDataRole.UserRole)
        class_name = selected_item.text().split("##")[0]
        reply = self.show_themed_messagebox('question', "Önemli Onay",
            f"SADECE '{class_name}' sınıfına ait tüm öğrencileri ({self.student_list_table.rowCount()} kişi) silmek istediğinizden emin misiniz?\n\nBu işlem geri alınamaz!",
            buttons=QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            default_button=QMessageBox.StandardButton.No
        )
        if reply == QMessageBox.StandardButton.Yes:
            database.clear_students_for_class(class_id)
            self.show_themed_messagebox('information', "Başarılı", f"'{class_name}' sınıfının öğrencileri silindi.")
            self._load_students_for_selected_class() # Listeyi yenile
    def _export_class_schedule_to_excel(self):
        """(YENİ v2 - Formatlı) Sadece seçili olan sınıf programını Excel'e aktarır."""
        class_id = self.schedule_class_selector.currentData()
        if not class_id or class_id == -1:
            self.show_themed_messagebox('warning', "Uyarı", "Lütfen önce Excel'e aktarılacak bir sınıf seçin.")
            return
        # 1. Veri Toplama
        try:
            class_name_str = self.schedule_class_name_label.text().split(':')[-1].strip()
        except Exception as e:
            self.show_themed_messagebox('critical', "Veri Toplama Hatası", "Sınıf bilgileri alınamadı.", informative_text=str(e))
            return
        # 2. Dosya Yolu Seçme
        safe_class_name = class_name_str.replace("/", "-")
        default_filename = resource_path(f"Sınıf_Programı_{safe_class_name}.xlsx")
        save_path, _ = QFileDialog.getSaveFileName(self, "Excel Dosyasını Kaydet", default_filename, "Excel Dosyaları (*.xlsx)")
        if not save_path:
            return
        # 3. Excel'i Oluşturma (openpyxl)
        try:
            wb = Workbook()
            # Asıl işi yapan yardımcı fonksiyonu çağır
            self._generate_excel_sheet_for_class(wb, class_id)
            # Varsayılan "Sheet" sekmesini sil
            if "Sheet" in wb.sheetnames and len(wb.sheetnames) > 1:
                wb.remove(wb["Sheet"])
            # Kaydet
            wb.save(save_path)
            self.show_themed_messagebox('information', "Başarılı", "Sınıf programı başarıyla Excel'e aktarıldı.", informative_text=save_path)
        except Exception as e:
            self.show_themed_messagebox('critical', "Excel Aktarma Hatası", "Excel dosyası oluşturulurken beklenmedik bir hata oluştu:", informative_text=str(e))
            import traceback
            traceback.print_exc()
    # --- YENİ EKLEME: ÖĞRETMEN PROGRAMI EXCEL'E AKTARMA ---
    def _export_teacher_schedule_to_excel(self):
        """(YENİ v2 - Formatlı) Sadece seçili olan öğretmen programını Excel'e aktarır."""
        teacher_id = self.schedule_teacher_selector.currentData()
        if not teacher_id or teacher_id == -1:
            self.show_themed_messagebox('warning', "Uyarı", "Lütfen önce Excel'e aktarılacak bir öğretmen seçin.")
            return
        # 1. Veri Toplama
        try:
            teacher_name_str = self.schedule_teacher_name_label.text().split(':')[-1].strip()
        except Exception as e:
            self.show_themed_messagebox('critical', "Veri Toplama Hatası", "Öğretmen bilgileri alınamadı.", informative_text=str(e))
            return
        # 2. Dosya Yolu Seçme
        safe_teacher_name = teacher_name_str.replace(" ", "_")
        default_filename = resource_path(f"Öğretmen_Programı_{safe_teacher_name}.xlsx")
        save_path, _ = QFileDialog.getSaveFileName(self, "Excel Dosyasını Kaydet", default_filename, "Excel Dosyaları (*.xlsx)")
        if not save_path:
            return
        # 3. Excel'i Oluşturma
        try:
            wb = Workbook()
            # Asıl işi yapan yardımcı fonksiyonu çağır
            self._generate_excel_sheet_for_teacher(wb, teacher_id)
            # Varsayılan "Sheet" sekmesini sil
            if "Sheet" in wb.sheetnames and len(wb.sheetnames) > 1:
                wb.remove(wb["Sheet"])
            # Kaydet
            wb.save(save_path)
            self.show_themed_messagebox('information', "Başarılı", "Öğretmen programı başarıyla Excel'e aktarıldı.", informative_text=save_path)
        except Exception as e:
            self.show_themed_messagebox('critical', "Excel Aktarma Hatası", "Excel dosyası oluşturulurken beklenmedik bir hata oluştu:", informative_text=str(e))
            import traceback
            traceback.print_exc()
    def _generate_excel_sheet_for_class(self, wb: Workbook, class_id: int):
        """
        Verilen Workbook (wb) nesnesi içine, belirtilen class_id için 
        A4 formatına uygun bir program sayfası (sheet) oluşturur.
        (v2 - GUI Bağımsız Düzeltme)
        """
        # 1. Veri Toplama
        try:
            sinif_obj = self.classes_temp_map.get(class_id)
            if not sinif_obj:
                print(f"UYARI: ID {class_id} olan sınıf bulunamadı, atlanıyor.")
                return
            class_name_str = str(sinif_obj)
            teacher_name_str = database.get_guidance_teacher_for_class(class_id) or "[Belirtilmemiş]"
            date_str = date.today().strftime("%d/%m/%Y")
            # Program verisini _logic'ten al
            schedule_grid = self.scheduler_logic.solution_by_class_temp.get(class_id, {})
            # Başlık için Okul Adı ve Eğitim Yılı
            okul_adi = self.visual_settings.get("OkulAdi", "OKUL ADI").upper()
            egitim_yili = self._get_egitim_ogretim_yili(date.today())
            legend_data = self.get_legend_data_for_class(class_id)
            # DÜZELTME: len(period_data) yerine, eğer veri varsa 1 say.
            total_lessons = sum(1 for day_data in schedule_grid.values() for period_data in day_data.values() if period_data)
            yardimci_adi = self.class_sig_yardimci_selector.currentText()
            mudur_adi = self.class_sig_mudur_selector.currentText()
            if yardimci_adi == "[İdareci Seçiniz]": yardimci_adi = ""
            if mudur_adi == "[İdareci Seçiniz]": mudur_adi = ""
        except Exception as e:
            print(f"HATA: Sınıf {class_id} için Excel verisi hazırlanırken: {e}")
            return
        # 2. Sayfa (Sheet) Oluşturma ve Ayarlama
        safe_sheet_name = class_name_str.replace("/", "-").replace("\\", "-")[:31] # Excel sekme adı limiti
        ws = wb.create_sheet(title=safe_sheet_name)
        # Stil Tanımları
        title_font = Font(name='Calibri', size=14, bold=True)
        info_font = Font(name='Calibri', size=11, bold=True)
        header_font = Font(name='Calibri', size=10, bold=True)
        cell_font = Font(name='Calibri', size=9)
        legend_header_font = Font(name='Calibri', size=9, bold=True)
        legend_cell_font = Font(name='Calibri', size=8)
        signature_font = Font(name='Calibri', size=10)
        center_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
        left_align = Alignment(horizontal='left', vertical='top', wrap_text=True)
        right_align = Alignment(horizontal='right', vertical='center')
        thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
        # Sütun Genişlikleri ve Satır Yükseklikleri (Kural #1'e göre)
        col_count = self.num_schedule_periods + 1 # Günler + Periyotlar
        ws.column_dimensions['A'].width = 12 # Gün sütunu
        for c_idx in range(1, col_count):
            col_letter = openpyxl.utils.get_column_letter(c_idx + 1)
            ws.column_dimensions[col_letter].width = 15
        ws.row_dimensions[1].height = 25 # Başlık 1
        ws.row_dimensions[2].height = 20 # Başlık 2
        # Başlıklar
        col_letter = openpyxl.utils.get_column_letter(col_count)
        ws.merge_cells(f'A1:{col_letter}1')
        ws['A1'] = f"{okul_adi} {egitim_yili} EĞİTİM ÖĞRETİM YILI"
        ws['A1'].font = title_font
        ws['A1'].alignment = center_align
        ws.merge_cells(f'A2:{col_letter}2')
        ws['A2'] = f"HAFTALIK SINIF DERS PROGRAMI"
        ws['A2'].font = info_font
        ws['A2'].alignment = center_align
        # Bilgi Satırları
        ws.merge_cells('A4:C4')
        ws['A4'] = f"Sınıfın Adı : {class_name_str}"
        ws['A4'].font = info_font
        ws.merge_cells('A5:C5')
        ws['A5'] = f"Sınıf Rehber Öğretmeni : {teacher_name_str}"
        ws['A5'].font = info_font
        # Tarih bilgisi için son sütunları birleştir
        last_info_col_letter = openpyxl.utils.get_column_letter(max(4, col_count)) # En az D'ye kadar
        ws.merge_cells(f'D4:{last_info_col_letter}4')
        ws[f'D4'] = f"Tarih : {date_str}"
        ws[f'D4'].font = info_font
        ws[f'D4'].alignment = right_align
        # Tabloyu Kopyala
        table_start_row = 7
        # --- HATA DÜZELTMESİ (BAŞLIKLAR) ---
        # Başlıkları GUI'den değil, veri modelinden (self.period_times_list) al
        headers = ["GÜN"]
        for i in range(self.num_schedule_periods):
            try:
                start_time = self.period_times_list[i][0]
                end_time = self.period_times_list[i][1]
                header_text = f"{i+1}. Saat {start_time} {end_time}"
            except (IndexError, TypeError):
                header_text = f"{i+1}. Saat"
            headers.append(header_text)
        # --- DÜZELTME SONU ---
        ws.append(headers)
        ws.row_dimensions[table_start_row].height = 45 # Başlık satırı yüksekliği
        # Tablo verisini _logic'ten al
        # --- HATA DÜZELTMESİ (GÜN ADLARI) ---
        gunler_base = ["PZTS", "SALI", "ÇARŞ", "PERŞ", "CUMA", "CMTS", "PAZR"]
        gunler = gunler_base[:self.num_schedule_days]
        for day_idx in range(self.num_schedule_days):
            row_data = [gunler[day_idx]] # <<< DEĞİŞİKLİK: GUI'den değil, listeden al
            # --- DÜZELTME SONU ---
            for period_idx in range(self.num_schedule_periods):
                cell_content = schedule_grid.get(day_idx, {}).get(period_idx, [])
                if cell_content:
                    entries = cell_content if isinstance(cell_content, list) else [cell_content]
                    cell_texts = []
                    for entry in entries:
                        teacher_last_name = entry.teacher_name.split(' ')[-1] if entry.teacher_name else '???'
                        cell_texts.append(f"{entry.course_abbr} {teacher_last_name}")
                    row_data.append(" / ".join(cell_texts))
                else:
                    row_data.append("")
            ws.append(row_data)
        # Tabloyu Stille (Kural #1'e göre)
        for row in ws.iter_rows(min_row=table_start_row, max_row=table_start_row + self.num_schedule_days, min_col=1, max_col=col_count):
            is_header = row[0].row == table_start_row
            for c_idx, cell in enumerate(row):
                cell.border = thin_border
                cell.alignment = center_align
                if is_header:
                    cell.font = header_font
                else:
                    cell.font = cell_font
                    ws.row_dimensions[cell.row].height = 40 # Veri satırı yüksekliği
                if c_idx == 0: # Gün sütunu
                    cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
        # Toplam Ders ve Lejant
        legend_start_row = table_start_row + self.num_schedule_days + 2
        ws[f'A{legend_start_row}'] = f"TOPLAM DERS SAATİ: {total_lessons}"
        ws[f'A{legend_start_row}'].font = info_font
        legend_start_row += 2
        ws.append(["DERSİN ADI", "H.D.S.", "ÖĞRETMENİN ADI"])
        legend_header_row = legend_start_row
        for data in legend_data:
            ws.append([data["ders_bilgi"], data["hds"], data["ogretmenler"]])
        # Lejantı Stille
        for row in ws.iter_rows(min_row=legend_header_row, max_row=ws.max_row, min_col=1, max_col=3):
            is_header = row[0].row == legend_header_row
            for cell in row:
                cell.border = thin_border
                cell.font = legend_header_font if is_header else legend_cell_font
        ws.column_dimensions[ws.cell(row=legend_header_row, column=1).column_letter].width = 35
        ws.column_dimensions[ws.cell(row=legend_header_row, column=2).column_letter].width = 8
        ws.column_dimensions[ws.cell(row=legend_header_row, column=3).column_letter].width = 35
        # İmzalar
        sig_row = ws.max_row + 3
        ws[f'A{sig_row}'] = f"{yardimci_adi}\nMüdür Yardımcısı"
        ws[f'A{sig_row}'].font = signature_font
        ws[f'A{sig_row}'].alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        ws[f'C{sig_row}'] = f"{mudur_adi}\nOkul Müdürü"
        ws[f'C{sig_row}'].font = signature_font
        ws[f'C{sig_row}'].alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    def _generate_excel_sheet_for_teacher(self, wb: Workbook, teacher_id: int):
        """
        Verilen Workbook (wb) nesnesi içine, belirtilen teacher_id için 
        A4 formatına uygun bir program sayfası (sheet) oluşturur.
        (v3 - Toplam Ders Sayısı Düzeltmesi)
        """
        # 1. Veri Toplama
        try:
            teacher_obj = self.teachers_temp_map.get(teacher_id)
            if not teacher_obj:
                print(f"UYARI: ID {teacher_id} olan öğretmen bulunamadı, atlanıyor.")
                return
            teacher_name_str = teacher_obj.ad_soyad
            guidance_str = database.get_guidance_class_for_teacher(teacher_id) or "[Yok]"
            date_str = date.today().strftime("%d/%m/%Y")
            duty_str = "[Belirlenecek]" # Nöbet bilgisi (placeholder)
            schedule_grid = self.scheduler_logic.solution_by_teacher_temp.get(teacher_id, {})
            # --- HATA DÜZELTMESİ (BOŞ EXCEL) ---
            # Hata: len(period_data) 'ScheduleEntry' nesnesi üzerinde çağrılamaz.
            # Düzeltme: Her günün sözlüğündeki (day_data) öğe sayısını (ders sayısını) topla.
            total_lessons = sum(len(day_data) for day_data in schedule_grid.values())
            # --- DÜZELTME SONU ---
            total_lessons_str = f"TOPLAM DERS SAYISI : {total_lessons}"
            okul_adi = self.visual_settings.get("OkulAdi", "OKUL ADI").upper()
            egitim_yili = self._get_egitim_ogretim_yili(date.today())
            yardimci_adi = self.teacher_sig_yardimci_selector.currentText()
            mudur_adi = self.teacher_sig_mudur_selector.currentText()
            if yardimci_adi == "[İdareci Seçiniz]": yardimci_adi = ""
            if mudur_adi == "[İdareci Seçiniz]": mudur_adi = ""
        except Exception as e:
            print(f"HATA: Öğretmen {teacher_id} için Excel verisi hazırlanırken: {e}")
            import traceback
            traceback.print_exc() # Hatanın nedenini terminale yazdır
            return
        # 2. Sayfa (Sheet) Oluşturma ve Ayarlama
        safe_sheet_name = teacher_name_str.replace(" ", "_")[:31]
        ws = wb.create_sheet(title=safe_sheet_name)
        # Stil Tanımları
        title_font = Font(name='Calibri', size=14, bold=True)
        info_font = Font(name='Calibri', size=11, bold=True)
        header_font = Font(name='Calibri', size=10, bold=True)
        cell_font = Font(name='Calibri', size=9)
        signature_font = Font(name='Calibri', size=10)
        center_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
        left_align = Alignment(horizontal='left', vertical='top', wrap_text=True)
        right_align = Alignment(horizontal='right', vertical='center')
        thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
        # Sütun Genişlikleri ve Satır Yükseklikleri
        col_count = self.num_schedule_periods + 1
        ws.column_dimensions['A'].width = 12
        for c_idx in range(1, col_count):
            col_letter = openpyxl.utils.get_column_letter(c_idx + 1)
            ws.column_dimensions[col_letter].width = 15
        ws.row_dimensions[1].height = 25
        ws.row_dimensions[2].height = 20
        # Başlıklar
        col_letter = openpyxl.utils.get_column_letter(col_count)
        ws.merge_cells(f'A1:{col_letter}1')
        ws['A1'] = f"{okul_adi} {egitim_yili} EĞİTİM ÖĞRETİM YILI"
        ws['A1'].font = title_font
        ws['A1'].alignment = center_align
        ws.merge_cells(f'A2:{col_letter}2')
        ws['A2'] = f"HAFTALIK ÖĞRETMEN DERS PROGRAMI"
        ws['A2'].font = info_font
        ws['A2'].alignment = center_align
        # Bilgi Satırları
        ws.merge_cells('A4:C4')
        ws['A4'] = f"Adı Soyadı : {teacher_name_str}"
        ws['A4'].font = info_font
        ws.merge_cells('A5:C5')
        ws['A5'] = f"Sınıf Rehber Öğrt. : {guidance_str}"
        ws['A5'].font = info_font
        last_info_col_letter = openpyxl.utils.get_column_letter(max(4, col_count))
        ws.merge_cells(f'D4:{last_info_col_letter}4')
        ws[f'D4'] = f"Tarih : {date_str}"
        ws[f'D4'].font = info_font
        ws[f'D4'].alignment = right_align
        ws.merge_cells(f'D5:{last_info_col_letter}5')
        ws[f'D5'] = f"Nöbet Günü : {duty_str}"
        ws[f'D5'].font = info_font
        ws[f'D5'].alignment = right_align
        # Tabloyu Kopyala
        table_start_row = 7
        # --- HATA DÜZELTMESİ (BAŞLIKLAR) ---
        headers = ["GÜN"]
        for i in range(self.num_schedule_periods):
            try:
                start_time = self.period_times_list[i][0]
                end_time = self.period_times_list[i][1]
                header_text = f"{i+1}. Saat {start_time} {end_time}"
            except (IndexError, TypeError):
                header_text = f"{i+1}. Saat"
            headers.append(header_text)
        # --- DÜZELTME SONU ---
        ws.append(headers)
        ws.row_dimensions[table_start_row].height = 45
        # Tablo verisini _logic'ten al
        # --- HATA DÜZELTMESİ (GÜN ADLARI) ---
        gunler_base = ["PZTS", "SALI", "ÇARŞ", "PERŞ", "CUMA", "CMTS", "PAZR"]
        gunler = gunler_base[:self.num_schedule_days]
        for day_idx in range(self.num_schedule_days):
            row_data = [gunler[day_idx]] # <<< DEĞİŞİKLİK: GUI'den değil, listeden al
            # --- DÜZELTME SONU ---
            for period_idx in range(self.num_schedule_periods):
                entry = schedule_grid.get(day_idx, {}).get(period_idx)
                if entry and isinstance(entry, ScheduleEntry):
                    row_data.append(f"{entry.class_name}\n{entry.course_abbr}")
                else:
                    row_data.append("")
            ws.append(row_data)
        # Tabloyu Stille
        for row in ws.iter_rows(min_row=table_start_row, max_row=table_start_row + self.num_schedule_days, min_col=1, max_col=col_count):
            is_header = row[0].row == table_start_row
            for c_idx, cell in enumerate(row):
                cell.border = thin_border
                cell.alignment = center_align
                if is_header:
                    cell.font = header_font
                else:
                    cell.font = cell_font
                    ws.row_dimensions[cell.row].height = 40
                if c_idx == 0:
                    cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
        # Toplam Ders Sayısı
        total_row = table_start_row + self.num_schedule_days + 2
        ws[f'A{total_row}'] = total_lessons_str
        ws[f'A{total_row}'].font = info_font
        # İmzalar
        sig_row = total_row + 3
        ws[f'A{sig_row}'] = f"{yardimci_adi}\nMüdür Yardımcısı"
        ws[f'A{sig_row}'].font = signature_font
        ws[f'A{sig_row}'].alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        ws[f'C{sig_row}'] = f"{mudur_adi}\nOkul Müdürü"
        ws[f'C{sig_row}'].font = signature_font
        ws[f'C{sig_row}'].alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    #  TÜM SINIFLARI EXCELE AKTAR ---
    def _export_ALL_class_schedules_to_excel(self):
        """(YENİ v2) Tüm sınıfların programlarını TEK BİR EXCEL dosyasına, ayrı sekmeler olarak aktarır."""
        all_class_ids = sorted(list(self.classes_temp_map.keys()))
        if not all_class_ids:
            self.show_themed_messagebox('warning', "Uyarı", "Sistemde kayıtlı sınıf bulunamadı.")
            return
        # 1. Kaydedilecek TEK bir dosya adı seçtir
        default_filename = resource_path(f"Tum_Sinif_Programlari_{self.current_username}.xlsx")
        save_path, _ = QFileDialog.getSaveFileName(
            self,
            "Tüm Sınıf Programlarını Kaydet",
            default_filename,
            "Excel Dosyaları (*.xlsx)"
        )
        if not save_path:
            return
        print(f"{len(all_class_ids)} adet sınıf programı {save_path} dosyasına aktarılıyor...")
        try:
            # 2. TEK bir Workbook oluştur
            wb = Workbook()
            # 3. Her sınıf için döngüye gir ve sayfayı o workbook'a ekle
            for class_id in all_class_ids:
                self._generate_excel_sheet_for_class(wb, class_id)
            # 4. Varsayılan "Sheet" sekmesini sil
            if "Sheet" in wb.sheetnames and len(wb.sheetnames) > 1:
                wb.remove(wb["Sheet"])
            # 5. Workbook'u kaydet
            wb.save(save_path)
            self.show_themed_messagebox('information', "Toplu Aktarım Başarılı", f"{len(all_class_ids)} adet sınıf programı seçilen tek dosyaya başarıyla aktarıldı.", informative_text=save_path)
        except Exception as e:
            self.show_themed_messagebox('critical', "Toplu Aktarım Hatası", "Excel dosyaları oluşturulurken beklenmedik bir hata oluştu:", informative_text=str(e))
            import traceback
            traceback.print_exc()
    # TÜM ÖĞRETMENLERİ EXCELE AKTAR ---
    def _export_ALL_teacher_schedules_to_excel(self):
        """(YENİ v3 - Düzeltildi) Tüm öğretmenlerin programlarını TEK BİR EXCEL dosyasına, ayrı sekmeler olarak aktarır."""
        # Sadece programı oluşturulmuş öğretmenlerin ID'lerini al
        all_teacher_ids = sorted(list(self.scheduler_logic.solution_by_teacher_temp.keys()))
        if not all_teacher_ids:
            self.show_themed_messagebox('warning', "Uyarı", "Sistemde oluşturulmuş bir öğretmen programı bulunamadı.") # Mesaj güncellendi
            return
        # 1. Kaydedilecek TEK bir dosya adı seçtir
        default_filename = resource_path(f"Tum_Ogretmen_Programlari_{self.current_username}.xlsx")
        save_path, _ = QFileDialog.getSaveFileName(
            self,
            "Tüm Öğretmen Programlarını Kaydet",
            default_filename,
            "Excel Dosyaları (*.xlsx)"
        )
        if not save_path:
            return
        print(f"{len(all_teacher_ids)} adet öğretmen programı {save_path} dosyasına aktarılıyor...")
        try:
            # 2. TEK bir Workbook oluştur
            wb = Workbook()
            # 3. Her öğretmen için döngüye gir ve sayfayı o workbook'a ekle
            for teacher_id in all_teacher_ids:
                self._generate_excel_sheet_for_teacher(wb, teacher_id)
            # 4. Varsayılan "Sheet" sekmesini sil
            if "Sheet" in wb.sheetnames and len(wb.sheetnames) > 1:
                wb.remove(wb["Sheet"])
            # 5. Workbook'u kaydet
            wb.save(save_path)
            self.show_themed_messagebox('information', "Toplu Aktarım Başarılı", f"{len(all_teacher_ids)} adet öğretmen programı seçilen tek dosyaya başarıyla aktarıldı.", informative_text=save_path)
        except Exception as e:
            self.show_themed_messagebox('critical', "Toplu Aktarım Hatası", "Excel dosyaları oluşturulurken beklenmedik bir hata oluştu:", informative_text=str(e))
            import traceback
            traceback.print_exc()
# ... MainWindow sınıfının bittiği yer ...
# BU BLOK DOSYANIN EN SONUNDA OLMALI
if __name__ == '__main__':
    #database.init_db()
    app = QApplication(sys.argv)
    # --- YENİ EKLENEN LİSANS KONTROLÜ ---
    if not check_license(app):
        sys.exit(1) # Lisans kontrolü başarısız, programı hemen kapat
    # --- LİSANS KONTROLÜ SONU ---
    font_path = resource_path("fonts/Imbue-Regular.ttf") # <<< Font dosyanızın adı farklıysa değiştirin
    font_id = QFontDatabase.addApplicationFont(font_path)
    if font_id == -1:
        print(f"UYARI: Font yüklenemedi: {font_path}")
    else:
        loaded_font_families = QFontDatabase.applicationFontFamilies(font_id)
    # Doğrudan MainWindow'u oluştur
    main_window_instance = MainWindow()
    # Eğer başlangıçta kullanıcı verileri yüklenemediyse (_load_users_data içinde hata oluştuysa),
    # pencereyi göstermeden çık. Hata mesajı zaten _load_users_data içinde gösterildi.
    if not main_window_instance.users_data:
        sys.exit(1) # Hata kodu ile çık
    # MainWindow'u göster (Başlangıçta giriş paneli görünecek)
    # main_window_instance.showMaximized()
    main_window_instance.show()
    # /// ---- GİRİŞİ GEÇİCİ ATLAMAK İÇİN EKLENDİ ---- ///
    #main_window_instance.is_logged_in = True
    #main_window_instance.current_username = "admin" # Yönetici özelliklerini test etmek için
    #main_window_instance.login_panel.hide()
    #main_window_instance.icon_container_widget.setVisible(True)
    #main_window_instance._update_admin_features_visibility()
    # /// ---- GEÇİCİ KOD SONU ---- ///    
    # Uygulama olay döngüsünü başlat
    sys.exit(app.exec())