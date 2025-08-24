# -*- coding: utf-8 -*-
"""
Subscription Notifier v4 (Arabic, Windows 10+)
- GUI: ttkbootstrap
- Multiple reminders (7/3/1/custom)
- Checkbox column for multi-select
- Test notification button
- Export/Import: CSV + Excel ONLY (Arabic headers)
- Date picker dialog
- NEW: Advanced notification system with severe reminders
- NEW: Time-based notifications (10 AM - 8 PM)
- NEW: Mandatory weekly reminders (every 3 hours)
- NEW: Severe daily reminders (every 2 hours)
- NEW: Severe warning screen for all notifications
- NEW: Sound effects for all notifications
- NEW: System tray icon with days remaining
- NEW: Run in background mode
- NEW: Auto-start with Windows
- NEW: Subscription number column
- NEW: Service provider column
- IMPROVED: Error handling throughout the application
- IMPROVED: Full-screen severe warning dialog
- IMPROVED: Sound management with fallbacks
- IMPROVED: System tray icon visibility
- IMPROVED: Terminal window handling
"""
import os, json, csv, time, threading, datetime as dt, uuid, shutil, logging, sys
from dataclasses import dataclass, asdict, field
from typing import List, Optional, Dict
import tkinter as tk
from tkinter import filedialog
import ttkbootstrap as tb
from ttkbootstrap.constants import *
from ttkbootstrap.dialogs import Messagebox, Querybox
from ttkbootstrap.widgets import DateEntry

# إعداد تسجيل الأخطاء
logging.basicConfig(
    filename='app_errors.log',
    level=logging.ERROR,
    format='%(asctime)s - %(levelname)s - %(message)s'
)

# استيراد المكتبات الجديدة
try:
    import pystray
    from PIL import Image, ImageDraw, ImageFont
    HAS_PYSTRAY = True
except ImportError:
    HAS_PYSTRAY = False
    logging.error("مكتبة pystray غير متوفرة")

try:
    import win32com.client
    HAS_WIN32COM = True
except ImportError:
    HAS_WIN32COM = False
    logging.error("مكتبة win32com غير متوفرة")

try:
    from win10toast import ToastNotifier
except ImportError:
    ToastNotifier = None
except Exception as e:
    logging.error(f"خطأ في تحميل win10toast: {e}")
    ToastNotifier = None

try:
    import winsound
    HAS_WINSOUND = True
except ImportError:
    HAS_WINSOUND = False
    try:
        import pygame
        pygame.mixer.init()
        HAS_PYGAME = True
    except ImportError:
        HAS_PYGAME = False
        logging.error("لم يتم العثور على مكتبة الصوت winsound أو pygame")
try:
    from openpyxl import Workbook, load_workbook
except Exception:
    Workbook = None
    load_workbook = None
    logging.error("لم يتم العثور على مكتبة openpyxl")

from dateutil.relativedelta import relativedelta

APP_DIR = os.path.dirname(__file__)
DATA_FILE = os.path.join(APP_DIR, "subscriptions.json")
BACKUP_DIR = os.path.join(APP_DIR, "backups")
CATEGORIES_FILE = os.path.join(APP_DIR, "categories.json")
SOUNDS_DIR = os.path.join(APP_DIR, "sounds")

# Create sounds directory if it doesn't exist
os.makedirs(SOUNDS_DIR, exist_ok=True)

# متغير عام للتأكد من وجود نسخة واحدة فقط من التطبيق
APP_INSTANCE = None

def gen_uuid() -> str:
    import uuid
    return str(uuid.uuid4())

class SystemTrayIcon:
    def __init__(self, app):
        self.app = app
        self.icon = None
        self.running = False
        self.update_event = threading.Event()
        
    def create_icon(self):
        """إنشاء أيقونة النظام"""
        try:
            # إنشاء صورة الأيقونة
            image = Image.new('RGB', (64, 64), color=(0, 120, 212))
            draw = ImageDraw.Draw(image)
            
            # رسم أيقونة التقويم
            draw.rectangle([10, 10, 54, 54], outline=(255, 255, 255), width=2)
            draw.line([10, 25, 54, 25], fill=(255, 255, 255), width=2)
            draw.line([32, 10, 32, 25], fill=(255, 255, 255), width=2)
            
            # إضافة النص
            try:
                font = ImageFont.truetype("arial.ttf", 12)
            except:
                font = ImageFont.load_default()
            
            days_remaining = self.get_days_remaining()
            text = str(days_remaining) if days_remaining is not None else "—"
            text_width = draw.textlength(text, font=font)
            draw.text((32 - text_width/2, 35), text, fill=(255, 255, 255), font=font)
            
            # إنشاء القائمة
            menu = pystray.Menu(
                pystray.MenuItem("فتح التطبيق", self.show_app),
                pystray.MenuItem("إخفاء التطبيق", self.hide_app, default=True, visible=False),
                pystray.MenuItem("تحديث", self.update_icon, enabled=False),
                pystray.Menu.SEPARATOR,
                pystray.MenuItem("اختبار تنبيه", self.test_notification),
                pystray.MenuItem("إضافة اشتراك", self.add_subscription),
                pystray.Menu.SEPARATOR,
                pystray.MenuItem("تشغيل مع ويندوز", self.toggle_autostart, checked=self.is_autostart_enabled()),
                pystray.Menu.SEPARATOR,
                pystray.MenuItem("خروج", self.quit)
            )
            
            # إنشاء الأيقونة
            self.icon = pystray.Icon(
                "subscription_notifier",
                image,
                "مدير الاشتراكات",
                menu
            )
            
            return True
        except Exception as e:
            logging.error(f"خطأ في إنشاء أيقونة النظام: {e}")
            return False
    
    def get_days_remaining(self):
        """الحصول على عدد الأيام المتبقية لأقرب اشتراك"""
        try:
            if not self.app.subscriptions:
                return None
                
            now = dt.date.today()
            min_days = None
            
            for sub in self.app.subscriptions:
                due_date = sub.due_dt
                if due_date >= now:
                    days_left = (due_date - now).days
                    if min_days is None or days_left < min_days:
                        min_days = days_left
            
            return min_days
        except Exception as e:
            logging.error(f"خطأ في حساب الأيام المتبقية: {e}")
            return None
    
    def update_icon(self):
        """تحديث الأيقونة والنص"""
        try:
            if not self.icon or not self.running:
                return
                
            # الحصول على عدد الأيام المتبقية
            days_remaining = self.get_days_remaining()
            
            # إنشاء صورة جديدة
            image = Image.new('RGB', (64, 64), color=(0, 120, 212))
            draw = ImageDraw.Draw(image)
            
            # رسم أيقونة التقويم
            draw.rectangle([10, 10, 54, 54], outline=(255, 255, 255), width=2)
            draw.line([10, 25, 54, 25], fill=(255, 255, 255), width=2)
            draw.line([32, 10, 32, 25], fill=(255, 255, 255), width=2)
            
            # إضافة النص
            try:
                font = ImageFont.truetype("arial.ttf", 12)
            except:
                font = ImageFont.load_default()
            
            text = str(days_remaining) if days_remaining is not None else "—"
            text_width = draw.textlength(text, font=font)
            draw.text((32 - text_width/2, 35), text, fill=(255, 255, 255), font=font)
            
            # تحديث الأيقونة
            self.icon.icon = image
            
            # تحديث التلميح
            tooltip_text = "مدير الاشتراكات"
            if days_remaining is not None:
                if days_remaining == 0:
                    tooltip_text += "\nالاشتراك مستحق اليوم!"
                elif days_remaining == 1:
                    tooltip_text += "\nمتبقي يوم واحد للتجديد"
                else:
                    tooltip_text += f"\nمتبقي {days_remaining} أيام للتجديد"
            else:
                tooltip_text += "\nلا توجد اشتراكات قادمة"
            
            self.icon.title = tooltip_text
            
        except Exception as e:
            logging.error(f"خطأ في تحديث الأيقونة: {e}")
    
    def run(self):
        """تشغيل أيقونة النظام"""
        try:
            if not HAS_PYSTRAY:
                return
                
            if self.create_icon():
                self.running = True
                # بدء خيط تحديث الأيقونة
                update_thread = threading.Thread(target=self._update_loop, daemon=True)
                update_thread.start()
                
                self.icon.run()
        except Exception as e:
            logging.error(f"خطأ في تشغيل أيقونة النظام: {e}")
    
    def _update_loop(self):
        """حلقة تحديث الأيقونة"""
        while self.running:
            try:
                self.update_event.wait(60)  # انتظر دقيقة أو حتى يتم إشعار التحديث
                self.update_event.clear()
                if self.running:
                    self.update_icon()
            except Exception as e:
                logging.error(f"خطأ في حلقة تحديث الأيقونة: {e}")
    
    def stop(self):
        """إيقاف أيقونة النظام"""
        try:
            if self.icon and self.running:
                self.running = False
                self.update_event.set()  # إيقاظ خيط التحديث
                self.icon.stop()
        except Exception as e:
            logging.error(f"خطأ في إيقاف أيقونة النظام: {e}")
    
    def show_app(self, icon=None, item=None):
        """إظهار التطبيق"""
        try:
            self.app.deiconify()
            self.app.lift()
            self.app.attributes('-topmost', True)
            self.app.after_idle(lambda: self.app.attributes('-topmost', False))
            
            # تحديث القائمة
            if self.icon:
                self.icon.menu.items[1].visible = False  # إخفاء "إخفاء التطبيق"
                self.icon.menu.items[0].visible = True   # إظهار "فتح التطبيق"
        except Exception as e:
            logging.error(f"خطأ في إظهار التطبيق: {e}")
    
    def hide_app(self, icon=None, item=None):
        """إخفاء التطبيق"""
        try:
            self.app.withdraw()
            
            # تحديث القائمة
            if self.icon:
                self.icon.menu.items[1].visible = True   # إظهار "إخفاء التطبيق"
                self.icon.menu.items[0].visible = False  # إخفاء "فتح التطبيق"
        except Exception as e:
            logging.error(f"خطأ في إخفاء التطبيق: {e}")
    
    def test_notification(self, icon=None, item=None):
        """اختبار الإشعار"""
        try:
            self.app._test_notification()
        except Exception as e:
            logging.error(f"خطأ في اختبار الإشعار: {e}")
    
    def add_subscription(self, icon=None, item=None):
        """إضافة اشتراك جديد"""
        try:
            self.show_app()
            # مسح الحقول لإضافة اشتراك جديد
            self.app.name_var.set("")
            self.app.subscription_number_var.set("")
            self.app.service_provider_var.set("")
            self.app.amount_var.set("0.0")
            self.app.date_entry.entry.delete(0, tk.END)
            tomorrow = dt.date.today() + dt.timedelta(days=1)
            self.app.date_entry.entry.insert(0, tomorrow.strftime("%Y-%m-%d"))
        except Exception as e:
            logging.error(f"خطأ في إضافة اشتراك جديد: {e}")
    
    def toggle_autostart(self, icon=None, item=None):
        """تبديل التشغيل التلقائي مع ويندوز"""
        try:
            if not HAS_WIN32COM:
                Messagebox.show_warning("مكتبة win32com غير متوفرة", "تنبيه")
                return
                
            shell = win32com.client.Dispatch("WScript.Shell")
            startup_path = shell.SpecialFolders("Startup")
            shortcut_path = os.path.join(startup_path, "مدير الاشتراكات.lnk")
            
            if os.path.exists(shortcut_path):
                os.remove(shortcut_path)
                item.checked = False
                Messagebox.show_info("تم إيقاف التشغيل التلقائي", "تم")
            else:
                # إنشاء اختصار
                shortcut = shell.CreateShortCut(shortcut_path)
                shortcut.Targetpath = sys.executable
                shortcut.Arguments = f'"{os.path.abspath(__file__)}"'
                shortcut.WorkingDirectory = os.path.dirname(os.path.abspath(__file__))
                shortcut.IconLocation = sys.executable + ", 0"
                shortcut.save()
                item.checked = True
                Messagebox.show_info("تم تفعيل التشغيل التلقائي", "تم")
        except Exception as e:
            logging.error(f"خطأ في تبديل التشغيل التلقائي: {e}")
            Messagebox.show_error(f"حدث خطأ: {e}", "خطأ")
    
    def is_autostart_enabled(self):
        """التحقق مما إذا كان التشغيل التلقائي مفعل"""
        try:
            if not HAS_WIN32COM:
                return False
                
            shell = win32com.client.Dispatch("WScript.Shell")
            startup_path = shell.SpecialFolders("Startup")
            shortcut_path = os.path.join(startup_path, "مدير الاشتراكات.lnk")
            return os.path.exists(shortcut_path)
        except Exception as e:
            logging.error(f"خطأ في التحقق من التشغيل التلقائي: {e}")
            return False
    
    def quit(self, icon=None, item=None):
        """خروج من التطبيق"""
        try:
            self.app._on_close()
        except Exception as e:
            logging.error(f"خطأ في الخروج: {e}")

class SoundManager:
    def __init__(self):
        self.sounds = {
            'normal': os.path.join(SOUNDS_DIR, 'normal.wav'),
            'weekly': os.path.join(SOUNDS_DIR, 'weekly.wav'),
            'daily': os.path.join(SOUNDS_DIR, 'daily.wav'),
            'severe': os.path.join(SOUNDS_DIR, 'severe.wav'),
            'renewed': os.path.join(SOUNDS_DIR, 'renewed.wav')
        }
        self._create_default_sounds()
    
    def _create_default_sounds(self):
        """Create default sound files if they don't exist"""
        if not HAS_WINSOUND and not HAS_PYGAME:
            return
            
        # Create simple beep sounds if files don't exist
        for sound_name, sound_path in self.sounds.items():
            if not os.path.exists(sound_path):
                self._create_beep_sound(sound_path, sound_name)
    
    def _create_beep_sound(self, path, sound_type):
        """Create a simple beep sound file"""
        try:
            if HAS_WINSOUND:
                # For Windows, create a simple beep
                frequencies = {
                    'normal': 800,
                    'weekly': 1000,
                    'daily': 1200,
                    'severe': 1500,
                    'renewed': 600
                }
                duration = 200  # milliseconds
                winsound.Beep(frequencies.get(sound_type, 800), duration)
            elif HAS_PYGAME:
                # For other systems, create a simple sine wave
                try:
                    import numpy as np
                    sample_rate = 22050
                    duration = 0.5
                    frequencies = {
                        'normal': 800,
                        'weekly': 1000,
                        'daily': 1200,
                        'severe': 1500,
                        'renewed': 600
                    }
                    t = np.linspace(0, duration, int(sample_rate * duration))
                    frequency = frequencies.get(sound_type, 800)
                    wave = np.sin(2 * np.pi * frequency * t) * 0.3
                    wave = (wave * 32767).astype(np.int16)
                    pygame.sndarray.make_sound(wave).play()
                except ImportError:
                    logging.error("مكتبة numpy غير متوفرة")
        except Exception as e:
            logging.error(f"Could not create sound: {e}")
    
    def play(self, sound_type):
        """Play a sound effect"""
        try:
            if HAS_WINSOUND:
                # Play system beep with different frequencies
                frequencies = {
                    'normal': 800,
                    'weekly': 1000,
                    'daily': 1200,
                    'severe': 1500,
                    'renewed': 600
                }
                winsound.Beep(frequencies.get(sound_type, 800), 300)
            elif HAS_PYGAME:
                # Play sound file if it exists, otherwise use beep
                sound_path = self.sounds.get(sound_type)
                if os.path.exists(sound_path):
                    pygame.mixer.Sound(sound_path).play()
                else:
                    self._create_beep_sound(sound_path, sound_type)
            else:
                # Fallback: print sound notification
                print(f"[SOUND {sound_type.upper()}]")
        except Exception as e:
            logging.error(f"Could not play sound: {e}")

@dataclass
class Subscription:
    id: str
    name: str
    subscription_number: str = ""  # NEW: رقم الاشتراك
    service_provider: str = ""  # NEW: مورد الخدمة
    due_date: str  # ISO date only (YYYY-MM-DD)
    recurrence: str = "none"  # none, monthly, yearly
    severe_mode: bool = False
    remind_days: List[int] = field(default_factory=lambda: [3])
    pre_sent: Dict[str, List[int]] = field(default_factory=dict)
    due_sent_for: Optional[str] = None
    created_at: str = field(default_factory=lambda: dt.datetime.now().isoformat(timespec="seconds"))
    
    # NEW FIELDS
    amount: float = 0.0
    currency: str = "SAR"  # SAR, USD
    category: str = "general"
    notification_sound: bool = True
    notification_email: str = ""
    
    # NEW: Severe reminder fields
    severe_reminder_active: bool = False
    severe_reminder_count: int = 0
    severe_reminder_delay: int = 0  # minutes
    severe_reminder_next_time: Optional[str] = None  # ISO datetime

    @property
    def due_dt(self) -> dt.date:
        return dt.date.fromisoformat(self.due_date)

    def next_cycle(self) -> Optional[str]:
        cur = self.due_dt
        if self.recurrence == "monthly":
            nxt = cur + relativedelta(months=+1)
        elif self.recurrence == "yearly":
            nxt = cur + relativedelta(years=+1)
        else:
            return None
        return nxt.isoformat()
    
    def formatted_amount(self) -> str:
        symbol = "ر.س" if self.currency == "SAR" else "$"
        return f"{self.amount:.2f} {symbol}"

class NotificationDialog(tb.Toplevel):
    def __init__(self, master, subscription, notification_type="normal"):
        super().__init__(master)
        
        try:
            # Set title based on notification type
            titles = {
                "normal": "تذكير بالتجديد",
                "weekly": "⚠️ تنبيه أسبوعي",
                "daily": "⚠️ تنبيه يومي",
                "severe": "⚠️ تحذير شديد ⚠️"
            }
            self.title(titles.get(notification_type, "تذكير"))
            
            # For severe notifications, make it full screen
            if notification_type == "severe":
                self.attributes('-fullscreen', True)
                self.overrideredirect(True)
                self.attributes('-topmost', True)
                self.configure(bg='black')
                self.config(cursor="none")
            else:
                self.geometry("700x500")
                self.resizable(False, False)
            
            self.transient(master)
            self.grab_set()
            
            self.subscription = subscription
            self.notification_type = notification_type
            self.result = None
            self.sound_manager = getattr(master, 'sound_manager', None)
            
            # Make window topmost and flash for severe notifications
            self.attributes('-topmost', True)
            if notification_type == "severe":
                self._flash_window()
            
            self._build_ui()
            
            # Center the window (only for non-severe notifications)
            if notification_type != "severe":
                self.update_idletasks()
                x = (self.winfo_screenwidth() // 2) - (self.winfo_width() // 2)
                y = (self.winfo_screenheight() // 2) - (self.winfo_height() // 2)
                self.geometry(f"+{x}+{y}")
            
            # Play notification sound
            if self.sound_manager:
                self.sound_manager.play(notification_type)
            
            # Auto-close after different durations based on notification type
            auto_close_times = {
                "normal": 10000,    # 10 seconds
                "weekly": 15000,    # 15 seconds
                "daily": 20000,     # 20 seconds
                "severe": 300000    # 5 minutes
            }
            self.after(auto_close_times.get(notification_type, 10000), self._auto_close)
        except Exception as e:
            logging.error(f"خطأ في تهيئة NotificationDialog: {e}")
            self.destroy()
            raise
    
    def _build_ui(self):
        try:
            # Background color based on notification type
            bg_colors = {
                "normal": "#f0f0f0",
                "weekly": "#fff3cd",
                "daily": "#f8d7da",
                "severe": "black"
            }
            self.configure(bg=bg_colors.get(self.notification_type, "#f0f0f0"))
            
            # Main frame
            main_frame = tb.Frame(self, bootstyle="dark", padding=20)
            main_frame.pack(fill="both", expand=True)
            
            # Icon and title frame
            title_frame = tb.Frame(main_frame)
            title_frame.pack(fill="x", pady=(0, 20))
            
            icons = {
                "normal": "📅",
                "weekly": "📆",
                "daily": "📅",
                "severe": "⚠️"
            }
            icon_colors = {
                "normal": "blue",
                "weekly": "orange",
                "daily": "red",
                "severe": "red"
            }
            
            icon_label = tb.Label(title_frame, text=icons.get(self.notification_type), 
                               font=("Arial", 48), foreground=icon_colors.get(self.notification_type))
            icon_label.pack(side="left", padx=(0, 10))
            
            title_texts = {
                "normal": "تذكير بالتجديد",
                "weekly": "تنبيه أسبوعي - تجديد قريب",
                "daily": "تنبيه يومي - التجديد غداً",
                "severe": "تحذير شديد - تجديد فوري"
            }
            title_colors = {
                "normal": "blue",
                "weekly": "orange",
                "daily": "red",
                "severe": "red"
            }
            
            title_text = tb.Label(title_frame, text=title_texts.get(self.notification_type), 
                                font=("Arial", 24, "bold"), foreground=title_colors.get(self.notification_type))
            title_text.pack(side="left")
            
            # Subscription info
            info_frame = tb.Frame(main_frame)
            info_frame.pack(fill="x", pady=(0, 30))
            
            # Different messages based on notification type
            messages = self._get_notification_message()
            
            info_label = tb.Label(info_frame, text=messages, font=("Arial", 14), 
                                justify="center", foreground="black")
            info_label.pack()
            
            # Buttons frame
            btn_frame = tb.Frame(main_frame)
            btn_frame.pack(fill="x", pady=(20, 0))
            
            # Snooze buttons (only for severe notifications)
            if self.notification_type == "severe":
                snooze_frame = tb.LabelFrame(btn_frame, text="تأجيل", bootstyle="danger", padding=10)
                snooze_frame.pack(side="left", fill="both", expand=True, padx=(0, 10))
                
                tb.Button(snooze_frame, text="تأجيل 15 دقيقة", 
                         command=lambda: self._snooze(15), bootstyle="warning").pack(fill="x", pady=(0, 5))
                tb.Button(snooze_frame, text="تأجيل 30 دقيقة", 
                         command=lambda: self._snooze(30), bootstyle="warning").pack(fill="x")
            
            # Action buttons
            action_frame = tb.Frame(btn_frame)
            action_frame.pack(side="right", fill="both", expand=True)
            
            if self.notification_type == "severe":
                tb.Button(action_frame, text="✓ تم التجديد", 
                         command=self._renewed, bootstyle="success").pack(fill="x", pady=(0, 5))
            
            tb.Button(action_frame, text="✕ إغلاق", 
                     command=self._close, bootstyle="danger").pack(fill="x")
            
            # Add subscription sound button
            if hasattr(self.subscription, 'amount') and self.subscription.amount > 0:
                tb.Button(action_frame, text="🔊 صوت القيمة", 
                         command=self._play_amount_sound, bootstyle="info").pack(fill="x", pady=(5, 0))
        except Exception as e:
            logging.error(f"خطأ في بناء واجهة NotificationDialog: {e}")
    
    def _get_notification_message(self):
        """Get appropriate message based on notification type"""
        try:
            due_date = self.subscription.due_dt.strftime('%Y-%m-%d')
            amount = self.subscription.formatted_amount()
            name = self.subscription.name
            
            # إضافة رقم الاشتراك ومورد الخدمة إذا وجد
            extra_info = ""
            if hasattr(self.subscription, 'subscription_number') and self.subscription.subscription_number:
                extra_info += f"\nرقم الاشتراك: {self.subscription.subscription_number}"
            if hasattr(self.subscription, 'service_provider') and self.subscription.service_provider:
                extra_info += f"\nمورد الخدمة: {self.subscription.service_provider}"
            
            messages = {
                "normal": f"الاشتراك: {name}\nالقيمة: {amount}\nتاريخ الاستحقاق: {due_date}{extra_info}\n\nيرجى تجديد الاشتراك في الموعد المحدد.",
                "weekly": f"الاشتراك: {name}\nالقيمة: {amount}\nتاريخ الاستحقاق: {due_date}{extra_info}\n\nمتبقي أسبوع واحد للتجديد!\nهذا تنبيه أسبوعي إلزامي.",
                "daily": f"الاشتراك: {name}\nالقيمة: {amount}\nتاريخ الاستحقاق: {due_date}{extra_info}\n\nمتبقي يوم واحد للتجديد!\nهذا تنبيه يومي مهم.",
                "severe": f"الاشتراك: {name}\nالقيمة: {amount}\nتاريخ الاستحقاق: {due_date}{extra_info}\n\n⚠️ تحذير شديد ⚠️\nيجب تجديد الاشتراك فوراً!"
            }
            return messages.get(self.notification_type, "")
        except Exception as e:
            logging.error(f"خطأ في الحصول على رسالة الإشعار: {e}")
            return ""
    
    def _flash_window(self):
        """Flash the window to get attention (for severe notifications)"""
        try:
            for _ in range(6):
                self.attributes('-alpha', 0.3)
                self.update()
                time.sleep(0.2)
                self.attributes('-alpha', 1.0)
                self.update()
                time.sleep(0.2)
        except Exception as e:
            logging.error(f"خطأ في وميض النافذة: {e}")
    
    def _snooze(self, minutes):
        """Snooze the notification"""
        try:
            self.result = "snooze"
            self.subscription.severe_reminder_delay = minutes
            self.subscription.severe_reminder_next_time = (
                dt.datetime.now() + dt.timedelta(minutes=minutes)
            ).isoformat()
            self.destroy()
        except Exception as e:
            logging.error(f"خطأ في تأجيل الإشعار: {e}")
    
    def _renewed(self):
        """Mark subscription as renewed"""
        try:
            self.result = "renewed"
            self.subscription.severe_reminder_active = False
            self.subscription.severe_reminder_count = 0
            if self.sound_manager:
                self.sound_manager.play('renewed')
            self.destroy()
        except Exception as e:
            logging.error(f"خطأ في تحديد الاشتراك كمجدد: {e}")
    
    def _play_amount_sound(self):
        """Play sound representing the subscription amount"""
        try:
            if self.sound_manager:
                # Play a sequence of beeps representing the amount
                amount = int(self.subscription.amount)
                for _ in range(min(amount, 10)):  # Limit to 10 beeps
                    self.sound_manager.play('normal')
                    time.sleep(0.2)
        except Exception as e:
            logging.error(f"خطأ في تشغيل صوت القيمة: {e}")
    
    def _close(self):
        """Close the notification"""
        try:
            self.result = "close"
            self.destroy()
        except Exception as e:
            logging.error(f"خطأ في إغلاق الإشعار: {e}")
    
    def _auto_close(self):
        """Auto-close after timeout"""
        try:
            if self.winfo_exists():
                self._close()
        except Exception as e:
            logging.error(f"خطأ في الإغلاق التلقائي: {e}")

class CategoryManager(tb.Toplevel):
    def __init__(self, master, categories, refresh_callback):
        super().__init__(master)
        self.title("إدارة التصنيفات")
        self.geometry("500x400")
        self.resizable(False, False)
        self.transient(master)
        self.grab_set()
        
        # استخدام مرجع مباشر لقائمة التصنيفات الأصلية
        self.master_categories = master.categories
        self.categories = self.master_categories.copy()  # نسخة للعمل عليها
        self.refresh_callback = refresh_callback
        
        try:
            self._build_ui()
            self._refresh_tree()
            
            # Center the window
            self.update_idletasks()
            x = (self.winfo_screenwidth() // 2) - (self.winfo_width() // 2)
            y = (self.winfo_screenheight() // 2) - (self.winfo_height() // 2)
            self.geometry(f"+{x}+{y}")
        except Exception as e:
            logging.error(f"خطأ في تهيئة CategoryManager: {e}")
    
    def _build_ui(self):
        try:
            # Input frame
            input_frame = tb.Frame(self, padding=10)
            input_frame.pack(fill="x")
            
            tb.Label(input_frame, text="اسم التصنيف:").pack(side="left", padx=(0,6))
            self.category_var = tk.StringVar()
            self.entry = tb.Entry(input_frame, textvariable=self.category_var, width=30)
            self.entry.pack(side="left", fill="x", expand=True, padx=(0,10))
            self.entry.bind("<Return>", lambda e: self._add_category())
            
            tb.Button(input_frame, text="إضافة", command=self._add_category, bootstyle="success").pack(side="left")
            
            # Treeview
            tree_frame = tb.Frame(self, padding=10)
            tree_frame.pack(fill="both", expand=True)
            
            self.tree = tb.Treeview(tree_frame, columns=("name",), show="headings", height=12, bootstyle="secondary")
            self.tree.heading("name", text="التصنيف")
            self.tree.column("name", width=400, anchor="w")
            
            vsb = tb.Scrollbar(tree_frame, orient="vertical", command=self.tree.yview, bootstyle="round")
            self.tree.configure(yscroll=vsb.set)
            self.tree.pack(side="left", fill="both", expand=True)
            vsb.pack(side="right", fill="y")
            
            self.tree.bind("<<TreeviewSelect>>", self._on_select)
            
            # Buttons frame
            btn_frame = tb.Frame(self, padding=10)
            btn_frame.pack(fill="x")
            
            tb.Button(btn_frame, text="تعديل", command=self._edit_category, bootstyle="warning").pack(side="left", padx=(0,10))
            tb.Button(btn_frame, text="حذف", command=self._delete_category, bootstyle="danger").pack(side="left", padx=(0,10))
            tb.Button(btn_frame, text="إغلاق", command=self._on_close, bootstyle="secondary").pack(side="right")
            
            # Configure entry for editing
            self.edit_mode = False
            self.selected_item = None
        except Exception as e:
            logging.error(f"خطأ في بناء واجهة CategoryManager: {e}")
    
    def _on_close(self):
        try:
            # تحديث القائمة الأصلية قبل الإغلاق
            self.master_categories.clear()
            self.master_categories.extend(self.categories)
            
            # استدعاء دالة التحديث
            self.refresh_callback()
            
            # حفظ التغييرات
            self._save_categories()
            
            self.destroy()
        except Exception as e:
            logging.error(f"خطأ في إغلاق CategoryManager: {e}")
    
    def _refresh_tree(self):
        try:
            for item in self.tree.get_children():
                self.tree.delete(item)
            for category in self.categories:
                self.tree.insert("", "end", values=(category,))
        except Exception as e:
            logging.error(f"خطأ في تحديث شجرة التصنيفات: {e}")
    
    def _on_select(self, event):
        try:
            selection = self.tree.selection()
            if selection:
                self.selected_item = selection[0]
                category = self.tree.item(self.selected_item, "values")[0]
                self.category_var.set(category)
        except Exception as e:
            logging.error(f"خطأ في اختيار التصنيف: {e}")
    
    def _add_category(self):
        try:
            category = self.category_var.get().strip()
            if not category:
                Messagebox.show_warning("الرجاء إدخال اسم التصنيف.", "تنبيه")
                return
            
            if category in self.categories:
                Messagebox.show_warning("هذا التصنيف موجود بالفعل.", "تنبيه")
                return
            
            # إضافة للقائمة المحلية والأصلية
            self.categories.append(category)
            self.master_categories.append(category)
            
            self._refresh_tree()
            self.category_var.set("")
            self._save_categories()
            
            # تحديث فوري للقوائم المنسدلة
            self.refresh_callback()
        except Exception as e:
            logging.error(f"خطأ في إضافة تصنيف: {e}")
    
    def _edit_category(self):
        try:
            if not self.selected_item:
                Messagebox.show_warning("الرجاء اختيار تصنيف للتعديل.", "تنبيه")
                return
            
            old_category = self.tree.item(self.selected_item, "values")[0]
            new_category = self.category_var.get().strip()
            
            if not new_category:
                Messagebox.show_warning("الرجاء إدخال اسم التصنيف الجديد.", "تنبيه")
                return
            
            if new_category == old_category:
                return
            
            if new_category in self.categories:
                Messagebox.show_warning("هذا التصنيف موجود بالفعل.", "تنبيه")
                return
            
            # تحديث في القائمة المحلية والأصلية
            index = self.categories.index(old_category)
            self.categories[index] = new_category
            self.master_categories[index] = new_category
            
            # Update in subscriptions
            self.master._update_category_in_subscriptions(old_category, new_category)
            
            self._refresh_tree()
            self.category_var.set("")
            self.selected_item = None
            self._save_categories()
            
            # تحديث فوري للقوائم المنسدلة
            self.refresh_callback()
        except Exception as e:
            logging.error(f"خطأ في تعديل تصنيف: {e}")
    
    def _delete_category(self):
        try:
            if not self.selected_item:
                Messagebox.show_warning("الرجاء اختيار تصنيف للحذف.", "تنبيه")
                return
            
            category = self.tree.item(self.selected_item, "values")[0]
            
            # Check if category is used in subscriptions
            used_in = [s.name for s in self.master.subscriptions if s.category == category]
            if used_in:
                if not Messagebox.okcancel(
                    f"هذا التصنيف مستخدم في {len(used_in)} اشتراكات:\n" + 
                    "\n".join(f"- {name}" for name in used_in[:5]) + 
                    ("\n..." if len(used_in) > 5 else "") +
                    "\n\nهل تريد الحذف مع تحويل الاشتراكات إلى 'عام'؟",
                    "تأكيد الحذف"
                ):
                    return
                
                # Update subscriptions to default category
                self.master._update_category_in_subscriptions(category, "عام")
            
            # حذف من القائمة المحلية والأصلية
            self.categories.remove(category)
            self.master_categories.remove(category)
            
            self._refresh_tree()
            self.category_var.set("")
            self.selected_item = None
            self._save_categories()
            
            # تحديث فوري للقوائم المنسدلة
            self.refresh_callback()
        except Exception as e:
            logging.error(f"خطأ في حذف تصنيف: {e}")
    
    def _save_categories(self):
        try:
            with open(CATEGORIES_FILE, "w", encoding="utf-8") as f:
                json.dump(self.master_categories, f, ensure_ascii=False, indent=2)
        except Exception as e:
            logging.error(f"فشل حفظ التصنيفات: {e}")
            Messagebox.show_error(f"فشل حفظ التصنيفات: {e}", "خطأ")

class NotifierApp(tb.Window):
    def __init__(self):
        global APP_INSTANCE
        super().__init__(themename="darkly")
        
        # التحقق من وجود نسخة أخرى من التطبيق
        if APP_INSTANCE is not None:
            Messagebox.show_warning("يوجد نسخة أخرى من التطبيق قيد التشغيل", "تنبيه")
            self.destroy()
            return
        
        APP_INSTANCE = self
        
        self.title("مدير الاشتراكات v4")
        self.geometry("1200x750")
        self.minsize(1100, 650)
        
        self.toaster = ToastNotifier() if ToastNotifier else None
        self.sound_manager = SoundManager()
        
        # إضافة أيقونة النظام
        self.tray_icon = SystemTrayIcon(self)
        
        self.subscriptions: List[Subscription] = []
        self.categories = ["عام", "ترفيه", "عمل", "تعليم", "صحة"]  # Default categories
        
        try:
            self._load_data()
            self._load_categories()
            self._create_backup_dir()
            self._build_ui()
        except Exception as e:
            logging.error(f"خطأ في تهيئة التطبيق: {e}")
            Messagebox.show_error(f"حدث خطأ أثناء بدء التطبيق: {e}", "خطأ")
        
        self._stop_flag = threading.Event()
        self._checker_thread = threading.Thread(target=self._checker_loop, daemon=True)
        self._checker_thread.start()
        
        self._backup_thread = threading.Thread(target=self._auto_backup, daemon=True)
        self._backup_thread.start()
        
        # بدء أيقونة النظام في خيط منفصل
        self._tray_thread = threading.Thread(target=self.tray_icon.run, daemon=True)
        self._tray_thread.start()
        
        # تحديث دوري للأيقونة
        self._update_tray_icon()
        
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        
        # التعامل مع إغلاق النافذة (إخفاء بدلاً من الإغلاق)
        self.protocol("WM_DELETE_WINDOW", self._on_window_close)
        
        # إغلاق نافذة الطرفية إذا كانت موجودة
        self._close_terminal()
    
    def _close_terminal(self):
        """إغلاق نافذة الطرفية"""
        try:
            # إغلاق النافذة الحالية بعد تأخير قصير
            self.after(100, self._destroy_terminal)
        except Exception as e:
            logging.error(f"خطأ في إغلاق الطرفية: {e}")
    
    def _destroy_terminal(self):
        """تدمير نافذة الطرفية"""
        try:
            # البحث عن نافذة الطرفية وإغلاقها
            import ctypes
            hwnd = self.winfo_id()
            console_hwnd = ctypes.windll.kernel32.GetConsoleWindow()
            if console_hwnd and console_hwnd != hwnd:
                ctypes.windll.user32.PostMessageA(console_hwnd, 0x0010, 0, 0)  # WM_CLOSE
        except Exception as e:
            logging.error(f"خطأ في تدمير الطرفية: {e}")
    
    def _on_window_close(self):
        """معالجة إغلاق النافذة"""
        try:
            # إخفاء النافذة بدلاً من إغلاق التطبيق
            self.withdraw()
            # تحديث قائمة أيقونة النظام
            if self.tray_icon.icon:
                self.tray_icon.icon.menu.items[1].visible = True   # إظهار "إخفاء التطبيق"
                self.tray_icon.icon.menu.items[0].visible = False  # إخفاء "فتح التطبيق"
        except Exception as e:
            logging.error(f"خطأ في إغلاق النافذة: {e}")
    
    def _update_tray_icon(self):
        """تحديث أيقونة النظام بشكل دوري"""
        try:
            if not self._stop_flag.is_set():
                self.tray_icon.update_icon()
                # تحديث كل دقيقة
                self.after(60000, self._update_tray_icon)
        except Exception as e:
            logging.error(f"خطأ في تحديث أيقونة النظام: {e}")
    
    # ---------- Categories Management ----------
    def _load_categories(self):
        try:
            if os.path.exists(CATEGORIES_FILE):
                with open(CATEGORIES_FILE, "r", encoding="utf-8") as f:
                    loaded = json.load(f)
                if isinstance(loaded, list):
                    self.categories = loaded
        except Exception as e:
            logging.error(f"Failed to load categories: {e}")
    
    def _save_categories(self):
        try:
            with open(CATEGORIES_FILE, "w", encoding="utf-8") as f:
                json.dump(self.categories, f, ensure_ascii=False, indent=2)
        except Exception as e:
            logging.error(f"Failed to save categories: {e}")
    
    def _update_category_in_subscriptions(self, old_category, new_category):
        try:
            updated = False
            for sub in self.subscriptions:
                if sub.category == old_category:
                    sub.category = new_category
                    updated = True
            if updated:
                self._save_data()
                self._refresh_table()
        except Exception as e:
            logging.error(f"خطأ في تحديث التصنيف في الاشتراكات: {e}")
    
    def _manage_categories(self):
        try:
            # إنشاء نافذة إدارة التصنيفات
            manager = CategoryManager(self, self.categories, self._refresh_category_combobox)
            
            # انتظار إغلاق النافذة ثم تحديث القوائم
            self.wait_window(manager)
            
            # تحديث القوائم المنسدلة بعد الإغلاق
            self._refresh_category_combobox()
            self._refresh_table()
        except Exception as e:
            logging.error(f"خطأ في إدارة التصنيفات: {e}")
    
    def _refresh_category_combobox(self):
        try:
            # تحديث القائمة المنسدلة للتصنيف في النافذة الرئيسية
            if hasattr(self, 'category_combo'):
                self.category_combo.configure(values=self.categories)
            
            # تحديث جميع القوائم المنسدلة للتصنيفات في النافذة بأكملها
            def update_comboboxes(widget):
                if isinstance(widget, tb.Combobox):
                    # التحقق إذا كانت هذه القائمة المنسدلة للتصنيفات
                    current_values = widget.cget("values")
                    if any("عام" in str(val) or "ترفيه" in str(val) for val in current_values):
                        widget.configure(values=self.categories)
                
                # تكرار عبر جميع العناصر الفرعية
                for child in widget.winfo_children():
                    update_comboboxes(child)
            
            update_comboboxes(self)
        except Exception as e:
            logging.error(f"خطأ في تحديث قوائم التصنيفات: {e}")
    
    # ---------- Persistence ----------
    def _load_data(self):
        try:
            if os.path.exists(DATA_FILE):
                with open(DATA_FILE, "r", encoding="utf-8") as f:
                    raw = json.load(f)
                subs = []
                for item in raw:
                    # Backward compatibility
                    if "id" not in item or not item["id"]:
                        item["id"] = gen_uuid()
                    if "subscription_number" not in item:
                        item["subscription_number"] = ""
                    if "service_provider" not in item:
                        item["service_provider"] = ""
                    if "remind_days" not in item:
                        item["remind_days"] = [3]
                    if "pre_sent" not in item:
                        item["pre_sent"] = {}
                    if "due_sent_for" not in item:
                        item["due_sent_for"] = None
                    if "amount" not in item:
                        item["amount"] = 0.0
                    if "currency" not in item:
                        item["currency"] = "SAR"
                    if "category" not in item:
                        item["category"] = "general"
                    if "notification_sound" not in item:
                        item["notification_sound"] = True
                    if "notification_email" not in item:
                        item["notification_email"] = ""
                    
                    # Handle migration from due_iso to due_date
                    if "due_iso" in item:
                        item["due_date"] = dt.datetime.fromisoformat(item["due_iso"]).date().isoformat()
                        del item["due_iso"]
                    
                    # New severe reminder fields
                    if "severe_reminder_active" not in item:
                        item["severe_reminder_active"] = False
                    if "severe_reminder_count" not in item:
                        item["severe_reminder_count"] = 0
                    if "severe_reminder_delay" not in item:
                        item["severe_reminder_delay"] = 0
                    if "severe_reminder_next_time" not in item:
                        item["severe_reminder_next_time"] = None
                    
                    subs.append(Subscription(**{k: v for k, v in item.items() if k in Subscription.__dataclass_fields__}))
                self.subscriptions = subs
            else:
                self.subscriptions = []
        except Exception as e:
            logging.error(f"تعذر قراءة ملف البيانات: {e}")
            Messagebox.show_error(f"تعذر قراءة ملف البيانات:\n{e}", "خطأ")
            self.subscriptions = []
    
    def _save_data(self):
        try:
            with open(DATA_FILE, "w", encoding="utf-8") as f:
                json.dump([asdict(x) for x in self.subscriptions], f, ensure_ascii=False, indent=2)
        except Exception as e:
            logging.error(f"تعذر حفظ البيانات: {e}")
            Messagebox.show_error(f"تعذر حفظ البيانات:\n{e}", "خطأ")
    
    def _create_backup_dir(self):
        try:
            os.makedirs(BACKUP_DIR, exist_ok=True)
        except Exception as e:
            logging.error(f"فشل إنشاء مجلد النسخ الاحتياطي: {e}")
    
    def _auto_backup(self):
        while not self._stop_flag.is_set():
            try:
                time.sleep(86400)  # Backup every 24 hours
                self._create_backup()
            except Exception as e:
                logging.error(f"خطأ في النسخ الاحتياطي التلقائي: {e}")
    
    def _create_backup(self):
        try:
            timestamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
            backup_file = os.path.join(BACKUP_DIR, f"subscriptions_{timestamp}.json")
            shutil.copy2(DATA_FILE, backup_file)
            print(f"Backup created: {backup_file}")
        except Exception as e:
            logging.error(f"Backup failed: {e}")
    
    # ---------- UI ----------
    def _build_ui(self):
        try:
            # Menu bar
            menubar = tb.Menu(self)
            self.config(menu=menubar)
            
            # File menu
            file_menu = tb.Menu(menubar, tearoff=0)
            menubar.add_cascade(label="ملف", menu=file_menu)
            
            # Export submenu
            export_menu = tb.Menu(file_menu, tearoff=0)
            file_menu.add_cascade(label="تصدير", menu=export_menu)
            export_menu.add_command(label="تصدير CSV (عربي)", command=lambda: self._export("csv"))
            export_menu.add_command(label="تصدير Excel (عربي)", command=lambda: self._export("xlsx"))
            export_menu.add_command(label="نموذج Excel (عربي)", command=self._export_excel_template)
            
            # Import submenu
            import_menu = tb.Menu(file_menu, tearoff=0)
            file_menu.add_cascade(label="استيراد", menu=import_menu)
            import_menu.add_command(label="استيراد من CSV", command=self._import_from_csv)
            import_menu.add_command(label="استيراد من Excel", command=self._import_from_excel)
            
            file_menu.add_separator()
            file_menu.add_command(label="إخفاء إلى شريط المهام", command=self._on_window_close)
            file_menu.add_command(label="خروج", command=self._on_close)
            
            # Tools menu
            tools_menu = tb.Menu(menubar, tearoff=0)
            menubar.add_cascade(label="أدوات", menu=tools_menu)
            tools_menu.add_command(label="تقرير شهري", command=self._show_monthly_report)
            tools_menu.add_command(label="اختبار تنبيه", command=self._test_notification)
            tools_menu.add_command(label="إنشاء نسخة احتياطية", command=self._create_backup)
            tools_menu.add_separator()
            tools_menu.add_command(label="إدارة التصنيفات", command=self._manage_categories)
            
            # Developer menu
            dev_menu = tb.Menu(menubar, tearoff=0)
            menubar.add_cascade(label="مطور", menu=dev_menu)
            dev_menu.add_command(label="عرض البيانات الخام", command=self._show_raw_data)
            dev_menu.add_command(label="إعادة تعيين الإعدادات", command=self._reset_settings)
            dev_menu.add_separator()
            dev_menu.add_command(label="حول التطبيق", command=self._show_about)
            
            # Search bar
            search_frame = tb.Frame(self, padding=10)
            search_frame.pack(fill="x")
            
            tb.Label(search_frame, text="بحث:").pack(side="right", padx=(0,6))
            self.search_var = tk.StringVar()
            search_entry = tb.Entry(search_frame, textvariable=self.search_var, width=30)
            search_entry.pack(side="right", padx=(0,10))
            search_entry.bind("<KeyRelease>", self._on_search)
            
            # Main input frame
            main_frame = tb.Frame(self, padding=10)
            main_frame.pack(fill="x")
            
            self.name_var = tk.StringVar()
            self.subscription_number_var = tk.StringVar()  # NEW: رقم الاشتراك
            self.service_provider_var = tk.StringVar()  # NEW: مورد الخدمة
            self.recur_var = tk.StringVar(value="none")
            self.severe_var = tk.BooleanVar(value=False)
            self.amount_var = tk.StringVar(value="0.0")
            self.currency_var = tk.StringVar(value="SAR")
            self.category_var = tk.StringVar(value=self.categories[0] if self.categories else "عام")
            self.sound_var = tk.BooleanVar(value=True)
            self.email_var = tk.StringVar()
            
            # Row 1: Basic info
            tb.Label(main_frame, text="اسم الاشتراك:").grid(row=0, column=0, sticky="w", padx=(0,6))
            tb.Entry(main_frame, textvariable=self.name_var, width=22).grid(row=0, column=1, padx=(0,10))
            
            tb.Label(main_frame, text="رقم الاشتراك:").grid(row=0, column=2, sticky="w", padx=(0,6))
            tb.Entry(main_frame, textvariable=self.subscription_number_var, width=15).grid(row=0, column=3, padx=(0,10))
            
            tb.Label(main_frame, text="مورد الخدمة:").grid(row=0, column=4, sticky="w", padx=(0,6))
            tb.Entry(main_frame, textvariable=self.service_provider_var, width=20).grid(row=0, column=5, padx=(0,10))
            
            tb.Label(main_frame, text="تاريخ الاستحقاق:").grid(row=0, column=6, sticky="w", padx=(0,6))
            self.date_entry = DateEntry(main_frame, firstweekday=6, dateformat="%Y-%m-%d", width=14, bootstyle="secondary")
            self.date_entry.grid(row=0, column=7, padx=(0,10))
            
            # Row 2: Amount and currency
            tb.Label(main_frame, text="المبلغ:").grid(row=1, column=0, sticky="w", padx=(0,6))
            tb.Entry(main_frame, textvariable=self.amount_var, width=10).grid(row=1, column=1, padx=(0,10))
            
            tb.Label(main_frame, text="العملة:").grid(row=1, column=2, sticky="w", padx=(0,6))
            tb.Combobox(main_frame, textvariable=self.currency_var, values=["SAR", "USD"], width=8, state="readonly").grid(row=1, column=3, padx=(0,10))
            
            tb.Label(main_frame, text="التصنيف:").grid(row=1, column=4, sticky="w", padx=(0,6))
            self.category_combo = tb.Combobox(main_frame, textvariable=self.category_var, values=self.categories, width=12, state="readonly")
            self.category_combo.grid(row=1, column=5, padx=(0,10))
            
            tb.Label(main_frame, text="التكرار:").grid(row=1, column=6, sticky="w", padx=(0,6))
            tb.Combobox(main_frame, textvariable=self.recur_var, values=["none","monthly","yearly"], width=10, state="readonly").grid(row=1, column=7, padx=(0,10))
            
            tb.Checkbutton(main_frame, text="وضع شديد", variable=self.severe_var, bootstyle="danger").grid(row=1, column=8, padx=(0,10))
            
            # Reminder days frame
            rem_frame = tb.Labelframe(self, text="أيام التذكير المبكر", padding=10, bootstyle="secondary")
            rem_frame.pack(fill="x", padx=10, pady=(0,6))
            
            self.rem7 = tk.BooleanVar(value=True)
            self.rem3 = tk.BooleanVar(value=True)
            self.rem1 = tk.BooleanVar(value=True)
            self.rem_custom_chk = tk.BooleanVar(value=False)
            self.rem_custom_val = tk.StringVar(value="0")
            
            tb.Checkbutton(rem_frame, text="7 أيام", variable=self.rem7).pack(side="left", padx=6)
            tb.Checkbutton(rem_frame, text="3 أيام", variable=self.rem3).pack(side="left", padx=6)
            tb.Checkbutton(rem_frame, text="1 يوم", variable=self.rem1).pack(side="left", padx=6)
            
            tb.Checkbutton(rem_frame, text="مخصص:", variable=self.rem_custom_chk).pack(side="left", padx=6)
            tb.Entry(rem_frame, textvariable=self.rem_custom_val, width=6).pack(side="left")
            
            # Notification options frame
            notif_frame = tb.Labelframe(self, text="خيارات الإشعارات", padding=10, bootstyle="info")
            notif_frame.pack(fill="x", padx=10, pady=(0,6))
            
            tb.Checkbutton(notif_frame, text="تشغيل صوت الإشعار", variable=self.sound_var).pack(side="left", padx=6)
            
            tb.Label(notif_frame, text="البريد الإلكتروني:").pack(side="left", padx=(20,6))
            tb.Entry(notif_frame, textvariable=self.email_var, width=25).pack(side="left")
            
            # Buttons
            btns = tb.Frame(self, padding=(10,0))
            btns.pack(fill="x", pady=(6,8))
            
            tb.Button(btns, text="حفظ (إضافة/تحديث)", command=self._add_or_update, bootstyle="success").pack(side="left")
            tb.Button(btns, text="حذف المحدد", command=self._delete_selected, bootstyle="danger-outline").pack(side="left", padx=(8,0))
            tb.Button(btns, text="تجديد المحدد", command=self._renew_selected, bootstyle="info-outline").pack(side="left", padx=(8,0))
            tb.Button(btns, text="تحديد/إلغاء للصف الحالي", command=self._toggle_current_check, bootstyle="secondary").pack(side="left", padx=(8,0))
            
            # Table
            table_frame = tb.Frame(self, padding=10)
            table_frame.pack(fill="both", expand=True)
            
            cols = ("check","id","subscription_number","service_provider","name","due","amount","recur","remind","severe","status","category")
            self.tree = tb.Treeview(table_frame, columns=cols, show="headings", selectmode="browse", height=18, bootstyle="secondary")
            
            # Configure headings
            self.tree.heading("check", text="اختر")
            self.tree.heading("id", text="ID")
            self.tree.heading("subscription_number", text="رقم الاشتراك")
            self.tree.heading("service_provider", text="مورد الخدمة")
            self.tree.heading("name", text="الاشتراك")
            self.tree.heading("due", text="موعد التجديد")
            self.tree.heading("amount", text="القيمة")
            self.tree.heading("recur", text="تكرار")
            self.tree.heading("remind", text="تذكيرات")
            self.tree.heading("severe", text="شديد")
            self.tree.heading("status", text="الحالة")
            self.tree.heading("category", text="التصنيف")
            
            # Configure columns
            self.tree.column("check", width=60, anchor="center")
            self.tree.column("id", width=180, anchor="w")
            self.tree.column("subscription_number", width=120, anchor="center")
            self.tree.column("service_provider", width=150, anchor="center")
            self.tree.column("name", width=150, anchor="w")
            self.tree.column("due", width=120, anchor="center")
            self.tree.column("amount", width=100, anchor="center")
            self.tree.column("recur", width=90, anchor="center")
            self.tree.column("remind", width=120, anchor="center")
            self.tree.column("severe", width=70, anchor="center")
            self.tree.column("status", width=140, anchor="w")
            self.tree.column("category", width=100, anchor="center")
            
            vsb = tb.Scrollbar(table_frame, orient="vertical", command=self.tree.yview, bootstyle="round")
            self.tree.configure(yscroll=vsb.set)
            self.tree.pack(side="left", fill="both", expand=True)
            vsb.pack(side="right", fill="y")
            
            self.tree.bind("<<TreeviewSelect>>", self._on_select_row)
            self.tree.bind("<Double-1>", self._on_double_click)
            
            self._refresh_table()
            
            # Prefill tomorrow's date
            tomorrow = dt.date.today() + dt.timedelta(days=1)
            self.date_entry.entry.delete(0, tk.END)
            self.date_entry.entry.insert(0, tomorrow.strftime("%Y-%m-%d"))
        except Exception as e:
            logging.error(f"خطأ في بناء الواجهة الرئيسية: {e}")
    
    # ---------- Search ----------
    def _on_search(self, event=None):
        try:
            search_term = self.search_var.get().lower()
            for item in self.tree.get_children():
                values = self.tree.item(item, "values")
                if any(search_term in str(value).lower() for value in values):
                    self.tree.item(item, tags=())
                else:
                    self.tree.item(item, tags=("hidden",))
            
            self.tree.tag_configure("hidden", hide=True)
        except Exception as e:
            logging.error(f"خطأ في البحث: {e}")
    
    # ---------- Helpers ----------
    def _collect_remind_days(self) -> List[int]:
        try:
            days = []
            if self.rem7.get(): days.append(7)
            if self.rem3.get(): days.append(3)
            if self.rem1.get(): days.append(1)
            if self.rem_custom_chk.get():
                try:
                    v = int(self.rem_custom_val.get().strip())
                    if v >= 0 and v not in days:
                        days.append(v)
                except Exception:
                    pass
            days = sorted(set(days), reverse=False)
            return days or [0]
        except Exception as e:
            logging.error(f"خطأ في جمع أيام التذكير: {e}")
            return [0]
    
    def _format_remind_days(self, lst: List[int]) -> str:
        try:
            return ", ".join(str(x) for x in sorted(lst))
        except Exception as e:
            logging.error(f"خطأ في تنسيق أيام التذكير: {e}")
            return ""
    
    def _row_status(self, sub: Subscription) -> str:
        try:
            now = dt.datetime.now()
            due = dt.datetime.combine(sub.due_dt, dt.time(0, 0))
            days_left = (due.date() - now.date()).days
            
            if sub.severe_reminder_active:
                return "⚠️ تنبيه شديد"
            elif now >= due:
                return "منتهي/اليوم"
            elif days_left == 0:
                return "اليوم"
            elif days_left > 0:
                return f"متبقي {days_left} يوم"
            else:
                return "متأخر"
        except Exception as e:
            logging.error(f"خطأ في تحديد حالة الصف: {e}")
            return "خطأ"
    
    def _refresh_table(self):
        try:
            for i in self.tree.get_children():
                self.tree.delete(i)
            for idx, sub in enumerate(self.subscriptions):
                self.tree.insert("", "end", iid=str(idx), values=(
                    "☐",
                    sub.id,
                    sub.subscription_number,
                    sub.service_provider,
                    sub.name,
                    sub.due_dt.strftime("%Y-%m-%d"),
                    sub.formatted_amount(),
                    sub.recurrence,
                    self._format_remind_days(sub.remind_days),
                    "نعم" if sub.severe_mode else "لا",
                    self._row_status(sub),
                    sub.category
                ))
        except Exception as e:
            logging.error(f"خطأ في تحديث الجدول: {e}")
    
    def _on_select_row(self, *_):
        try:
            sel = self.tree.selection()
            if not sel: return
            idx = int(sel[0])
            sub = self.subscriptions[idx]
            self.name_var.set(sub.name)
            self.subscription_number_var.set(sub.subscription_number)
            self.service_provider_var.set(sub.service_provider)
            self.date_entry.entry.delete(0, tk.END)
            self.date_entry.entry.insert(0, sub.due_dt.strftime("%Y-%m-%d"))
            self.recur_var.set(sub.recurrence)
            self.severe_var.set(sub.severe_mode)
            self.amount_var.set(str(sub.amount))
            self.currency_var.set(sub.currency)
            self.category_var.set(sub.category)
            self.sound_var.set(sub.notification_sound)
            self.email_var.set(sub.notification_email)
            
            self.rem7.set(7 in sub.remind_days)
            self.rem3.set(3 in sub.remind_days)
            self.rem1.set(1 in sub.remind_days)
            customs = [d for d in sub.remind_days if d not in (7,3,1)]
            if customs:
                self.rem_custom_chk.set(True)
                self.rem_custom_val.set(str(customs[0]))
            else:
                self.rem_custom_chk.set(False)
                self.rem_custom_val.set("0")
        except Exception as e:
            logging.error(f"خطأ في اختيار الصف: {e}")
    
    def _on_double_click(self, event):
        try:
            item = self.tree.identify_row(event.y)
            col = self.tree.identify_column(event.x)
            if not item: return
            if col == "#1":  # check column
                cur = self.tree.set(item, "check")
                self.tree.set(item, "check", "☑" if cur == "☐" else "☐")
        except Exception as e:
            logging.error(f"خطأ في النقر المزدوج: {e}")
    
    def _toggle_current_check(self):
        try:
            sel = self.tree.selection()
            if not sel: return
            item = sel[0]
            cur = self.tree.set(item, "check")
            self.tree.set(item, "check", "☑" if cur == "☐" else "☐")
        except Exception as e:
            logging.error(f"خطأ في تبديل التحديد: {e}")
    
    def _selected_indices(self) -> List[int]:
        try:
            out = []
            for iid in self.tree.get_children():
                if self.tree.set(iid, "check") == "☑":
                    out.append(int(iid))
            return out
        except Exception as e:
            logging.error(f"خطأ في الحصول على المؤشرات المحددة: {e}")
            return []
    
    # ---------- CRUD ----------
    def _add_or_update(self):
        try:
            name = self.name_var.get().strip()
            subscription_number = self.subscription_number_var.get().strip()  # NEW
            service_provider = self.service_provider_var.get().strip()  # NEW
            date_str = self.date_entry.entry.get().strip()
            recur = self.recur_var.get().strip()
            severe = bool(self.severe_var.get())
            
            # New fields
            try:
                amount = float(self.amount_var.get().strip())
            except:
                amount = 0.0
            currency = self.currency_var.get().strip()
            category = self.category_var.get().strip()
            sound = bool(self.sound_var.get())
            email = self.email_var.get().strip()
            
            if not name:
                Messagebox.show_warning("الرجاء إدخال اسم الاشتراك.", "تنبيه")
                return
            try:
                y,m,d = [int(x) for x in date_str.split("-")]
                due_date = dt.date(y,m,d)
            except Exception:
                Messagebox.show_warning("صيغة التاريخ غير صحيحة.", "تنبيه")
                return
            
            remind_days = self._collect_remind_days()
            
            new_obj = Subscription(
                id=gen_uuid(),
                name=name,
                subscription_number=subscription_number,
                service_provider=service_provider,
                due_date=due_date.isoformat(),
                recurrence=recur if recur in ("none","monthly","yearly") else "none",
                severe_mode=severe,
                remind_days=remind_days,
                amount=amount,
                currency=currency,
                category=category,
                notification_sound=sound,
                notification_email=email
            )
            
            sel = self.tree.selection()
            if sel:
                idx = int(sel[0])
                old = self.subscriptions[idx]
                new_obj.id = old.id
                if old.due_date == new_obj.due_date:
                    new_obj.pre_sent = old.pre_sent
                    new_obj.due_sent_for = old.due_sent_for
                    new_obj.severe_reminder_active = old.severe_reminder_active
                    new_obj.severe_reminder_count = old.severe_reminder_count
                    new_obj.severe_reminder_delay = old.severe_reminder_delay
                    new_obj.severe_reminder_next_time = old.severe_reminder_next_time
                self.subscriptions[idx] = new_obj
            else:
                self.subscriptions.append(new_obj)
            
            self._save_data()
            self._refresh_table()
            Messagebox.show_info("تم حفظ الاشتراك.", "تم")
        except Exception as e:
            logging.error(f"خطأ في إضافة أو تحديث الاشتراك: {e}")
            Messagebox.show_error(f"حدث خطأ: {e}", "خطأ")
    
    def _delete_selected(self):
        try:
            indices = sorted(self._selected_indices(), reverse=True)
            if not indices:
                Messagebox.show_warning("اختر اشتراكًا واحدًا على الأقل (ضع علامة ✓).", "تنبيه")
                return
            if not Messagebox.okcancel("هل تريد حذف العناصر المحددة؟", "تأكيد"):
                return
            for idx in indices:
                self.subscriptions.pop(idx)
            self._save_data()
            self._refresh_table()
        except Exception as e:
            logging.error(f"خطأ في حذف العناصر المحددة: {e}")
            Messagebox.show_error(f"حدث خطأ: {e}", "خطأ")
    
    def _renew_selected(self):
        try:
            indices = self._selected_indices()
            if not indices:
                Messagebox.show_warning("اختر اشتراكًا واحدًا على الأقل (ضع علامة ✓).", "تنبيه")
                return
            updated = 0
            for idx in indices:
                sub = self.subscriptions[idx]
                nxt = sub.next_cycle()
                if nxt:
                    sub.due_date = nxt
                    sub.pre_sent = {}
                    sub.due_sent_for = None
                    sub.severe_reminder_active = False
                    sub.severe_reminder_count = 0
                    sub.severe_reminder_delay = 0
                    sub.severe_reminder_next_time = None
                    updated += 1
            if updated:
                self._save_data()
                self._refresh_table()
                Messagebox.show_info("تم ترحيل مواعيد التجديد للدورة التالية.", "تم")
            else:
                Messagebox.show_info("بعض/كل العناصر بلا تكرار. حدّث التاريخ يدويًا.", "معلومة")
        except Exception as e:
            logging.error(f"خطأ في تجديد العناصر المحددة: {e}")
            Messagebox.show_error(f"حدث خطأ: {e}", "خطأ")
    
    def _test_notification(self):
        try:
            self._show_notification_dialog("اختبار تنبيه", "هذا إشعار تجريبي.", "normal")
        except Exception as e:
            logging.error(f"خطأ في اختبار الإشعار: {e}")
    
    # ---------- Notifications ----------
    def _show_toast(self, title: str, msg: str):
        if self.toaster:
            try:
                self.toaster.show_toast(title, msg, duration=8, threaded=True)
                return
            except Exception as e:
                logging.error(f"Toast notification failed: {e}")
        try:
            # استخدامafter لضمان عرض الرسالة في الخيط الرئيسي
            self.after(0, lambda: Messagebox.show_info(msg, title))
        except Exception as e:
            logging.error(f"[TOAST] {title}: {msg} - Error: {e}")
    
    def _show_notification_dialog(self, title: str, msg: str, notification_type="normal"):
        """Show notification dialog for all notifications"""
        try:
            # Create a temporary subscription for the notification
            temp_sub = Subscription(
                id=gen_uuid(),
                name=title,
                due_date=dt.date.today().isoformat(),
                amount=0.0
            )
            
            dialog = NotificationDialog(self, temp_sub, notification_type)
            self.wait_window(dialog)
        except Exception as e:
            logging.error(f"خطأ في عرض نافذة الإشعار: {e}")
    
    def _show_severe_warning(self, subscription):
        """Show severe warning notification"""
        try:
            dialog = NotificationDialog(self, subscription, "severe")
            self.wait_window(dialog)
            
            if dialog.result == "renewed":
                # Mark as renewed
                subscription.severe_reminder_active = False
                subscription.severe_reminder_count = 0
                self._save_data()
                self._refresh_table()
            elif dialog.result == "snooze":
                # Snooze is already handled in the dialog
                self._save_data()
                self._refresh_table()
        except Exception as e:
            logging.error(f"خطأ في عرض التحذير الشديد: {e}")
    
    # ---------- Background Checker ----------
    def _checker_loop(self):
        while not self._stop_flag.is_set():
            try:
                self._check_once()
            except Exception as e:
                logging.error(f"Checker error: {e}")
            for _ in range(30):  # Check every 30 seconds
                if self._stop_flag.is_set():
                    break
                time.sleep(1)
    
    def _check_once(self):
        try:
            now = dt.datetime.now()
            changed = False
            
            for sub in self.subscriptions:
                try:
                    due = dt.datetime.combine(sub.due_dt, dt.time(0, 0))
                    cycle_key = due.isoformat()
                    
                    # Check if we're within notification hours (10 AM - 8 PM)
                    is_notification_time = 10 <= now.hour < 20
                    
                    # Handle severe reminders (active or should be activated)
                    if self._should_activate_severe_reminder(sub, now, due):
                        if not sub.severe_reminder_active:
                            sub.severe_reminder_active = True
                            sub.severe_reminder_count = 0
                            changed = True
                        
                        # Check if it's time for severe reminder
                        if self._is_time_for_severe_reminder(sub, now):
                            self._show_severe_warning(sub)
                            sub.severe_reminder_count += 1
                            changed = True
                    
                    # Regular reminders only during notification hours
                    elif is_notification_time:
                        # Check regular reminders
                        fired = set(sub.pre_sent.get(cycle_key, []))
                        for d in sub.remind_days:
                            pre_date = due - dt.timedelta(days=int(d))
                            if now.date() >= pre_date.date() and d not in fired:
                                # Show notification dialog instead of toast
                                self._show_notification_dialog(
                                    "تذكير بالتجديد",
                                    f"({sub.name}) يتبقى {d} يوم(أيام) للتجديد في {due.strftime('%Y-%m-%d')}",
                                    "normal"
                                )
                                fired.add(d)
                                changed = True
                        if fired:
                            sub.pre_sent[cycle_key] = sorted(fired)
                        
                        # Check due date reminder
                        if now.date() >= due.date() and sub.due_sent_for != cycle_key:
                            self._show_notification_dialog(
                                "حان وقت التجديد",
                                f"{sub.name} مستحق اليوم ({due.strftime('%Y-%m-%d')})",
                                "daily"
                            )
                            sub.due_sent_for = cycle_key
                            changed = True
                except Exception as e:
                    logging.error(f"Error processing subscription {sub.name}: {e}")
            
            if changed:
                try:
                    self._save_data()
                    self.after(0, self._refresh_table)
                except Exception as e:
                    logging.error(f"Error saving data or refreshing table: {e}")
        except Exception as e:
            logging.error(f"Checker error: {e}")
    
    def _should_activate_severe_reminder(self, sub, now, due):
        """Check if severe reminder should be activated"""
        try:
            days_until_due = (due.date() - now.date()).days
            
            # Activate 7 days before due date for severe mode subscriptions
            if sub.severe_mode and days_until_due <= 7:
                return True
            
            # Activate 1 day before due date for all subscriptions
            if days_until_due <= 1:
                return True
            
            return False
        except Exception as e:
            logging.error(f"Error checking severe reminder activation: {e}")
            return False
    
    def _is_time_for_severe_reminder(self, sub, now):
        """Check if it's time to show severe reminder"""
        try:
            # Check if snooze time has passed
            if sub.severe_reminder_next_time:
                snooze_time = dt.datetime.fromisoformat(sub.severe_reminder_next_time)
                if now < snooze_time:
                    return False
            
            days_until_due = (dt.datetime.combine(sub.due_dt, dt.time(0, 0)) - now).days
            
            # For 7-day severe reminders: every 3 hours
            if sub.severe_mode and days_until_due <= 7:
                return True
            
            # For 1-day severe reminders: every 2 hours
            if days_until_due <= 1:
                return True
            
            return False
        except Exception as e:
            logging.error(f"Error checking severe reminder time: {e}")
            return False
    
    # ---------- Reports ----------
    def _show_monthly_report(self):
        try:
            now = dt.date.today()
            month_start = now.replace(day=1)
            month_end = (month_start + dt.timedelta(days=32)).replace(day=1) - dt.timedelta(days=1)
            
            monthly_subs = [s for s in self.subscriptions if month_start <= s.due_dt <= month_end]
            
            # Calculate totals by currency
            totals = {"SAR": 0.0, "USD": 0.0}
            categories = {}
            
            for s in monthly_subs:
                totals[s.currency] += s.amount
                cat = s.category
                if cat not in categories:
                    categories[cat] = {"SAR": 0.0, "USD": 0.0}
                categories[cat][s.currency] += s.amount
            
            report = f"تقرير {now.strftime('%B %Y')}\n\n"
            report += f"عدد الاشتراكات: {len(monthly_subs)}\n\n"
            report += "الإجمالي حسب العملة:\n"
            report += f"- ريال سعودي: {totals['SAR']:.2f} ر.س\n"
            report += f"- دولار أمريكي: {totals['USD']:.2f} $\n\n"
            
            report += "التفاصيل حسب التصنيف:\n"
            for cat, amounts in categories.items():
                report += f"\n{cat}:\n"
                if amounts["SAR"] > 0:
                    report += f"  - ريال سعودي: {amounts['SAR']:.2f} ر.س\n"
                if amounts["USD"] > 0:
                    report += f"  - دولار أمريكي: {amounts['USD']:.2f} $\n"
            
            report += "\nالاشتراكات:\n"
            for s in monthly_subs:
                report += f"- {s.name}: {s.formatted_amount()} ({s.category})\n"
            
            Messagebox.show_info(report, "التقرير الشهري")
        except Exception as e:
            logging.error(f"خطأ في عرض التقرير الشهري: {e}")
            Messagebox.show_error(f"حدث خطأ في إنشاء التقرير: {e}", "خطأ")
    
    # ---------- Export / Import ----------
    def _pick_path_save(self, defaultext):
        try:
            types = [
                ("CSV (عربي)","*.csv"),
                ("Excel (عربي)","*.xlsx"),
                ("All files","*.*"),
            ]
            return filedialog.asksaveasfilename(defaultextension=defaultext, filetypes=types)
        except Exception as e:
            logging.error(f"خطأ في اختيار مسار الحفظ: {e}")
            return None
    
    def _pick_path_open(self):
        try:
            types = [
                ("CSV (عربي)","*.csv"),
                ("Excel (عربي)","*.xlsx"),
                ("All files","*.*"),
            ]
            return filedialog.askopenfilename(filetypes=types)
        except Exception as e:
            logging.error(f"خطأ في اختيار مسار الفتح: {e}")
            return None
    
    def _export(self, kind: str):
        try:
            indices = self._selected_indices()
            rows = [self.subscriptions[i] for i in indices] if indices else self.subscriptions
            if not rows:
                Messagebox.show_info("لا توجد بيانات للتصدير.", "معلومة")
                return
            
            if kind == "csv":
                path = self._pick_path_save(".csv")
                if not path: return
                headers = ["معرّف","اسم الاشتراك","رقم الاشتراك","مورد الخدمة","تاريخ الاستحقاق","المبلغ","العملة","أيام التذكير","التكرار","وضع شديد","التصنيف"]
                with open(path, "w", encoding="utf-8-sig", newline="") as f:
                    w = csv.writer(f)
                    w.writerow(headers)
                    for s in rows:
                        w.writerow([
                            s.id, s.name, s.subscription_number, s.service_provider,
                            s.due_dt.strftime("%Y-%m-%d"),
                            s.amount, s.currency,
                            ";".join(map(str,s.remind_days)),
                            {"none":"بدون","monthly":"شهري","yearly":"سنوي"}.get(s.recurrence, s.recurrence),
                            "نعم" if s.severe_mode else "لا",
                            s.category
                        ])
                Messagebox.show_info("تم تصدير CSV بالعربية.", "تم")
            
            elif kind == "xlsx":
                if Workbook is None:
                    Messagebox.show_error("openpyxl غير مثبت. ثبّت المتطلبات أولاً.", "خطأ")
                    return
                path = self._pick_path_save(".xlsx")
                if not path: return
                wb = Workbook()
                ws = wb.active
                ws.title = "الاشتراكات"
                headers = ["معرّف","اسم الاشتراك","رقم الاشتراك","مورد الخدمة","تاريخ الاستحقاق","المبلغ","العملة","أيام التذكير","التكرار","وضع شديد","التصنيف"]
                ws.append(headers)
                for s in rows:
                    ws.append([
                        s.id, s.name, s.subscription_number, s.service_provider,
                        s.due_dt.strftime("%Y-%m-%d"),
                        s.amount, s.currency,
                        ";".join(map(str,s.remind_days)),
                        {"none":"بدون","monthly":"شهري","yearly":"سنوي"}.get(s.recurrence, s.recurrence),
                        "نعم" if s.severe_mode else "لا",
                        s.category
                    ])
                wb.save(path)
                Messagebox.show_info("تم تصدير Excel بالعربية.", "تم")
        except Exception as e:
            logging.error(f"خطأ في التصدير: {e}")
            Messagebox.show_error(f"حدث خطأ أثناء التصدير: {e}", "خطأ")
    
    def _export_excel_template(self):
        try:
            if Workbook is None:
                Messagebox.show_error("openpyxl غير مثبت. ثبّت المتطلبات أولاً.", "خطأ")
                return
            path = self._pick_path_save(".xlsx")
            if not path: return
            wb = Workbook()
            ws = wb.active
            ws.title = "الاشتراكات"
            headers = ["معرّف","اسم الاشتراك","رقم الاشتراك","مورد الخدمة","تاريخ الاستحقاق","المبلغ","العملة","أيام التذكير","التكرار","وضع شديد","التصنيف"]
            ws.append(headers)
            # صف مثال
            ws.append(["", "Netflix", "NET123", "Netflix", "2025-09-01", "39.99", "SAR", "7;3;1", "شهري", "نعم", "ترفيه"])
            wb.save(path)
            Messagebox.show_info("تم إنشاء نموذج Excel بالعربية. عبّئه ثم استورده.", "تم")
        except Exception as e:
            logging.error(f"خطأ في إنشاء نموذج Excel: {e}")
            Messagebox.show_error(f"حدث خطأ: {e}", "خطأ")
    
    def _import_from_csv(self):
        try:
            path = self._pick_path_open()
            if not path: return
            self._import_csv_ar(path)
            self._save_data()
            self._refresh_table()
            Messagebox.show_info("تم الاستيراد من CSV بنجاح.", "تم")
        except Exception as e:
            logging.error(f"خطأ في الاستيراد من CSV: {e}")
            Messagebox.show_error(f"فشل الاستيراد:\n{e}", "خطأ")
    
    def _import_from_excel(self):
        try:
            path = self._pick_path_open()
            if not path: return
            self._import_excel_ar(path)
            self._save_data()
            self._refresh_table()
            Messagebox.show_info("تم الاستيراد من Excel بنجاح.", "تم")
        except Exception as e:
            logging.error(f"خطأ في الاستيراد من Excel: {e}")
            Messagebox.show_error(f"فشل الاستيراد:\n{e}", "خطأ")
    
    def _import_any(self):
        try:
            path = self._pick_path_open()
            if not path: return
            ext = os.path.splitext(path)[1].lower()
            if ext == ".csv":
                self._import_csv_ar(path)
            elif ext == ".xlsx":
                self._import_excel_ar(path)
            else:
                Messagebox.show_warning("صيغة غير مدعومة. استخدم CSV/XLSX.", "تنبيه")
                return
            self._save_data()
            self._refresh_table()
            Messagebox.show_info("تم الاستيراد (عربي) بنجاح.", "تم")
        except Exception as e:
            logging.error(f"خطأ في الاستيراد: {e}")
            Messagebox.show_error(f"فشل الاستيراد:\n{e}", "خطأ")
    
    def _merge_in(self, incoming: List[Subscription]):
        try:
            by_id = {s.id: i for i, s in enumerate(self.subscriptions)}
            for s in incoming:
                if s.id and s.id in by_id:
                    self.subscriptions[by_id[s.id]] = s
                else:
                    if not s.id:
                        s.id = gen_uuid()
                    self.subscriptions.append(s)
        except Exception as e:
            logging.error(f"خطأ في دمج الاشتراكات: {e}")
    
    def _arabic_rec_to_code(self, s: str) -> str:
        try:
            s = (s or "").strip()
            mapping = {"بدون": "none", "شهري": "monthly", "سنوي": "yearly"}
            return mapping.get(s, "none")
        except Exception as e:
            logging.error(f"خطأ في تحويل التكرار العربي: {e}")
            return "none"
    
    def _arabic_bool_to_py(self, s: str) -> bool:
        try:
            return str(s).strip() in ("نعم","true","True","1","YES","yes")
        except Exception as e:
            logging.error(f"خطأ في تحويل القيمة المنطقية العربية: {e}")
            return False
    
    def _import_csv_ar(self, path: str):
        try:
            incoming = []
            with open(path, "r", encoding="utf-8-sig") as f:
                r = csv.DictReader(f)
                for row in r:
                    rid = (row.get("معرّف") or "").strip()
                    name = (row.get("اسم الاشتراك") or "").strip()
                    subscription_number = (row.get("رقم الاشتراك") or "").strip()  # NEW
                    service_provider = (row.get("مورد الخدمة") or "").strip()  # NEW
                    dd = (row.get("تاريخ الاستحقاق") or "").strip()
                    amount = (row.get("المبلغ") or "0").strip()
                    currency = (row.get("العملة") or "SAR").strip()
                    rd = (row.get("أيام التذكير") or "").strip()
                    rec = self._arabic_rec_to_code(row.get("التكرار"))
                    sev = self._arabic_bool_to_py(row.get("وضع شديد"))
                    category = (row.get("التصنيف") or "عام").strip()
                    
                    if not name or not dd:
                        continue
                    try:
                        remind_days = [int(x) for x in rd.replace(",", ";").split(";") if x.strip()]
                    except Exception:
                        remind_days = [3]
                    try:
                        amount_val = float(amount)
                    except:
                        amount_val = 0.0
                        
                    if not rid:
                        rid = gen_uuid()
                    incoming.append(Subscription(
                        id=rid, name=name, 
                        subscription_number=subscription_number,
                        service_provider=service_provider,
                        due_date=dd, 
                        recurrence=rec, severe_mode=sev, 
                        remind_days=remind_days, amount=amount_val, 
                        currency=currency, category=category
                    ))
            self._merge_in(incoming)
        except Exception as e:
            logging.error(f"خطأ في استيراد CSV عربي: {e}")
            raise
    
    def _import_excel_ar(self, path: str):
        try:
            if load_workbook is None:
                raise RuntimeError("openpyxl غير مثبت")
            wb = load_workbook(path)
            ws = wb.active
            headers = ["معرّف","اسم الاشتراك","رقم الاشتراك","مورد الخدمة","تاريخ الاستحقاق","المبلغ","العملة","أيام التذكير","التكرار","وضع شديد","التصنيف"]
            # Build header map
            head_row = [cell.value for cell in next(ws.iter_rows(min_row=1, max_row=1))]
            idx = {h: head_row.index(h) for h in headers if h in head_row}
            incoming = []
            for r in ws.iter_rows(min_row=2, values_only=True):
                if not any(r): 
                    continue
                try:
                    rid = (r[idx.get("معرّف", -1)] or "").strip() if idx.get("معرّف") is not None else ""
                    name = (r[idx["اسم الاشتراك"]] or "").strip()
                    subscription_number = (r[idx["رقم الاشتراك"]] or "").strip() if "رقم الاشتراك" in idx else ""  # NEW
                    service_provider = (r[idx["مورد الخدمة"]] or "").strip() if "مورد الخدمة" in idx else ""  # NEW
                    dd = str(r[idx["تاريخ الاستحقاق"]]).strip()
                    amount = str(r[idx["المبلغ"]]).strip() if "المبلغ" in idx else "0"
                    currency = str(r[idx["العملة"]]).strip() if "العملة" in idx else "SAR"
                    rd = str(r[idx["أيام التذكير"]]).strip() if "أيام التذكير" in idx else ""
                    rec_ar = (r[idx["التكرار"]] or "").strip() if "التكرار" in idx else "بدون"
                    sev_ar = (r[idx["وضع شديد"]] or "").strip() if "وضع شديد" in idx else "لا"
                    category = (r[idx["التصنيف"]] or "").strip() if "التصنيف" in idx else "عام"
                except Exception:
                    continue
                if not name or not dd:
                    continue
                try:
                    remind_days = [int(x) for x in rd.replace(",", ";").split(";") if x.strip()]
                except Exception:
                    remind_days = [3]
                try:
                    amount_val = float(amount)
                except:
                    amount_val = 0.0
                    
                if not rid:
                    rid = gen_uuid()
                incoming.append(Subscription(
                    id=rid, name=name, 
                    subscription_number=subscription_number,
                    service_provider=service_provider,
                    due_date=dd,
                    recurrence=self._arabic_rec_to_code(rec_ar),
                    severe_mode=self._arabic_bool_to_py(sev_ar),
                    remind_days=remind_days, amount=amount_val, 
                    currency=currency, category=category
                ))
            self._merge_in(incoming)
        except Exception as e:
            logging.error(f"خطأ في استيراد Excel عربي: {e}")
            raise
    
    # ---------- Developer Tools ----------
    def _show_raw_data(self):
        try:
            raw_window = tb.Toplevel(self)
            raw_window.title("البيانات الخام")
            raw_window.geometry("800x600")
            
            text = tb.Text(raw_window, wrap="none", width=80, height=30)
            text.pack(fill="both", expand=True, padx=10, pady=10)
            
            import json
            text.insert("1.0", json.dumps([asdict(s) for s in self.subscriptions], indent=2, ensure_ascii=False))
            
            tb.Button(raw_window, text="إغلاق", command=raw_window.destroy, bootstyle="danger").pack(pady=10)
        except Exception as e:
            logging.error(f"خطأ في عرض البيانات الخام: {e}")
            Messagebox.show_error(f"حدث خطأ: {e}", "خطأ")
    
    def _reset_settings(self):
        try:
            if not Messagebox.okcancel("هل أنت متأكد من إعادة تعيين جميع الإعدادات؟ سيتم حذف جميع البيانات!", "تحذير"):
                return
            
            # حذف ملفات البيانات
            if os.path.exists(DATA_FILE):
                os.remove(DATA_FILE)
            if os.path.exists(CATEGORIES_FILE):
                os.remove(CATEGORIES_FILE)
            
            # إعادة التعيين للقيم الافتراضية
            self.subscriptions = []
            self.categories = ["عام", "ترفيه", "عمل", "تعليم", "صحة"]
            
            # حفظ البيانات الجديدة
            self._save_data()
            self._save_categories()
            
            # تحديث الواجهة
            self._refresh_category_combobox()
            self._refresh_table()
            
            Messagebox.show_info("تم إعادة تعيين الإعدادات بنجاح.", "تم")
        except Exception as e:
            logging.error(f"فشلت إعادة التعيين: {e}")
            Messagebox.show_error(f"فشلت إعادة التعيين: {e}", "خطأ")
    
    def _show_about(self):
        try:
            about_text = """مدير الاشتراكات v4
تطبيق لإدارة اشتراكاتك وتذكيرك بمواعيد التجديد
المميزات:
- إدارة اشتراكات متعددة
- تذكيرات متقدمة
- دعم العملات (ريال سعودي، دولار أمريكي)
- تصنيفات للاشتراكات
- تقارير شهرية
- تصدير/استيراد البيانات
- نسخ احتياطي تلقائي
- إدارة التصنيفات
- تنبيهات شديدة متقدمة
- أصوات قوية للتنبيهات
- أيقونة نظام مع عرض الأيام المتبقية
- تشغيل في الخلفية
- تشغيل تلقائي مع ويندوز
- عمود رقم الاشتراك
- عمود مورد الخدمة
المطور: NK11011
الإصدار: 4.0.0"""
            Messagebox.show_info(about_text, "حول التطبيق")
        except Exception as e:
            logging.error(f"خطأ في عرض معلومات التطبيق: {e}")
    
    # ---------- Close ----------
    def _on_close(self):
        try:
            global APP_INSTANCE
            APP_INSTANCE = None
            
            self._stop_flag.set()
            self.tray_icon.stop()
            self._save_data()
            self._save_categories()
            self.destroy()
        except Exception as e:
            logging.error(f"خطأ في إغلاق التطبيق: {e}")
            self.destroy()

def main():
    try:
        app = NotifierApp()
        app.mainloop()
    except Exception as e:
        logging.critical(f"تطبيق تعطل: {e}")
        raise

if __name__ == "__main__":
    main()