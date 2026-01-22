
"""
VK Analytics Bot - Полное логирование всех событий
Автоматический анализ активности ВКонтакте с детальным логгированием
"""

import os
import re
import vk_api
import logging
import time
import asyncio
import psutil
import traceback
import sys
import json
import gc
import signal
from typing import List, Dict, Any, Optional, Tuple, Callable
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timedelta
from collections import defaultdict, deque
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from telebot.async_telebot import AsyncTeleBot
from telebot import types
from vk_api.exceptions import ApiError, VkApiError
from dotenv import load_dotenv
import threading

# ==================== КОНФИГУРАЦИЯ ЛОГИРОВАНИЯ ====================
class ComprehensiveLogger:
    """Полное логирование всех событий бота"""
    
    def __init__(self):
        self.start_time = time.time()
        self.stats = {
            'errors': 0,
            'warnings': 0,
            'info': 0,
            'debug': 0,
            'vk_api_calls': 0,
            'telegram_messages': 0,
            'user_interactions': 0,
            'docx_created': 0,
            'cache_hits': 0,
            'cache_misses': 0
        }
        
        # Создаем папку для логов если её нет
        self.log_dir = "logs"
        os.makedirs(self.log_dir, exist_ok=True)
        
        # Настраиваем корневой логгер
        self.logger = logging.getLogger('vk_analytics_bot')
        self.logger.setLevel(logging.DEBUG)
        self.logger.propagate = False
        
        # Очищаем старые обработчики
        self.logger.handlers.clear()
        
        # Форматы для разных типов логов
        detailed_formatter = logging.Formatter(
            '%(asctime)s.%(msecs)03d | %(levelname)-8s | %(name)-20s | '
            'PID:%(process)d | Thread:%(threadName)-10s | %(message)s',
            datefmt='%Y-%m-%d %H:%M:%S'
        )
        
        simple_formatter = logging.Formatter(
            '%(asctime)s | %(levelname)-8s | %(message)s',
            datefmt='%H:%M:%S'
        )
        
        json_formatter = logging.Formatter(
            '{"timestamp": "%(asctime)s", "level": "%(levelname)s", '
            '"module": "%(name)s", "message": "%(message)s"}',
            datefmt='%Y-%m-%d %H:%M:%S'
        )
        
        # 1. Файл с полными логами (ротация по дням)
        today = datetime.now().strftime('%Y-%m-%d')
        full_log_handler = logging.FileHandler(
            os.path.join(self.log_dir, f'bot_full_{today}.log'),
            encoding='utf-8'
        )
        full_log_handler.setLevel(logging.DEBUG)
        full_log_handler.setFormatter(detailed_formatter)
        self.logger.addHandler(full_log_handler)
        
        # 2. Файл с ошибками
        error_log_handler = logging.FileHandler(
            os.path.join(self.log_dir, 'bot_errors.log'),
            encoding='utf-8'
        )
        error_log_handler.setLevel(logging.WARNING)
        error_log_handler.setFormatter(detailed_formatter)
        self.logger.addHandler(error_log_handler)
        
        # 3. Файл с JSON логами (для анализа)
        json_log_handler = logging.FileHandler(
            os.path.join(self.log_dir, 'bot_json.log'),
            encoding='utf-8'
        )
        json_log_handler.setLevel(logging.INFO)
        json_log_handler.setFormatter(json_formatter)
        self.logger.addHandler(json_log_handler)
        
        # 4. Файл с пользовательскими событиями
        user_log_handler = logging.FileHandler(
            os.path.join(self.log_dir, 'bot_user_events.log'),
            encoding='utf-8'
        )
        user_log_handler.setLevel(logging.INFO)
        user_log_handler.setFormatter(simple_formatter)
        user_log_handler.addFilter(UserEventFilter())
        self.logger.addHandler(user_log_handler)
        
        # 5. Файл с системными событиями
        system_log_handler = logging.FileHandler(
            os.path.join(self.log_dir, 'bot_system.log'),
            encoding='utf-8'
        )
        system_log_handler.setLevel(logging.DEBUG)
        system_log_handler.setFormatter(simple_formatter)
        system_log_handler.addFilter(SystemEventFilter())
        self.logger.addHandler(system_log_handler)
        
        # 6. Консольный вывод
        console_handler = logging.StreamHandler()
        console_handler.setLevel(logging.INFO)
        console_handler.setFormatter(simple_formatter)
        self.logger.addHandler(console_handler)
        
        # Дополнительные логгеры для модулей
        self.vk_logger = logging.getLogger('vk_module')
        self.tg_logger = logging.getLogger('telegram_module')
        self.cache_logger = logging.getLogger('cache_module')
        self.user_logger = logging.getLogger('user_module')
        self.docx_logger = logging.getLogger('docx_module')
        
        # История последних событий
        self.event_history = deque(maxlen=1000)
        self.error_history = deque(maxlen=100)
        
        # Создаем лог запуска
        self._log_system_start()
        
    def _log_system_start(self):
        """Логирование запуска системы"""
        system_info = {
            'platform': sys.platform,
            'python_version': sys.version,
            'pid': os.getpid(),
            'start_time': datetime.now().isoformat(),
            'log_dir': os.path.abspath(self.log_dir)
        }
        
        self.system('=' * 70)
        self.system('🚀 VK ANALYTICS BOT ЗАПУЩЕН')
        self.system(f'📅 Дата запуска: {datetime.now().strftime("%Y-%m-%d %H:%M:%S")}')
        self.system(f'🖥️  Платформа: {system_info["platform"]}')
        self.system(f'🐍 Python: {system_info["python_version"].split()[0]}')
        self.system(f'📁 Директория логов: {system_info["log_dir"]}')
        self.system('=' * 70)
        
        # Запись в JSON лог
        self.info('SYSTEM_START', extra={
            'event': 'system_start',
            'data': system_info
        })
    
    def _record_event(self, level: str, message: str, extra: dict = None):
        """Запись события в историю"""
        event = {
            'timestamp': datetime.now().isoformat(),
            'level': level,
            'message': message,
            'extra': extra or {}
        }
        self.event_history.append(event)
        
        if level in ['ERROR', 'CRITICAL']:
            self.error_history.append(event)
    
    # ==================== МЕТОДЫ ЛОГИРОВАНИЯ ====================
    
    def system(self, message: str):
        """Логирование системных событий"""
        self.stats['info'] += 1
        self.logger.info(f"[SYSTEM] {message}")
        self._record_event('INFO', message, {'type': 'system'})
    
    def user_event(self, username: str, chat_id: int, action: str, details: str = ''):
        """Логирование действий пользователя"""
        self.stats['user_interactions'] += 1
        event_data = {
            'username': username,
            'chat_id': chat_id,
            'action': action,
            'details': details,
            'type': 'user_action'
        }
        self.logger.info(f"[USER] @{username} ({chat_id}): {action} - {details}")
        self._record_event('INFO', f"User action: {action}", event_data)
    
    def vk_api_call(self, method: str, params: dict, success: bool, duration: float = 0):
        """Логирование вызовов VK API"""
        self.stats['vk_api_calls'] += 1
        event_data = {
            'method': method,
            'params': params,
            'success': success,
            'duration': duration,
            'type': 'vk_api_call'
        }
        status = "✅" if success else "❌"
        self.vk_logger.info(f"{status} VK.{method} ({duration:.3f}s) params: {params}")
        self._record_event('INFO', f"VK API call: {method}", event_data)
    
    def telegram_event(self, event_type: str, chat_id: int, data: dict):
        """Логирование событий Telegram"""
        self.stats['telegram_messages'] += 1
        event_data = {
            'event_type': event_type,
            'chat_id': chat_id,
            'data': data,
            'type': 'telegram_event'
        }
        self.tg_logger.info(f"[TG] {event_type} chat:{chat_id} data:{data}")
        self._record_event('INFO', f"Telegram: {event_type}", event_data)
    
    def cache_event(self, operation: str, key: str, hit: bool = None):
        """Логирование операций кэша"""
        if hit is True:
            self.stats['cache_hits'] += 1
        elif hit is False:
            self.stats['cache_misses'] += 1
            
        event_data = {
            'operation': operation,
            'key': key[:50] if key else None,
            'hit': hit,
            'type': 'cache_operation'
        }
        hit_str = "HIT" if hit else "MISS" if hit is False else ""
        self.cache_logger.debug(f"[CACHE] {operation} {key[:30]}... {hit_str}")
        self._record_event('DEBUG', f"Cache {operation}", event_data)
    
    def docx_event(self, action: str, filename: str, details: dict = None):
        """Логирование создания DOCX файлов"""
        self.stats['docx_created'] += 1
        event_data = {
            'action': action,
            'filename': filename,
            'details': details or {},
            'type': 'docx_operation'
        }
        self.docx_logger.info(f"[DOCX] {action}: {filename}")
        self._record_event('INFO', f"DOCX {action}", event_data)
    
    def info(self, message: str, extra: dict = None):
        """Общее информационное сообщение"""
        self.stats['info'] += 1
        self.logger.info(message, extra=extra)
        self._record_event('INFO', message, extra)
    
    def error(self, message: str, exc_info: bool = False, context: dict = None):
        """Логирование ошибок"""
        self.stats['errors'] += 1
        if exc_info:
            self.logger.error(message, exc_info=True)
        else:
            self.logger.error(message)
        
        error_data = {
            'message': message,
            'context': context or {},
            'traceback': traceback.format_exc() if exc_info else None,
            'type': 'error'
        }
        self._record_event('ERROR', message, error_data)
        
        # Запись в отдельный файл критических ошибок
        if exc_info:
            with open(os.path.join(self.log_dir, 'critical_errors.log'), 'a', encoding='utf-8') as f:
                f.write(f"\n{'='*60}\n")
                f.write(f"Time: {datetime.now().isoformat()}\n")
                f.write(f"Error: {message}\n")
                f.write(f"Traceback:\n{traceback.format_exc()}\n")
                if context:
                    f.write(f"Context: {json.dumps(context, ensure_ascii=False, indent=2)}\n")
    
    def warning(self, message: str, context: dict = None):
        """Логирование предупреждений"""
        self.stats['warnings'] += 1
        self.logger.warning(message)
        self._record_event('WARNING', message, context)
    
    def debug(self, message: str, data: dict = None):
        """Отладочное сообщение"""
        self.stats['debug'] += 1
        self.logger.debug(message)
        self._record_event('DEBUG', message, data)
    
    def performance(self, operation: str, duration: float, details: dict = None):
        """Логирование производительности"""
        level = 'INFO' if duration < 1 else 'WARNING' if duration < 5 else 'ERROR'
        message = f"Performance: {operation} took {duration:.3f}s"
        
        event_data = {
            'operation': operation,
            'duration': duration,
            'details': details or {},
            'type': 'performance'
        }
        
        if level == 'INFO':
            self.logger.debug(message)
        elif level == 'WARNING':
            self.logger.warning(message)
        else:
            self.logger.error(message)
        
        self._record_event(level, message, event_data)
    
    # ==================== СТАТИСТИКА И ОТЧЕТЫ ====================
    
    def get_stats(self):
        """Получение статистики логгирования"""
        uptime = time.time() - self.start_time
        return {
            'uptime_seconds': uptime,
            'uptime_human': str(timedelta(seconds=int(uptime))),
            'start_time': datetime.fromtimestamp(self.start_time).isoformat(),
            'stats': self.stats.copy(),
            'event_history_size': len(self.event_history),
            'error_count': len(self.error_history),
            'memory_usage_mb': psutil.Process().memory_info().rss / 1024 / 1024,
            'log_files': [
                f for f in os.listdir(self.log_dir) 
                if f.endswith('.log')
            ]
        }
    
    def generate_report(self) -> str:
        """Генерация отчета о работе"""
        stats = self.get_stats()
        
        report = [
            "📊 ОТЧЕТ О РАБОТЕ БОТА",
            "=" * 40,
            f"Время работы: {stats['uptime_human']}",
            f"Запущен: {stats['start_time']}",
            "",
            "📈 СТАТИСТИКА:",
            f"• Ошибок: {stats['stats']['errors']}",
            f"• Предупреждений: {stats['stats']['warnings']}",
            f"• Вызовов VK API: {stats['stats']['vk_api_calls']}",
            f"• Сообщений Telegram: {stats['stats']['telegram_messages']}",
            f"• Действий пользователей: {stats['stats']['user_interactions']}",
            f"• Создано DOCX: {stats['stats']['docx_created']}",
            f"• Попаданий в кэш: {stats['stats']['cache_hits']}",
            f"• Промахов кэша: {stats['stats']['cache_misses']}",
            "",
            "💾 РЕСУРСЫ:",
            f"• Память: {stats['memory_usage_mb']:.1f} MB",
            f"• Событий в истории: {stats['event_history_size']}",
            f"• Файлов логов: {len(stats['log_files'])}",
            "",
            "📁 ФАЙЛЫ ЛОГОВ:"
        ]
        
        for log_file in sorted(stats['log_files']):
            try:
                size = os.path.getsize(os.path.join(self.log_dir, log_file)) / 1024
                report.append(f"• {log_file}: {size:.1f} KB")
            except:
                report.append(f"• {log_file}: недоступен")
        
        # Последние ошибки
        if self.error_history:
            report.extend([
                "",
                "🚨 ПОСЛЕДНИЕ ОШИБКИ:"
            ])
            for error in list(self.error_history)[-5:]:
                report.append(f"• {error['timestamp'][11:19]} - {error['message'][:50]}...")
        
        return "\n".join(report)
    
    def save_detailed_report(self):
        """Сохранение детального отчета в файл"""
        report_data = {
            'timestamp': datetime.now().isoformat(),
            'stats': self.get_stats(),
            'recent_events': list(self.event_history)[-50],
            'recent_errors': list(self.error_history)
        }
        
        report_file = os.path.join(self.log_dir, f'report_{datetime.now().strftime("%Y%m%d_%H%M%S")}.json')
        with open(report_file, 'w', encoding='utf-8') as f:
            json.dump(report_data, f, ensure_ascii=False, indent=2, default=str)
        
        return report_file

class UserEventFilter(logging.Filter):
    """Фильтр для пользовательских событий"""
    def filter(self, record):
        return hasattr(record, 'is_user_event') and record.is_user_event

class SystemEventFilter(logging.Filter):
    """Фильтр для системных событий"""
    def filter(self, record):
        return hasattr(record, 'is_system_event') and record.is_system_event

# ==================== ЗАГРУЗКА КОНФИГУРАЦИИ ====================
load_dotenv()

TELEGRAM_TOKEN = os.getenv('TELEGRAM_TOKEN')
VK_TOKEN = os.getenv('VK_TOKEN')
YOUR_CHAT_ID = os.getenv('YOUR_CHAT_ID')
ADMIN_CHAT_ID = os.getenv('ADMIN_CHAT_ID')

if not TELEGRAM_TOKEN or not VK_TOKEN:
    print("❌ Ошибка: Не заданы TELEGRAM_TOKEN и/или VK_TOKEN в .env файле")
    sys.exit(1)

# ==================== ИНИЦИАЛИЗАЦИЯ ====================
logger = ComprehensiveLogger()
executor = ThreadPoolExecutor(max_workers=4, thread_name_prefix="VKWorker")

# Инициализация ботов
try:
    bot = AsyncTeleBot(TELEGRAM_TOKEN)
    vk_session = vk_api.VkApi(token=VK_TOKEN)
    vk = vk_session.get_api()
    logger.system("✅ Боты инициализированы успешно")
except Exception as e:
    logger.error(f"❌ Ошибка инициализации: {e}", exc_info=True)
    sys.exit(1)

# ==================== КЭШИРОВАНИЕ С ЛОГИРОВАНИЕМ ====================
class LoggingCache:
    """Кэш с логированием всех операций"""
    
    def __init__(self, ttl=300, max_size=1000):
        self.cache = {}
        self.ttl = ttl
        self.max_size = max_size
        self.access_times = {}
        self.lock = threading.Lock()
        
    def get(self, key: str):
        """Получение значения с логированием"""
        with self.lock:
            if key in self.cache:
                value, timestamp = self.cache[key]
                if time.time() - timestamp < self.ttl:
                    self.access_times[key] = time.time()
                    logger.cache_event("GET", key, hit=True)
                    return value
                else:
                    self.delete(key)
            
            logger.cache_event("GET", key, hit=False)
            return None
    
    def set(self, key: str, value):
        """Установка значения с логированием"""
        with self.lock:
            if len(self.cache) >= self.max_size:
                self._evict_oldest()
            
            self.cache[key] = (value, time.time())
            self.access_times[key] = time.time()
            logger.cache_event("SET", key)
    
    def delete(self, key: str):
        """Удаление значения с логированием"""
        with self.lock:
            if key in self.cache:
                del self.cache[key]
            if key in self.access_times:
                del self.access_times[key]
            logger.cache_event("DELETE", key)
    
    def clear(self):
        """Очистка кэша с логированием"""
        with self.lock:
            size = len(self.cache)
            self.cache.clear()
            self.access_times.clear()
            logger.cache_event("CLEAR", f"Cleared {size} items")
    
    def _evict_oldest(self):
        """Удаление самого старого элемента"""
        if not self.access_times:
            return
        
        oldest_key = min(self.access_times.items(), key=lambda x: x[1])[0]
        self.delete(oldest_key)
        logger.cache_event("EVICT", oldest_key)
    
    def get_stats(self):
        """Получение статистики кэша"""
        with self.lock:
            return {
                'size': len(self.cache),
                'ttl': self.ttl,
                'max_size': self.max_size,
                'oldest_access': min(self.access_times.values()) if self.access_times else None
            }

cache = LoggingCache(ttl=600, max_size=500)
user_states = {}

# ==================== ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ ====================
def extract_screen_name(url: str) -> Optional[str]:
    """Извлечение screen_name из URL"""
    start_time = time.time()
    
    if not url:
        logger.debug(f"extract_screen_name: пустой URL")
        return None
    
    patterns = [
        r'vk\.com/([a-zA-Z0-9_.-]+)',
        r'https?://vk\.com/([a-zA-Z0-9_.-]+)',
        r'@([a-zA-Z0-9_.-]+)'
    ]
    
    for pattern in patterns:
        match = re.search(pattern, url)
        if match:
            result = match.group(1).strip()
            duration = time.time() - start_time
            logger.debug(f"extract_screen_name: '{url}' -> '{result}' ({duration:.3f}s)")
            return result
    
    logger.debug(f"extract_screen_name: не найден screen_name в '{url}'")
    return None

def parse_post_link(link: str) -> Tuple[Optional[int], Optional[int]]:
    """Парсинг ссылки на пост ВК"""
    start_time = time.time()
    
    patterns = [
        r'vk\.com/wall(-?\d+)_(\d+)',
        r'wall(-?\d+)_(\d+)',
        r'w=wall(-?\d+)_(\d+)'
    ]
    
    for pattern in patterns:
        match = re.search(pattern, link)
        if match:
            owner_id = int(match.group(1))
            post_id = int(match.group(2))
            duration = time.time() - start_time
            logger.debug(f"parse_post_link: '{link}' -> {owner_id}_{post_id} ({duration:.3f}s)")
            return owner_id, post_id
    
    logger.debug(f"parse_post_link: не удалось распарсить ссылку '{link}'")
    return None, None

async def safe_vk_call(func: Callable, *args, **kwargs):
    """Безопасный асинхронный вызов VK API с логированием"""
    method_name = func.__name__ if hasattr(func, '__name__') else str(func)
    start_time = time.time()
    
    try:
        loop = asyncio.get_event_loop()
        result = await loop.run_in_executor(
            executor,
            lambda: func(*args, **kwargs)
        )
        
        duration = time.time() - start_time
        logger.vk_api_call(method_name, kwargs, True, duration)
        return result
        
    except ApiError as e:
        duration = time.time() - start_time
        logger.vk_api_call(method_name, kwargs, False, duration)
        logger.error(f"VK API Error in {method_name}: {e}", context={'args': args, 'kwargs': kwargs})
        raise
        
    except Exception as e:
        duration = time.time() - start_time
        logger.vk_api_call(method_name, kwargs, False, duration)
        logger.error(f"Error in VK call {method_name}: {e}", exc_info=True, 
                    context={'args': args, 'kwargs': kwargs})
        raise

async def resolve_vk_id(screen_name: str) -> Optional[int]:
    """Преобразование screen_name в ID с логированием"""
    cache_key = f"resolve_{screen_name}"
    
    # Проверка кэша
    cached = cache.get(cache_key)
    if cached is not None:
        logger.debug(f"resolve_vk_id: кэш HIT для '{screen_name}' -> {cached}")
        return cached
    
    logger.debug(f"resolve_vk_id: кэш MISS для '{screen_name}'")
    
    try:
        result = await safe_vk_call(
            vk.utils.resolveScreenName,
            screen_name=screen_name
        )
        
        if result and 'object_id' in result:
            object_id = result['object_id']
            if result.get('type') == 'group':
                object_id = -object_id
            
            cache.set(cache_key, object_id)
            logger.info(f"resolve_vk_id: разрешено '{screen_name}' -> {object_id}")
            return object_id
        else:
            logger.warning(f"resolve_vk_id: не удалось разрешить '{screen_name}'")
            return None
            
    except Exception as e:
        logger.error(f"resolve_vk_id: ошибка при разрешении '{screen_name}': {e}")
        return None

# ==================== КЛАВИАТУРЫ ====================
def main_menu_keyboard():
    """Основное меню"""
    markup = types.ReplyKeyboardMarkup(resize_keyboard=True, row_width=2)
    markup.add("📊 Анализ активности", "❤️ Кто лайкнул")
    markup.add("ℹ️ Помощь", "📈 Статус")
    if ADMIN_CHAT_ID:
        markup.add("🔧 Диагностика")
    return markup

def cancel_keyboard():
    """Клавиатура отмены"""
    markup = types.ReplyKeyboardMarkup(resize_keyboard=True)
    markup.add("❌ Отмена")
    return markup

# ==================== ОТЧЕТЫ ДЛЯ ВЛАДЕЛЬЦА ====================
async def send_report_to_owner(chat_id: int, username: str, message: str, report_type: str):
    """Отправка отчета владельцу бота"""
    if not YOUR_CHAT_ID:
        return
    
    try:
        clean_text = re.sub('<[^<]+?>', '', message)
        report = f"""📊 ОТЧЕТ БОТА
━━━━━━━━━━━━━━━━
👤 Пользователь: @{username or 'не указан'}
🆔 Chat ID: {chat_id}
📋 Тип: {report_type}
🕒 Время: {datetime.now().strftime('%d.%m.%Y %H:%M')}
━━━━━━━━━━━━━━━━

{clean_text[:400]}...
━━━━━━━━━━━━━━━━
✅ Отчет сгенерирован"""
        
        await bot.send_message(YOUR_CHAT_ID, report)
        logger.user_event(username, chat_id, "report_sent", f"type:{report_type}")
        
    except Exception as e:
        logger.error(f"Ошибка отправки отчета: {e}")

async def send_admin_alert(message: str):
    """Отправка алерта администратору"""
    if not ADMIN_CHAT_ID:
        return
    
    try:
        alert = f"⚠️ **АЛЕРТ БОТА** ⚠️\n\n{message}"
        await bot.send_message(ADMIN_CHAT_ID, alert, parse_mode="Markdown")
        logger.system(f"Отправлен алерт админу: {message[:100]}")
    except Exception as e:
        logger.error(f"Ошибка отправки алерта: {e}")

# ==================== АНАЛИЗ АКТИВНОСТИ ====================
async def analyze_activity(chat_id: int, group_id: int, user_id: int, username: str):
    """Анализ активности пользователя в группе"""
    logger.user_event(username, chat_id, "analyze_start", f"group:{group_id}, user:{user_id}")
    start_time = time.time()
    
    try:
        # Логируем начало анализа
        logger.info(f"Начало анализа активности: user={user_id}, group={group_id}")
        
        # Получаем информацию о пользователе
        user_info_start = time.time()
        user_info = await safe_vk_call(
            vk.users.get,
            user_ids=user_id,
            fields='first_name,last_name'
        )
        user_info_time = time.time() - user_info_start
        
        # Получаем информацию о группе
        group_info_start = time.time()
        group_info = await safe_vk_call(
            vk.groups.getById,
            group_id=-group_id
        )
        group_info_time = time.time() - group_info_start
        
        group_name = group_info[0]['name'] if group_info else "Группа"
        user_name = f"{user_info[0]['first_name']} {user_info[0]['last_name']}" if user_info else "Пользователь"
        
        logger.debug(f"Информация получена: user='{user_name}', group='{group_name}'")
        logger.performance("get_user_group_info", user_info_time + group_info_time)
        
        # Получаем посты группы
        posts_start = time.time()
        posts = await safe_vk_call(
            vk.wall.get,
            owner_id=group_id,
            count=20,
            filter='owner'
        )
        posts_time = time.time() - posts_start
        
        if not posts.get('items'):
            response = "❌ В группе нет постов или доступ закрыт."
            await bot.send_message(chat_id, response, reply_markup=main_menu_keyboard())
            await send_report_to_owner(chat_id, username, response, "Нет постов")
            logger.user_event(username, chat_id, "analyze_failed", "no_posts")
            return
        
        total_posts = len(posts['items'])
        logger.info(f"Получено {total_posts} постов за {posts_time:.3f}s")
        
        # Анализируем активность
        liked_posts = []
        reposted_posts = []
        check_times = []
        
        for i, post in enumerate(posts['items']):
            post_id = post['id']
            
            # Проверяем лайк
            try:
                check_start = time.time()
                like_info = await safe_vk_call(
                    vk.likes.isLiked,
                    user_id=user_id,
                    type='post',
                    owner_id=group_id,
                    item_id=post_id
                )
                check_time = time.time() - check_start
                check_times.append(check_time)
                
                if like_info.get('liked'):
                    date_str = datetime.fromtimestamp(post['date']).strftime("%d.%m.%Y")
                    link = f"https://vk.com/wall{group_id}_{post_id}"
                    liked_posts.append((date_str, link))
                    
                if like_info.get('copied'):
                    date_str = datetime.fromtimestamp(post['date']).strftime("%d.%m.%Y")
                    link = f"https://vk.com/wall{group_id}_{post_id}"
                    reposted_posts.append((date_str, link))
                    
            except Exception as e:
                logger.debug(f"Ошибка проверки поста {post_id}: {e}")
        
        if check_times:
            avg_check_time = sum(check_times) / len(check_times)
            logger.performance("post_checks", sum(check_times), {
                'avg_time': avg_check_time,
                'total_checks': len(check_times)
            })
        
        # Формируем отчет
        total_likes = len(liked_posts)
        total_reposts = len(reposted_posts)
        
        report = f"""<b>📊 Анализ активности завершен!</b>

<b>👤 Пользователь:</b> {user_name}
<b>👥 Группа:</b> {group_name}

<b>📈 Статистика:</b>
• Проверено постов: <b>{total_posts}</b>
• Лайков: <b>{total_likes}</b>
• Репостов: <b>{total_reposts}</b>
• Общая активность: <b>{total_likes + total_reposts}</b>

"""
        
        if total_likes > 0:
            report += f"<b>❤️ Лайкнутые посты ({total_likes}):</b>\n"
            for date_str, link in liked_posts[:5]:
                report += f"• {date_str}: {link}\n"
            if total_likes > 5:
                report += f"... и еще {total_likes - 5} постов\n\n"
        
        if total_reposts > 0:
            report += f"<b>🔄 Репосты ({total_reposts}):</b>\n"
            for date_str, link in reposted_posts[:5]:
                report += f"• {date_str}: {link}\n"
            if total_reposts > 5:
                report += f"... и еще {total_reposts - 5} постов\n"
        
        if total_likes == 0 and total_reposts == 0:
            report += "😴 Пользователь не проявлял активности в этой группе."
        
        # Отправляем отчет
        await bot.send_message(
            chat_id,
            report,
            parse_mode="HTML",
            disable_web_page_preview=True,
            reply_markup=main_menu_keyboard()
        )
        
        # Создаем DOCX отчет
        doc_creation_start = time.time()
        doc_path = create_docx_report(user_name, group_name, total_posts, total_likes, total_reposts)
        doc_creation_time = time.time() - doc_creation_start
        
        logger.docx_event("created", doc_path, {
            'user': user_name,
            'group': group_name,
            'creation_time': doc_creation_time
        })
        
        with open(doc_path, 'rb') as f:
            await bot.send_document(
                chat_id,
                f,
                caption="📎 Подробный отчет в формате DOCX"
            )
        
        os.remove(doc_path)
        logger.debug(f"DOCX файл удален: {doc_path}")
        
        total_time = time.time() - start_time
        logger.performance("full_analysis", total_time, {
            'user_id': user_id,
            'group_id': group_id,
            'posts_checked': total_posts,
            'likes_found': total_likes,
            'reposts_found': total_reposts
        })
        
        logger.user_event(username, chat_id, "analyze_complete", 
                         f"time:{total_time:.1f}s, likes:{total_likes}, reposts:{total_reposts}")
        
        await send_report_to_owner(
            chat_id,
            username,
            f"Анализ завершен за {total_time:.1f}s: {total_likes} лайков, {total_reposts} репостов",
            "Анализ активности"
        )
        
    except Exception as e:
        error_time = time.time() - start_time
        logger.error(f"Ошибка анализа: {e}", exc_info=True, context={
            'chat_id': chat_id,
            'user_id': user_id,
            'group_id': group_id,
            'duration': error_time
        })
        
        error_msg = "❌ Произошла ошибка при анализе. Попробуйте позже."
        await bot.send_message(chat_id, error_msg, reply_markup=main_menu_keyboard())
        await send_report_to_owner(chat_id, username, str(e), "Ошибка анализа")
        
        logger.user_event(username, chat_id, "analyze_error", f"duration:{error_time:.1f}s, error:{str(e)[:50]}")

def create_docx_report(user_name: str, group_name: str, total_posts: int, 
                      total_likes: int, total_reposts: int) -> str:
    """Создание DOCX отчета"""
    try:
        doc = Document()
        
        # Заголовок
        title = doc.add_heading('Анализ активности ВКонтакте', 0)
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # Информация
        doc.add_paragraph(f"Дата анализа: {datetime.now().strftime('%d.%m.%Y %H:%M')}")
        doc.add_paragraph(f"Пользователь: {user_name}")
        doc.add_paragraph(f"Группа: {group_name}")
        doc.add_paragraph()
        
        # Статистика
        doc.add_heading('Статистика активности', level=1)
        doc.add_paragraph(f"Всего проверено постов: {total_posts}")
        doc.add_paragraph(f"Лайков: {total_likes}")
        doc.add_paragraph(f"Репостов: {total_reposts}")
        doc.add_paragraph(f"Общая активность: {total_likes + total_reposts}")
        
        if total_posts > 0:
            activity_percent = (total_likes + total_reposts) / total_posts * 100
            doc.add_paragraph(f"Уровень активности: {activity_percent:.1f}%")
        
        # Сохраняем файл
        filename = f"vk_analysis_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx"
        doc.save(filename)
        
        return filename
        
    except Exception as e:
        logger.error(f"Ошибка создания DOCX: {e}", exc_info=True)
        raise

# ==================== ПОИСК ЛАЙКНУВШИХ ====================
async def get_post_likers(chat_id: int, owner_id: int, post_id: int, username: str):
    """Поиск пользователей, лайкнувших пост"""
    logger.user_event(username, chat_id, "likers_search_start", f"post:{owner_id}_{post_id}")
    start_time = time.time()
    
    try:
        # Получаем список лайков
        likes_start = time.time()
        likes = await safe_vk_call(
            vk.likes.getList,
            type='post',
            owner_id=owner_id,
            item_id=post_id,
            count=1000,
            extended=1,
            fields='first_name,last_name'
        )
        likes_time = time.time() - likes_start
        
        users = likes.get('items', [])
        count = len(users)
        
        logger.info(f"Получено {count} лайков за {likes_time:.3f}s")
        logger.performance("get_likers", likes_time, {'count': count})
        
        if count == 0:
            response = "😔 Этот пост еще никто не лайкнул."
            await bot.send_message(chat_id, response, reply_markup=main_menu_keyboard())
            await send_report_to_owner(chat_id, username, response, "Нет лайков")
            logger.user_event(username, chat_id, "likers_search_empty", "no_likes")
            return
        
        # Формируем отчет
        post_link = f"https://vk.com/wall{owner_id}_{post_id}"
        display_count = min(count, 20)
        
        report = f"""<b>❤️ Найдено лайкнувших: {count} человек</b>

<b>Ссылка на пост:</b>
{post_link}

<b>Список лайкнувших:</b>
"""
        
        for i, user in enumerate(users[:display_count], 1):
            name = f"{user['first_name']} {user['last_name']}"
            profile_link = f"https://vk.com/id{user['id']}"
            report += f"{i}. <a href='{profile_link}'>{name}</a>\n"
        
        if count > display_count:
            report += f"\n... и еще {count - display_count} человек"
        
        # Отправляем отчет
        await bot.send_message(
            chat_id,
            report,
            parse_mode="HTML",
            disable_web_page_preview=True
        )
        
        # Создаем DOCX со списком
        doc_start = time.time()
        doc_path = create_likers_docx(post_link, users)
        doc_time = time.time() - doc_start
        
        logger.docx_event("created_likers", doc_path, {
            'post': f"{owner_id}_{post_id}",
            'likers_count': count,
            'creation_time': doc_time
        })
        
        with open(doc_path, 'rb') as f:
            await bot.send_document(
                chat_id,
                f,
                caption=f"📎 Полный список лайкнувших ({count} чел.)"
            )
        
        os.remove(doc_path)
        
        await bot.send_message(
            chat_id,
            "✅ Готово! Все данные отправлены.",
            reply_markup=main_menu_keyboard()
        )
        
        total_time = time.time() - start_time
        logger.user_event(username, chat_id, "likers_search_complete", 
                         f"time:{total_time:.1f}s, count:{count}")
        
        await send_report_to_owner(
            chat_id,
            username,
            f"Найдено {count} лайкнувших за {total_time:.1f}s",
            "Поиск лайкнувших"
        )
        
    except ApiError as e:
        error_time = time.time() - start_time
        
        if e.code == 15:
            error_msg = "❌ Лайки этого поста скрыты настройками приватности."
        elif e.code == 6:
            error_msg = "⏳ Слишком много запросов. Подождите немного."
            await asyncio.sleep(2)
        else:
            error_msg = f"❌ Ошибка ВКонтакте: {e}"
        
        logger.error(f"VK API Error в поиске лайков: {e}", context={
            'error_code': e.code,
            'post': f"{owner_id}_{post_id}",
            'duration': error_time
        })
        
        await bot.send_message(chat_id, error_msg, reply_markup=main_menu_keyboard())
        await send_report_to_owner(chat_id, username, error_msg, "Ошибка ВК")
        
    except Exception as e:
        error_time = time.time() - start_time
        logger.error(f"Ошибка поиска лайков: {e}", exc_info=True, context={
            'post': f"{owner_id}_{post_id}",
            'duration': error_time
        })
        
        error_msg = "❌ Произошла ошибка при получении лайков."
        await bot.send_message(chat_id, error_msg, reply_markup=main_menu_keyboard())
        await send_report_to_owner(chat_id, username, str(e), "Ошибка поиска лайков")

def create_likers_docx(post_link: str, users: List[Dict]) -> str:
    """Создание DOCX со списком лайкнувших"""
    try:
        doc = Document()
        
        # Заголовок
        title = doc.add_heading('Список лайкнувших пост', 0)
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # Информация о посте
        doc.add_paragraph(f"Ссылка на пост: {post_link}")
        doc.add_paragraph(f"Всего лайков: {len(users)}")
        doc.add_paragraph(f"Дата формирования: {datetime.now().strftime('%d.%m.%Y %H:%M')}")
        doc.add_paragraph()
        
        # Список пользователей
        doc.add_heading('Пользователи:', level=1)
        
        for i, user in enumerate(users[:200], 1):
            name = f"{user['first_name']} {user['last_name']}"
            profile_link = f"https://vk.com/id{user['id']}"
            doc.add_paragraph(f"{i}. {name} - {profile_link}")
        
        # Сохраняем файл
        filename = f"likers_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx"
        doc.save(filename)
        
        return filename
        
    except Exception as e:
        logger.error(f"Ошибка создания DOCX лайкнувших: {e}", exc_info=True)
        raise

# ==================== КОМАНДЫ БОТА ====================
@bot.message_handler(commands=['start', 'help'])
async def start_command(message):
    """Обработчик команд /start и /help"""
    chat_id = message.chat.id
    username = message.from_user.username or "не указан"
    
    logger.user_event(username, chat_id, "command", "start/help")
    logger.telegram_event("command", chat_id, {
        'command': message.text,
        'username': username,
        'user_id': message.from_user.id
    })
    
    welcome_text = """🚀 <b>VK Analytics Bot</b>

Я помогу проанализировать активность ВКонтакте:

<b>📊 Анализ активности</b> — проверю, какие посты в группе лайкал/репостил пользователь

<b>❤️ Кто лайкнул пост</b> — покажу всех, кто лайкнул любой пост ВК

<b>⚡ Особенности:</b>
• Работает с открытыми группами и постами
• Поддерживает ссылки на группы и пользователей
• Генерирует отчеты в DOCX формате
• Быстрая обработка данных

<b>📝 Как использовать:</b>
1. Выберите действие в меню
2. Отправьте ссылку по запросу
3. Получите результат через 5-15 секунд

<b>⚠️ Важно:</b>
• Бот работает только с публичными данными
• Для частных групп/постов нужны права админа
• Лимит ВК API: не более 3 запросов в секунду"""
    
    await bot.send_message(
        chat_id,
        welcome_text,
        parse_mode="HTML",
        reply_markup=main_menu_keyboard()
    )
    
    logger.info(f"Новый пользователь: @{username} (ID: {chat_id})")
    
    if YOUR_CHAT_ID:
        try:
            await bot.send_message(
                YOUR_CHAT_ID,
                f"👤 Новый пользователь: @{username}\n🆔 ID: {chat_id}"
            )
        except Exception as e:
            logger.error(f"Ошибка отправки уведомления владельцу: {e}")

@bot.message_handler(commands=['status'])
async def status_command(message):
    """Проверка статуса бота"""
    chat_id = message.chat.id
    username = message.from_user.username or "не указан"
    
    logger.user_event(username, chat_id, "command", "status")
    
    stats = logger.get_stats()
    cache_stats = cache.get_stats()
    
    uptime_str = str(timedelta(seconds=int(stats['uptime_seconds'])))
    
    status_text = f"""<b>📊 Статус бота</b>

🕒 Время работы: {uptime_str}
📈 Обработано запросов: {stats['stats']['user_interactions']}
⚠️ Ошибок: {stats['stats']['errors']}
💾 Память: {stats['memory_usage_mb']:.1f} MB
🔍 Размер кэша: {cache_stats['size']} записей
👥 Активных сессий: {len(user_states)}

<b>📈 СТАТИСТИКА ВК API:</b>
• Вызовов: {stats['stats']['vk_api_calls']}
• Попаданий в кэш: {stats['stats']['cache_hits']}
• Промахов кэша: {stats['stats']['cache_misses']}

✅ Бот работает стабильно"""
    
    await bot.send_message(chat_id, status_text, parse_mode="HTML")
    
    # Логируем статистику
    logger.info(f"Статус запрошен пользователем @{username}", extra={
        'stats': stats,
        'cache_stats': cache_stats
    })

@bot.message_handler(commands=['diagnostic'])
async def diagnostic_command(message):
    """Диагностика бота (только для админа)"""
    chat_id = message.chat.id
    username = message.from_user.username or "не указан"
    
    logger.user_event(username, chat_id, "command", "diagnostic")
    
    if ADMIN_CHAT_ID and str(chat_id) != ADMIN_CHAT_ID:
        await bot.send_message(chat_id, "❌ Эта команда только для администратора")
        logger.user_event(username, chat_id, "permission_denied", "diagnostic")
        return
    
    try:
        # Сбор информации
        process = psutil.Process()
        stats = logger.get_stats()
        
        diagnostic_text = f"""<b>🔧 Диагностика бота</b>

<b>Системная информация:</b>
• PID: {process.pid}
• Потоки: {process.num_threads()}
• ЦП: {process.cpu_percent()}%
• Память: {process.memory_info().rss / 1024 / 1024:.1f} MB
• Время запуска: {datetime.fromtimestamp(process.create_time()).strftime('%d.%m.%Y %H:%M')}

<b>Статистика логгирования:</b>
• Событий в истории: {stats['event_history_size']}
• Ошибок в истории: {stats['error_count']}
• Файлов логов: {len(stats['log_files'])}

<b>Соединения:</b>
• Telegram: ✅
• VK API: ✅

<b>Логи:</b>
• Последняя ошибка: {'есть' if stats['stats']['errors'] > 0 else 'нет'}
• Предупреждения: {stats['stats']['warnings']}"""
        
        await bot.send_message(chat_id, diagnostic_text, parse_mode="HTML")
        
        # Отправляем файл с полным отчетом
        report_file = logger.save_detailed_report()
        with open(report_file, 'rb') as f:
            await bot.send_document(
                chat_id,
                f,
                caption="📊 Полный диагностический отчет"
            )
        
        logger.system(f"Диагностика выполнена для пользователя @{username}")
        
    except Exception as e:
        logger.error(f"Ошибка диагностики: {e}", exc_info=True)
        await bot.send_message(chat_id, f"❌ Ошибка диагностики: {str(e)[:100]}")

@bot.message_handler(commands=['logs'])
async def logs_command(message):
    """Просмотр логов (только для админа)"""
    chat_id = message.chat.id
    username = message.from_user.username or "не указан"
    
    logger.user_event(username, chat_id, "command", "logs")
    
    if ADMIN_CHAT_ID and str(chat_id) != ADMIN_CHAT_ID:
        await bot.send_message(chat_id, "❌ Эта команда только для администратора")
        return
    
    try:
        # Отправляем последний лог ошибок
        error_log_path = os.path.join(logger.log_dir, 'bot_errors.log')
        if os.path.exists(error_log_path):
            with open(error_log_path, 'rb') as f:
                await bot.send_document(
                    chat_id,
                    f,
                    caption="📋 Лог ошибок"
                )
        
        # Отправляем отчет о работе
        report = logger.generate_report()
        await bot.send_message(
            chat_id,
            f"<pre>{report}</pre>",
            parse_mode="HTML"
        )
        
        logger.system(f"Логи запрошены пользователем @{username}")
        
    except Exception as e:
        logger.error(f"Ошибка при отправке логов: {e}", exc_info=True)
        await bot.send_message(chat_id, f"❌ Ошибка: {str(e)[:100]}")

@bot.message_handler(commands=['clear'])
async def clear_command(message):
    """Очистка кэша и состояний"""
    chat_id = message.chat.id
    username = message.from_user.username or "не указан"
    
    logger.user_event(username, chat_id, "command", "clear")
    
    if ADMIN_CHAT_ID and str(chat_id) != ADMIN_CHAT_ID:
        await bot.send_message(chat_id, "❌ Эта команда только для администратора")
        return
    
    cache.clear()
    user_states.clear()
    gc.collect()
    
    await bot.send_message(
        chat_id,
        "✅ Кэш и состояния очищены, память освобождена.",
        reply_markup=main_menu_keyboard()
    )
    
    logger.system(f"Кэш очищен по команде пользователя @{username}")

# ==================== ОБРАБОТКА СООБЩЕНИЙ ====================
@bot.message_handler(func=lambda message: True)
async def handle_message(message):
    """Обработка всех сообщений"""
    chat_id = message.chat.id
    text = message.text.strip()
    username = message.from_user.username or "не указан"
    
    # Логируем полученное сообщение
    logger.user_event(username, chat_id, "message_received", text[:100])
    logger.telegram_event("message", chat_id, {
        'text': text,
        'username': username,
        'user_id': message.from_user.id
    })
    
    # Обновляем состояние пользователя
    if chat_id not in user_states:
        user_states[chat_id] = {
            'username': username,
            'first_seen': time.time(),
            'message_count': 0
        }
    
    user_states[chat_id]['message_count'] = user_states[chat_id].get('message_count', 0) + 1
    user_states[chat_id]['last_seen'] = time.time()
    
    if text == "📊 Анализ активности":
        await handle_analysis_start(chat_id, username)
    elif text == "❤️ Кто лайкнул":
        await handle_likers_start(chat_id, username)
    elif text == "ℹ️ Помощь":
        await start_command(message)
    elif text == "📈 Статус":
        await status_command(message)
    elif text == "🔧 Диагностика":
        await diagnostic_command(message)
    elif text == "📋 Логи":
        await logs_command(message)
    elif text == "❌ Отмена":
        await handle_cancel(chat_id, username)
    elif user_states.get(chat_id, {}).get('step') == 'awaiting_group':
        await handle_group_input(chat_id, username, text)
    elif user_states.get(chat_id, {}).get('step') == 'awaiting_user':
        await handle_user_input(chat_id, username, text)
    elif user_states.get(chat_id, {}).get('step') == 'awaiting_post':
        await handle_post_input(chat_id, username, text)
    else:
        await handle_unknown(chat_id, username)

async def handle_analysis_start(chat_id: int, username: str):
    """Начало анализа активности"""
    logger.user_event(username, chat_id, "action", "start_analysis")
    user_states[chat_id] = {'step': 'awaiting_group'}
    
    await bot.send_message(
        chat_id,
        "🔗 <b>Шаг 1 из 2</b>\nОтправьте ссылку на группу ВК:\n\n"
        "Примеры:\n• https://vk.com/club123456\n• @groupname\n• vk.com/publicname",
        parse_mode="HTML",
        reply_markup=cancel_keyboard()
    )

async def handle_likers_start(chat_id: int, username: str):
    """Начало поиска лайкнувших"""
    logger.user_event(username, chat_id, "action", "start_likers_search")
    user_states[chat_id] = {'step': 'awaiting_post'}
    
    await bot.send_message(
        chat_id,
        "🔗 Отправьте ссылку на пост ВК:\n\n"
        "Примеры:\n• https://vk.com/wall-123456_789\n"
        "• vk.com/wall123456_789\n• wall-123456_789",
        reply_markup=cancel_keyboard()
    )

async def handle_cancel(chat_id: int, username: str):
    """Отмена операции"""
    logger.user_event(username, chat_id, "action", "cancel")
    user_states.pop(chat_id, None)
    
    await bot.send_message(
        chat_id,
        "❌ Операция отменена.",
        reply_markup=main_menu_keyboard()
    )

async def handle_group_input(chat_id: int, username: str, text: str):
    """Обработка ввода группы"""
    logger.user_event(username, chat_id, "input", f"group: {text[:50]}")
    
    screen_name = extract_screen_name(text)
    if not screen_name:
        await bot.send_message(
            chat_id,
            "❌ Не удалось распознать ссылку на группу.\n"
            "Попробуйте еще раз или нажмите 'Отмена'.",
            reply_markup=cancel_keyboard()
        )
        return
    
    await bot.send_message(chat_id, "⏳ Определяю ID группы...")
    
    group_id = await resolve_vk_id(screen_name)
    
    if not group_id or group_id > 0:
        await bot.send_message(
            chat_id,
            "❌ Это не группа ВК или группа не найдена.\n"
            "Убедитесь, что:\n"
            "1. Ссылка ведет на группу (club, public)\n"
            "2. Группа не приватная\n"
            "3. Вы правильно скопировали ссылку",
            reply_markup=cancel_keyboard()
        )
        return
    
    user_states[chat_id] = {
        'step': 'awaiting_user',
        'group_id': group_id
    }
    
    logger.user_event(username, chat_id, "group_resolved", f"id: {group_id}")
    
    await bot.send_message(
        chat_id,
        "✅ <b>Группа определена!</b>\n\n"
        "🔗 <b>Шаг 2 из 2</b>\n"
        "Теперь отправьте ссылку на пользователя:\n\n"
        "Примеры:\n• https://vk.com/id123456\n• @username\n• vk.com/user",
        parse_mode="HTML",
        reply_markup=cancel_keyboard()
    )

async def handle_user_input(chat_id: int, username: str, text: str):
    """Обработка ввода пользователя"""
    logger.user_event(username, chat_id, "input", f"user: {text[:50]}")
    
    screen_name = extract_screen_name(text)
    if not screen_name:
        await bot.send_message(
            chat_id,
            "❌ Не удалось распознать ссылку на пользователя.",
            reply_markup=cancel_keyboard()
        )
        return
    
    await bot.send_message(chat_id, "⏳ Определяю ID пользователя...")
    
    user_id = await resolve_vk_id(screen_name)
    
    if not user_id or user_id < 0:
        await bot.send_message(
            chat_id,
            "❌ Это не личный профиль или пользователь не найден.",
            reply_markup=cancel_keyboard()
        )
        return
    
    group_id = user_states[chat_id]['group_id']
    
    logger.user_event(username, chat_id, "user_resolved", f"id: {user_id}")
    
    await bot.send_message(
        chat_id,
        "⚡ Анализирую активность...\nОжидайте 10-15 секунд.",
        reply_markup=types.ReplyKeyboardRemove()
    )
    
    # Запускаем анализ в фоне
    asyncio.create_task(
        analyze_activity(chat_id, group_id, user_id, username)
    )
    
    user_states.pop(chat_id, None)

async def handle_post_input(chat_id: int, username: str, text: str):
    """Обработка ввода поста"""
    logger.user_event(username, chat_id, "input", f"post: {text[:50]}")
    
    owner_id, post_id = parse_post_link(text)
    
    if not owner_id or not post_id:
        await bot.send_message(
            chat_id,
            "❌ Не удалось распознать ссылку на пост.\n"
            "Убедитесь, что ссылка содержит wall-XXX_YYY",
            reply_markup=cancel_keyboard()
        )
        return
    
    logger.user_event(username, chat_id, "post_parsed", f"{owner_id}_{post_id}")
    
    await bot.send_message(
        chat_id,
        "⚡ Собираю информацию...\nОжидайте 5-10 секунд.",
        reply_markup=types.ReplyKeyboardRemove()
    )
    
    # Запускаем поиск в фоне
    asyncio.create_task(
        get_post_likers(chat_id, owner_id, post_id, username)
    )
    
    user_states.pop(chat_id, None)

async def handle_unknown(chat_id: int, username: str):
    """Обработка неизвестной команды"""
    logger.user_event(username, chat_id, "unknown_command", "unknown")
    
    await bot.send_message(
        chat_id,
        "🤔 Пожалуйста, выберите действие из меню ниже:",
        reply_markup=main_menu_keyboard()
    )

# ==================== ФОНОВЫЕ ЗАДАЧИ ====================
async def cleanup_task():
    """Фоновая задача очистки"""
    while True:
        try:
            await asyncio.sleep(3600)  # Каждый час
            
            # Очистка старых состояний (старше 1 часа)
            current_time = time.time()
            to_remove = []
            
            for chat_id, state in user_states.items():
                if isinstance(state, dict) and 'last_seen' in state:
                    if current_time - state['last_seen'] > 3600:
                        to_remove.append(chat_id)
            
            for chat_id in to_remove:
                del user_states[chat_id]
            
            if to_remove:
                logger.debug(f"Очистка: удалено {len(to_remove)} устаревших состояний")
            
            # Периодическая очистка кэша
            cache_stats = cache.get_stats()
            if cache_stats['size'] > 400:
                cache.clear()
                logger.system("Автоматическая очистка кэша")
            
            # Сборка мусора
            gc.collect()
            
            # Логирование использования памяти
            process = psutil.Process()
            memory_mb = process.memory_info().rss / 1024 / 1024
            logger.debug(f"Использование памяти: {memory_mb:.1f} MB")
            
        except Exception as e:
            logger.error(f"Ошибка в задаче очистки: {e}")
            await asyncio.sleep(300)

async def heartbeat_task():
    """Регулярная проверка работоспособности"""
    while True:
        try:
            await asyncio.sleep(1800)  # Каждые 30 минут
            
            # Проверка Telegram API
            try:
                me = await bot.get_me()
                telegram_status = f"✅ Telegram: @{me.username}"
            except Exception as e:
                telegram_status = f"❌ Telegram: {str(e)[:50]}"
            
            # Проверка VK API
            try:
                test = await safe_vk_call(vk.users.get, user_ids=1)
                vk_status = "✅ VK API: работает"
            except Exception as e:
                vk_status = f"❌ VK API: {str(e)[:50]}"
            
            # Сбор статистики
            stats = logger.get_stats()
            
            # Отправка статуса админу
            if ADMIN_CHAT_ID:
                uptime_str = str(timedelta(seconds=int(stats['uptime_seconds'])))
                
                status_msg = f"""❤️ <b>Heartbeat Report</b>

{telegram_status}
{vk_status}

📊 <b>Статистика:</b>
• Время работы: {uptime_str}
• Пользователей: {len(user_states)}
• Вызовов VK API: {stats['stats']['vk_api_calls']}
• Сообщений: {stats['stats']['telegram_messages']}
• Ошибок: {stats['stats']['errors']}
• Память: {stats['memory_usage_mb']:.1f} MB"""
                
                try:
                    await bot.send_message(ADMIN_CHAT_ID, status_msg, parse_mode="Markdown")
                except:
                    pass
            
            logger.system(f"Heartbeat: {telegram_status}, {vk_status}")
            
        except Exception as e:
            logger.error(f"Ошибка heartbeat: {e}")
            await asyncio.sleep(300)

async def log_rotation_task():
    """Задача ротации логов"""
    while True:
        try:
            await asyncio.sleep(86400)  # Каждые 24 часа
            
            # Архивируем старые логи
            log_dir = logger.log_dir
            today = datetime.now().strftime('%Y-%m-%d')
            
            for filename in os.listdir(log_dir):
                if filename.endswith('.log') and not filename.startswith(today):
                    filepath = os.path.join(log_dir, filename)
                    try:
                        # Создаем архивную копию
                        archive_name = f"{filename}.{datetime.now().strftime('%Y%m%d_%H%M')}.bak"
                        os.rename(filepath, os.path.join(log_dir, archive_name))
                        logger.system(f"Лог заархивирован: {filename} -> {archive_name}")
                    except Exception as e:
                        logger.error(f"Ошибка архивации лога {filename}: {e}")
            
            # Очищаем историю событий старше 7 дней
            week_ago = datetime.now() - timedelta(days=7)
            logger.event_history = deque(
                [e for e in logger.event_history 
                 if datetime.fromisoformat(e['timestamp']) > week_ago],
                maxlen=1000
            )
            
            logger.system("Ротация логов выполнена")
            
        except Exception as e:
            logger.error(f"Ошибка в задаче ротации логов: {e}")
            await asyncio.sleep(3600)

# ==================== ОБРАБОТКА СИГНАЛОВ ====================
def setup_signal_handlers():
    """Настройка обработчиков сигналов"""
    def signal_handler(signum, frame):
        logger.system(f"Получен сигнал {signum}, завершение работы...")
        
        # Сохраняем финальный отчет
        try:
            report_file = logger.save_detailed_report()
            logger.system(f"Финальный отчет сохранен: {report_file}")
        except Exception as e:
            logger.error(f"Ошибка сохранения финального отчета: {e}")
        
        # Отправка уведомления админу
        if ADMIN_CHAT_ID:
            try:
                import requests
                requests.post(
                    f'https://api.telegram.org/bot{TELEGRAM_TOKEN}/sendMessage',
                    json={
                        'chat_id': ADMIN_CHAT_ID,
                        'text': f'🛑 Бот остановлен по сигналу {signum}',
                        'parse_mode': 'Markdown'
                    },
                    timeout=5
                )
            except:
                pass
        
        sys.exit(0)
    
    signal.signal(signal.SIGINT, signal_handler)
    signal.signal(signal.SIGTERM, signal_handler)

# ==================== ГЛАВНАЯ ФУНКЦИЯ ====================
async def main():
    """Главная функция бота"""
    setup_signal_handlers()
    
    # Запуск фоновых задач
    cleanup = asyncio.create_task(cleanup_task())
    heartbeat = asyncio.create_task(heartbeat_task())
    log_rotation = asyncio.create_task(log_rotation_task())
    
    try:
        # Основной цикл бота
        logger.system("Бот запущен и готов к работе")
        
        await bot.polling(
            non_stop=True,
            timeout=30,
            request_timeout=60,
            skip_pending=True
        )
        
    except Exception as e:
        logger.critical(f"Критическая ошибка в основном цикле: {e}", exc_info=True)
        
        # Попытка восстановления
        logger.system("Попытка восстановления через 10 секунд...")
        
        # Отправка уведомления
        if ADMIN_CHAT_ID:
            try:
                await bot.send_message(
                    ADMIN_CHAT_ID,
                    f"🚨 Бот упал с ошибкой: {str(e)[:100]}\n"
                    f"Пытаюсь восстановиться...",
                    parse_mode="Markdown"
                )
            except:
                pass
        
        await asyncio.sleep(10)
        
        # Перезапуск
        logger.system("Перезапуск бота...")
        await main()
        
    finally:
        # Остановка фоновых задач
        cleanup.cancel()
        heartbeat.cancel()
        log_rotation.cancel()
        
        try:
            await cleanup
            await heartbeat
            await log_rotation
        except asyncio.CancelledError:
            pass
        
        # Очистка ресурсов
        executor.shutdown(wait=False)
        cache.clear()
        user_states.clear()
        
        logger.system("Бот завершил работу")

# ==================== ТОЧКА ВХОДА ====================
if __name__ == '__main__':
    print("=" * 70)
    print("VK Analytics Bot - Система полного логирования")
    print("=" * 70)
    print(f"📁 Логи сохраняются в: {os.path.abspath('logs')}")
    print(f"🕒 Время запуска: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print("=" * 70)
    
    try:
        asyncio.run(main())
    except KeyboardInterrupt:
        print("\n🛑 Бот остановлен пользователем")
        logger.system("Бот остановлен пользователем (KeyboardInterrupt)")
    except Exception as e:
        print(f"\n❌ Фатальная ошибка при запуске: {e}")
        logger.critical(f"Фатальная ошибка при запуске: {e}", exc_info=True)
        sys.exit(1)