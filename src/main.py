import os
import sys
import json
import tkinter
import getpass
import logging
from pathlib import Path
from dotenv import load_dotenv
from datetime import datetime
from tkinter import simpledialog

# ---CONFIGURACIONES---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

if sys.stdout is not None and hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')

INGRESAR_FECHA = False
DESCARGAR_S_P00 = True
DESCARGAR_FAGLL = True
GENERAR_INFORME_FINAL = True
ENVIAR_CORREO = True
FECHA_INICIAL = None
FECHA_FINAL = None

LOGGER_NAME = "Automatizacion informe indicadores de reteica"
REQUIRED_CREDENTIALS = ("SAP",)
SAP_SCRIPTING_TIMEOUT = 120
SAP_EXPORT_WINDOW_TIMEOUT = 120
FILE_UNLOCK_TIMEOUT = 60
OUTLOOK_TIMEOUT = 60

# ---RUTAS-------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

BASE_FOLDER_PATH = Path(__file__).resolve().parent.parent
load_dotenv(BASE_FOLDER_PATH / ".env")
LOGS_FOLDER_PATH = str(BASE_FOLDER_PATH / "logs")
INPUT_FOLDER_PATH = str(BASE_FOLDER_PATH / "input")
MAPPING_FOLDER_PATH = str(BASE_FOLDER_PATH / "mapping")
OUTPUT_FOLDER_PATH = str(BASE_FOLDER_PATH / "output")
RESULT_FILE_PATH = os.path.join(OUTPUT_FOLDER_PATH, 'Resultado.xlsx')
LOCAL_DATA_PATH = Path(os.environ.get("LOCALAPPDATA") or Path.home() / "AppData" / "Local") / "ReportBot"

BOTS_LOCK_PATH = Path(os.getenv("BOTS_LOCK_PATH", str(BASE_FOLDER_PATH / "orquestador.lock")))

# ---CLASES/FUNCIONES--------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

class TimelineFormatter(logging.Formatter):
    '''
    Formato del log de información: incluye advertencias y errores en una sola línea (sin traceback) para que ese log
    muestre la línea de tiempo completa de la ejecución; el traceback completo queda en el log de errores.
    '''
    def format(self, record):
        exc_info, exc_text, stack_info = record.exc_info, record.exc_text, record.stack_info
        record.exc_info, record.exc_text, record.stack_info = None, None, None
        try:
            text = " ".join(line.strip() for line in super().format(record).splitlines() if line.strip())
        finally:
            record.exc_info, record.exc_text, record.stack_info = exc_info, exc_text, stack_info
        if exc_info and exc_info[0] is not None:
            text += " (traceback en log_errores)"
        return text

class ResilientFileHandler(logging.FileHandler):
    '''
    FileHandler para la carpeta de red: si falla la escritura (p. ej. se cae la conexión en una ejecución larga), reabre
    el archivo y reintenta; si vuelve a fallar, escribe la línea en el log local de respaldo y no vuelve a intentar con
    la red durante RETRY_SECONDS (para no frenar el bot esperando timeouts de red). Nunca deja que un error del log
    detenga el bot.
    '''
    RETRY_SECONDS = 60

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.retry_after = 0
        self.fallback_lines = 0
        self.fallback_path = LOCAL_DATA_PATH / "logs_respaldo" / LOGGER_NAME / os.path.basename(self.baseFilename)

    def emit(self, record):
        import time
        if time.monotonic() < self.retry_after:
            self.write_fallback(record)
            return
        try:
            super().emit(record)
        except Exception:
            self.handleError(record)

    def handleError(self, record):
        import time
        try:
            if self.stream is not None:
                try:
                    self.stream.close()
                except Exception:
                    pass
            self.stream = None
            self.stream = self._open()
            self.stream.write(self.format(record) + self.terminator)
            self.stream.flush()
        except Exception:
            self.stream = None
            self.retry_after = time.monotonic() + self.RETRY_SECONDS
            self.write_fallback(record)

    def write_fallback(self, record):
        try:
            self.fallback_path.parent.mkdir(parents=True, exist_ok=True)
            with open(self.fallback_path, "a", encoding="utf-8") as file:
                file.write(self.format(record) + self.terminator)
            self.fallback_lines += 1
        except Exception:
            pass

class LevelCounter(logging.Handler):
    '''
    Cuenta las advertencias y errores registrados durante la ejecución para el resumen final.
    '''
    def __init__(self):
        super().__init__(level=logging.WARNING)
        self.counts = {}
    def emit(self, record):
        self.counts[record.levelname] = self.counts.get(record.levelname, 0) + 1

class UserFilter(logging.Filter):
    def __init__(self):
        super().__init__()
        try:
            self.username = getpass.getuser()
        except Exception:
            self.username = os.environ.get("USERNAME", "system")

    def filter(self, record):
        record.username = self.username
        return True

class Interface(simpledialog.Dialog):
    '''
    Formulario con calendario para seleccionar el rango de fechas de los informes (se muestra cuando INGRESAR_FECHA = True).
    Propone por defecto el rango predeterminado (primer día del mes a hoy) y no permite una fecha inicial posterior a la final.
    '''
    def __init__(self, parent, start_date=None, end_date=None):
        self.default_start_date = start_date
        self.default_end_date = end_date
        self.start_date = None
        self.end_date = None
        simpledialog.Dialog.__init__(self, parent, "Seleccione un rango de fechas")

    def body(self, master):
        from tkinter import ttk
        from tkcalendar import DateEntry
        style = ttk.Style()
        style.configure("TLabel", font=("Segoe UI", 11))
        style.configure("TButton", font=("Segoe UI", 11, "bold"))
        style.configure("TLabelframe.Label", font=("Segoe UI", 12, "bold"))
        master.configure(padx=15, pady=15, bg="#b1c2ff")
        dates_frame = ttk.LabelFrame(master, text='Rango de fechas', padding=(10, 5))
        dates_frame.grid(row=0, column=0, columnspan=2, padx=10, pady=10, sticky='nsew')
        ttk.Label(dates_frame, text='Fecha inicial:').grid(row=0, column=0, padx=5, pady=5, sticky='w')
        self.start_date_input = DateEntry(dates_frame, date_pattern='dd/mm/yyyy')
        self.start_date_input.grid(row=0, column=1, padx=10, pady=5, sticky="w")
        ttk.Label(dates_frame, text='Fecha final:').grid(row=1, column=0, padx=5, pady=5, sticky='w')
        self.end_date_input = DateEntry(dates_frame, date_pattern='dd/mm/yyyy')
        self.end_date_input.grid(row=1, column=1, padx=10, pady=5, sticky="w")
        if self.default_start_date is not None:
            self.start_date_input.set_date(self.default_start_date)
        if self.default_end_date is not None:
            self.end_date_input.set_date(self.default_end_date)
        return self.start_date_input

    def validate(self):
        from tkinter import messagebox
        if self.start_date_input.get_date() > self.end_date_input.get_date():
            messagebox.showwarning("Rango de fechas inválido", "La fecha inicial no puede ser posterior a la fecha final.", parent=self)
            return False
        return True

    def apply(self):
        self.start_date = datetime.combine(self.start_date_input.get_date(), datetime.min.time())
        self.end_date = datetime.combine(self.end_date_input.get_date(), datetime.min.time())

def clean_old_logs(logs_path, days=30):
    '''
    Limpia los archivos de las carpetas "execution_info" y "execution_errors" que tienen mas de 30 días
    '''
    now = datetime.now()
    for subfolder in ("execution_info", "execution_errors"):
        folder = os.path.join(logs_path, subfolder)
        if not os.path.isdir(folder):
            continue
        for filename in os.listdir(folder):
            filepath = os.path.join(folder, filename)
            if not os.path.isfile(filepath):
                continue
            try:
                modified_time = datetime.fromtimestamp(os.path.getmtime(filepath))
                age_days = (now - modified_time).days
                if age_days > days:
                    os.remove(filepath)
            except OSError:
                continue

def setup_logging(logs_path, name="app"):
    '''
    Configuración del logger
        -Crea los directorios donde se guardarán los logs
        -Limpia logs que tengan más de 30 días en la carpeta
        -log_info: línea de tiempo completa de la ejecución (todos los niveles, errores en una línea)
        -log_errores: solo errores, con traceback completo (solo se crea si hay errores)
        -Aplica formato personalizado a los logs con información útil
        -Configura todos los logs para también aparecer en la consola
        -Cuenta advertencias y errores para el resumen final
        -Si falla la escritura en la carpeta de red, reintenta y usa un log local de respaldo (ResilientFileHandler)
    '''
    logging.raiseExceptions = False
    LOG_DIR_INFO = os.path.join(logs_path, "execution_info")
    LOG_DIR_ERROR = os.path.join(logs_path, "execution_errors")
    os.makedirs(LOG_DIR_INFO, exist_ok=True)
    os.makedirs(LOG_DIR_ERROR, exist_ok=True)
    clean_old_logs(logs_path, days=30)
    timestamp = datetime.now().strftime("%d_%m_%Y_%H_%M_%S")
    logger = logging.getLogger(name)
    logger.propagate = False
    logger.setLevel(logging.INFO)
    if logger.hasHandlers():
        logger.handlers.clear()
    formatter = logging.Formatter(
        "%(asctime)s | %(levelname)-8s | USER = %(username)s | SYS = %(name)s | MOD = %(module)s | FUNC = %(funcName)s | LN = %(lineno)d | MSG = %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S"
    )
    user_filter = UserFilter()
    info_handler = ResilientFileHandler(
        os.path.join(LOG_DIR_INFO, f"log_info_{timestamp}.log"),
        encoding="utf-8"
    )
    info_handler.setLevel(logging.INFO)
    info_handler.setFormatter(TimelineFormatter(formatter._fmt, datefmt=formatter.datefmt))
    info_handler.addFilter(user_filter)
    error_handler = ResilientFileHandler(
        os.path.join(LOG_DIR_ERROR, f"log_errores_{timestamp}.log"),
        encoding="utf-8",
        delay=True
    )
    error_handler.setLevel(logging.ERROR)
    error_handler.setFormatter(formatter)
    error_handler.addFilter(user_filter)
    logger.addHandler(info_handler)
    logger.addHandler(error_handler)
    logger.addHandler(LevelCounter())
    if sys.stdout is not None:
        console_handler = logging.StreamHandler(sys.stdout)
        console_handler.setLevel(logging.INFO)
        console_handler.setFormatter(formatter)
        console_handler.addFilter(user_filter)
        logger.addHandler(console_handler)
    return logger

def init_logger():
    '''
    Inicializa el logger global, en caso de error al configurar el logger, usa la configuración basica o de respaldo
    '''
    global logger
    try:
        logger = setup_logging(LOGS_FOLDER_PATH, name=LOGGER_NAME)
    except Exception as e:
        print(f"Ocurrió un error al inicializar el logger: {e}")
        fallback_path = LOCAL_DATA_PATH / "logs_respaldo" / LOGGER_NAME
        try:
            logger = setup_logging(fallback_path, name=LOGGER_NAME)
            logger.warning(f"No fue posible escribir los logs en '{LOGS_FOLDER_PATH}' ({e}); se usan los logs de respaldo en: {fallback_path}")
        except Exception as e_respaldo:
            logging.basicConfig(level=logging.INFO)
            logger = logging.getLogger("fallback")
            logger.warning(f"Usando logger de respaldo (consola únicamente): {e} | {e_respaldo}")
    def log_uncaught_exception(exc_type, exc_value, exc_traceback):
        logger.critical("Excepción no controlada: la ejecución terminó de forma inesperada.", exc_info=(exc_type, exc_value, exc_traceback))
    sys.excepthook = log_uncaught_exception
    return logger

def clean_folder(folder_path):
    '''
    Crea la carpeta de la ruta proporcionada si no existe, si detecta archivos en la carpeta los elimina todos.
    '''
    try:
        os.makedirs(folder_path, exist_ok=True)
        files = [file for file in os.listdir(folder_path) if os.path.isfile(os.path.join(folder_path, file))]
        if files:
            logger.info(f"Limpiando carpeta {folder_path}: {len(files)} archivo(s) anterior(es) {files}")
            for file in files:
                try:
                    os.remove(os.path.join(folder_path, file))
                except OSError as e:
                    logger.warning(f"No se pudo eliminar '{file}' (¿está abierto?): {e}")
        else:
            logger.info(f"La carpeta {folder_path} ya estaba vacía.")
    except Exception as e:
        logger.error(f"Ocurrió un error al limpiar la carpeta {folder_path}:\n\n {str(e)} \n\n", exc_info=True)

def format_elapsed(seconds):
    m, s = divmod(int(seconds), 60)
    return f"{m // 60:02}:{m % 60:02}:{s:02}"

def log_step(step_name):
    '''
    Decorador para los pasos del flujo principal: registra inicio, fin, duración y resultado (OK / FALLÓ) de cada paso
    y lo agrega al resumen de la ejecución. Un paso FALLA si retorna False / None o si lanza una excepción.
    '''
    import time
    import functools
    def decorator(func):
        @functools.wraps(func)
        def wrapper(*args, **kwargs):
            logger.info(f"========== INICIO PASO: {step_name} ==========", stacklevel=2)
            begin = time.monotonic()
            status = "FALLÓ"
            try:
                result = func(*args, **kwargs)
                status = "OK" if result is not None and result is not False else "FALLÓ"
                return result
            except Exception as e:
                status = f"FALLÓ ({type(e).__name__}: {e})"
                raise
            finally:
                elapsed = format_elapsed(time.monotonic() - begin)
                execution_steps.append((step_name, status, elapsed))
                if status == "OK":
                    logger.info(f"========== FIN PASO: {step_name} | {status} | {elapsed} ==========", stacklevel=2)
                else:
                    logger.error(f"========== FIN PASO: {step_name} | {status} | {elapsed} ==========", stacklevel=2)
        return wrapper
    return decorator

def skip_step(step_name, reason, is_error=False):
    '''
    Registra en el log y en el resumen un paso que no se ejecutó: OMITIDO si su bandera está desactivada,
    NO EJECUTADO (error) si estaba activo pero le faltó un insumo.
    '''
    if is_error:
        execution_steps.append((step_name, f"NO EJECUTADO ({reason})", "-"))
        logger.error(f"========== PASO NO EJECUTADO: {step_name} | {reason} ==========", stacklevel=2)
    else:
        execution_steps.append((step_name, f"OMITIDO ({reason})", "-"))
        logger.info(f"========== PASO OMITIDO: {step_name} | {reason} ==========", stacklevel=2)

@log_step("Carga de credenciales")
def load_credentials():
    '''
    Obtiene las credenciales desde variables de entorno y levanta un error si llega a faltar alguna credencial.
    '''
    faltantes = [
        f"{sistema}_{campo}"
        for sistema in REQUIRED_CREDENTIALS
        for campo in ("USER", "PASSWORD")
        if not os.getenv(f"{sistema}_{campo}")
    ]
    if faltantes:
        raise KeyError(f"Faltan variables de entorno: {', '.join(faltantes)}")
    return {sistema: {campo: os.getenv(f"{sistema}_{campo}") for campo in ("USER", "PASSWORD")} for sistema in REQUIRED_CREDENTIALS}

def get_credential(system, field):
    if config is None:
        raise RuntimeError("Las credenciales no han sido cargadas.")
    return config[system][field]

@log_step("Selección de fechas")
def get_dates():
    '''
    Retorna (fecha_inicial, fecha_final) de los informes. Con INGRESAR_FECHA = True muestra el calendario para elegir un
    rango personalizado; con False usa el rango predeterminado: desde el primer día del mes hasta hoy.
    Si se recibe FECHA_INICIAL y/o FECHA_FINAL (argumentos --fecha-inicial / --fecha-final) usa ese rango sin mostrar
    el calendario. Retorna None si se cierra o cancela el formulario.
    '''
    today = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
    first_day = today.replace(day=1)
    if FECHA_INICIAL or FECHA_FINAL:
        start_date = datetime.strptime(FECHA_INICIAL, "%d/%m/%Y") if FECHA_INICIAL else first_day
        end_date = datetime.strptime(FECHA_FINAL, "%d/%m/%Y") if FECHA_FINAL else today
        if start_date > end_date:
            logger.error(f"Rango de fechas inválido recibido por argumentos: {start_date.strftime('%d/%m/%Y')} a {end_date.strftime('%d/%m/%Y')}")
            return None
        logger.info(f"Rango de fechas recibido por argumentos: {start_date.strftime('%d/%m/%Y')} a {end_date.strftime('%d/%m/%Y')}")
        return start_date, end_date
    if not INGRESAR_FECHA:
        logger.info(f"Rango de fechas predeterminado: {first_day.strftime('%d/%m/%Y')} a {today.strftime('%d/%m/%Y')}")
        return first_day, today
    root = tkinter.Tk()
    root.withdraw()
    try:
        data = Interface(root, first_day, today)
    finally:
        root.destroy()
    if data.start_date is None or data.end_date is None:
        logger.warning("Se cerró el formulario de fechas sin confirmar; no se ejecuta nada.")
        return None
    logger.info(f"Rango de fechas seleccionado en el calendario: {data.start_date.strftime('%d/%m/%Y')} a {data.end_date.strftime('%d/%m/%Y')}")
    return data.start_date, data.end_date

def apply_arguments():
    '''
    Permite sobrescribir las configuraciones desde la línea de comandos, como lo hace el orquestador de bots
    (p. ej. --no-ingresar-fecha, --no-enviar-correo o --fecha-inicial 01/09/2026 --fecha-final 30/09/2026).
    Sin argumentos se usan los valores definidos en CONFIGURACIONES.
    '''
    import argparse
    parser = argparse.ArgumentParser()
    for name in ("INGRESAR_FECHA", "DESCARGAR_S_P00", "DESCARGAR_FAGLL", "GENERAR_INFORME_FINAL", "ENVIAR_CORREO"):
        parser.add_argument(f"--{name.lower().replace('_', '-')}", dest=name, action=argparse.BooleanOptionalAction, default=globals()[name])
    parser.add_argument("--fecha-inicial", dest="FECHA_INICIAL", default=FECHA_INICIAL, help="dd/mm/aaaa")
    parser.add_argument("--fecha-final", dest="FECHA_FINAL", default=FECHA_FINAL, help="dd/mm/aaaa")
    globals().update(vars(parser.parse_args()))

def stablish_sap_connection():
    import time
    import win32com.client
    logger.info("Iniciando conexión con SAP...")
    SAP_LOGON_PATH = r"C:\Program Files\SAP\FrontEnd\SAPGUI\saplogon.exe"
    CONNECTION_NAMES = [name.strip() for name in os.getenv("SAP_CONNECTION_NAMES", "SAP-PRD").split(";")]
    os.startfile(SAP_LOGON_PATH)
    app = None
    deadline = time.monotonic() + SAP_SCRIPTING_TIMEOUT
    while app is None:
        try:
            sapgui = win32com.client.GetObject("SAPGUI")
            app = sapgui.GetScriptingEngine
        except Exception as e:
            if time.monotonic() >= deadline:
                raise TimeoutError(f"SAP GUI Scripting no estuvo disponible en {SAP_SCRIPTING_TIMEOUT}s (¿SAP Logon abrió? ¿scripting habilitado?).") from e
            time.sleep(1)
    connection = None
    for name in CONNECTION_NAMES:
        try:
            connection = app.OpenConnection(name, True)
            if connection is not None:
                logger.info(f"Conexión establecida correctamente con: {name}.")
                break
        except Exception as e:
            logger.warning(f"No fue posible conectar con {name}: {e}")
    if connection is None:
        raise ConnectionError(f"No fue posible conectar con ninguna entrada de SAP Logon: {CONNECTION_NAMES}")
    return connection.Children(0)

def sap_status(session):
    '''
    Retorna la ventana activa y la barra de estado de SAP (tipo y mensaje) para dejar en el log el punto exacto donde quedó SAP.
    '''
    try:
        sbar = session.findById("wnd[0]/sbar")
        return f"ventana activa='{session.ActiveWindow.Text}' | barra de estado [{sbar.MessageType or '-'}]: '{sbar.Text}'"
    except Exception as e:
        return f"no fue posible leer el estado de SAP ({e})"

def verify_sap_login(session):
    '''
    Confirma el inicio de sesión en SAP: si SAP responde con error (clave incorrecta, usuario bloqueado...) lanza el error
    con el mensaje de SAP. Si aparece el aviso de inicio de sesión múltiple, continúa con una sesión nueva sin cerrar las
    demás (el usuario lo usan varias personas en otros equipos); cualquier otra ventana emergente la deja en el log.
    '''
    sbar = session.findById("wnd[0]/sbar")
    if sbar.MessageType in ("E", "A"):
        raise PermissionError(f"SAP rechazó el inicio de sesión: [{sbar.MessageType}] {sbar.Text}")
    try:
        popup = session.findById("wnd[1]", False)
        if popup is not None:
            multi_logon = session.findById("wnd[1]/usr/radMULTI_LOGON_OPT2", False)
            if multi_logon is not None:
                logger.info("SAP avisó que el usuario ya tiene otras sesiones abiertas (inicio de sesión múltiple); se continúa con una sesión nueva sin cerrar las demás.")
                multi_logon.Select()
                session.findById("wnd[1]").sendVKey(0)
            else:
                logger.warning(f"SAP mostró una ventana emergente después del inicio de sesión: '{popup.Text}'")
        info = session.Info
        if info.User:
            logger.info(f"Sesión SAP iniciada | usuario {info.User} | sistema {info.SystemName} | mandante {info.Client}")
        else:
            logger.warning(f"No se pudo confirmar el inicio de sesión en SAP | {sap_status(session)}")
    except Exception as e:
        logger.warning(f"No fue posible leer la información de la sesión SAP: {e}")

def open_sap_session():
    '''
    Abre SAP Logon, inicia sesión con el usuario del bot y confirma el ingreso. Si el inicio de sesión falla,
    deja el estado de SAP en el log, cierra la conexión abierta y lanza el error.
    '''
    session = stablish_sap_connection()
    try:
        logger.info("Iniciando sesión en SAP...")
        session.findById("wnd[0]").Maximize()
        session.findById("wnd[0]/usr/txtRSYST-BNAME").Text = get_credential('SAP', 'USER')
        session.findById("wnd[0]/usr/pwdRSYST-BCODE").Text = get_credential('SAP', 'PASSWORD')
        session.findById("wnd[0]").SendVKey(0)
        verify_sap_login(session)
    except Exception:
        logger.error(f"Estado de SAP al fallar el inicio de sesión: {sap_status(session)}")
        close_sap_session(session)
        raise
    return session

def close_sap_session(session):
    '''
    Cierra la sesión de SAP (/nex) sin detener el flujo si SAP ya no responde.
    '''
    if session is None:
        return
    try:
        session.findById("wnd[0]/tbar[0]/okcd").Text = "/nex"
        session.findById("wnd[0]").sendVKey(0)
        logger.info("Sesión de SAP cerrada.")
    except Exception as e:
        logger.warning(f"No fue posible cerrar la sesión de SAP: {e}")

def get_window_by_title(window_title, exact_match=False, print_available_windows=True):
    import win32gui, win32con
    found_windows = []
    total_windows = []
    def enum_windows(window, _):
        title = win32gui.GetWindowText(window)
        total_windows.append((window, title))
        if exact_match:
            if title == window_title:
                found_windows.append((window, title))
        else:
            if window_title.lower() in title.lower():
                found_windows.append((window, title))
    win32gui.EnumWindows(enum_windows, None)
    if found_windows:
        print("Found windows:")
        for _, title in found_windows:
            print(f"{title}")
        window_handler = found_windows[0][0]
        title_text = found_windows[0][1]
        try:
            win32gui.ShowWindow(window_handler, win32con.SW_RESTORE)
            win32gui.MoveWindow(window_handler, 0, 0, 500, 500, True)
            win32gui.ShowWindow(window_handler, win32con.SW_MAXIMIZE)
        except Exception as e:
            logger.warning(f"No se pudo maximizar la ventana '{title_text}': {e}")
        return window_handler, title_text
    print(f"No window found with title: {window_title}")
    if print_available_windows:
        try:
            print("\nAvailable windows:")
            for _, title in total_windows:
                print(f"- {title}")
        except UnicodeEncodeError:
            print("Some window titles contain special characters")
    return None

def wait_for_window(window_title, timeout, exact_match=False):
    import time
    deadline = time.monotonic() + timeout
    while True:
        found = get_window_by_title(window_title, exact_match=exact_match, print_available_windows=False)
        if found:
            return found
        if time.monotonic() >= deadline:
            return None
        print("la ventana aún no ha sido encontrada, reintentando...")
        time.sleep(1)

def wait_for_file_unlocked(file_path, timeout=FILE_UNLOCK_TIMEOUT, poll_interval=1):
    import time
    '''
    Espera a que otro proceso (p. ej. Excel) libere el archivo. Retorna True si quedó disponible.
    '''
    deadline = time.monotonic() + timeout
    while True:
        try:
            with open(file_path, "r+b"):
                return True
        except FileNotFoundError:
            pass
        except PermissionError:
            pass
        if time.monotonic() >= deadline:
            return False
        time.sleep(poll_interval)

def remove_file(file_path):
    '''
    Elimina la exportación anterior antes de exportar de nuevo, para que la validación posterior confirme que el archivo
    es de esta ejecución. Lanza un error claro si el archivo está abierto.
    '''
    try:
        os.remove(file_path)
        logger.info(f"Se eliminó la exportación anterior: {file_path}")
    except FileNotFoundError:
        pass
    except PermissionError as e:
        raise PermissionError(f"No se pudo reemplazar '{file_path}'. ¿Está abierto en Excel? Ciérrelo y vuelva a ejecutar.") from e

def wait_for_export(file_path):
    '''
    Espera la ventana de Excel que abre SAP al exportar (con límite de tiempo) y la cierra, confirma que el archivo exista
    y espera a que Excel lo libere. Lanza un error claro si SAP no generó el archivo.
    '''
    import win32gui, win32con
    window_name = os.path.splitext(os.path.basename(file_path))[0]
    found = wait_for_window(window_name, timeout=SAP_EXPORT_WINDOW_TIMEOUT)
    if found:
        handler, _ = found
        try:
            win32gui.PostMessage(handler, win32con.WM_CLOSE, 0, 0)
            logger.info("Informe cerrado exitosamente.")
        except Exception as e:
            logger.warning(f"No fue posible cerrar la ventana del informe descargado: {e}")
    else:
        logger.warning(f"No apareció la ventana de Excel del informe en {SAP_EXPORT_WINDOW_TIMEOUT}s; se continúa si el archivo existe.")
    if not os.path.isfile(file_path):
        raise FileNotFoundError(f"SAP no generó el archivo esperado: {file_path}")
    if not wait_for_file_unlocked(file_path):
        raise PermissionError(f"El archivo sigue bloqueado por otro proceso después de {FILE_UNLOCK_TIMEOUT}s: {file_path}")
    logger.info(f"Informe guardado: {file_path} ({os.path.getsize(file_path) / 1024:.0f} KB)")

def format_S_P00(folder_path):
    from openpyxl import load_workbook
    path = os.path.join(folder_path, 'export_S_P00.xlsx')
    try:
        logger.info('Aplicando formato requerido al informe S_P00...')
        wb = load_workbook(path)
        ws = wb["Data"]
        ws.delete_rows(1, 5)
        ws.delete_rows(2)
        ws.delete_cols(2)
        wb.save(path)
        wb.close()
        return True
    except Exception as e:
        logger.error(f'Ocurrió un error al darle formato al archivo S_P00:\n\n {str(e)} \n\n', exc_info=True)
        return False

def format_FAGLL(folder_path):
    from openpyxl import load_workbook
    path = os.path.join(folder_path, 'export_FAGLL.xlsx')
    try:
        logger.info('Aplicando formato requerido al informe FAGLL...')
        wb = load_workbook(path)
        ws = wb["Data"]
        ws.delete_rows(2)
        wb.save(path)
        wb.close()
        return True
    except Exception as e:
        logger.error(f'Ocurrió un error al darle formato al archivo FAGLL:\n\n {str(e)} \n\n', exc_info=True)
        return False

@log_step("Descarga informe S_P00")
def download_S_P00(start_date, end_date):
    folder_path = os.path.join(INPUT_FOLDER_PATH, 'S_P00')
    final_path = os.path.join(folder_path, 'export_S_P00.xlsx')
    first_day_month = start_date.strftime("%d.%m.%Y")
    current_day = end_date.strftime("%d.%m.%Y")
    session = None
    try:
        logger.info(f"Iniciando descarga del informe S_P00 | {first_day_month} a {current_day}")
        clean_folder(folder_path)
        remove_file(final_path)
        session = open_sap_session()
        session.findById("wnd[0]/tbar[0]/okcd").Text = "/nS_P00_07000134"
        session.findById("wnd[0]").SendVKey(0)
        session.findById("wnd[0]/tbar[1]/btn[17]").Press()
        session.findById("wnd[1]/usr/txtV-LOW").Text = "ICA_REPORT_CAU"
        session.findById("wnd[1]/usr/txtENAME-LOW").Text = os.getenv("SAP_VARIANT_OWNER", "VARIANT_OWNER")
        session.findById("wnd[1]/tbar[0]/btn[8]").Press()
        session.findById("wnd[0]/usr/ctxtP_BUDAT-LOW").Text = first_day_month
        session.findById("wnd[0]/usr/ctxtP_BUDAT-HIGH").Text = current_day
        session.findById("wnd[0]/tbar[1]/btn[8]").Press()
        logger.info(f"S_P00_07000134 ejecutada | {sap_status(session)}")
        session.findById("wnd[0]").SendVKey(45)
        session.findById("wnd[1]/usr/subSUBSCREEN_STEPLOOP:SAPLSPO5:0150/sub:SAPLSPO5:0150/radSPOPLI-SELFLAG[2,0]").Select()
        session.findById("wnd[1]/tbar[0]/btn[0]").Press()
        session.findById("wnd[1]/usr/ssubSUB_CONFIGURATION:SAPLSALV_GUI_CUL_EXPORT_AS:0512/txtGS_EXPORT-FILE_NAME").text = "export_S_P00"
        session.findById("wnd[1]/tbar[0]/btn[20]").Press()
        session.findById("wnd[1]/usr/ctxtDY_PATH").text = folder_path
        session.findById("wnd[1]/tbar[0]/btn[11]").Press()
        wait_for_export(final_path)
        logger.info("Informe S_P00 descargado exitosamente...")
        if not format_S_P00(folder_path):
            raise RuntimeError("No se pudo aplicar el formato requerido al informe S_P00.")
        return True
    except Exception as e:
        logger.error(f"Ocurrió un error al descargar el informe S_P00:\n\n {str(e)} \n\n", exc_info=True)
        if session is not None:
            logger.error(f"Estado de SAP al fallar: {sap_status(session)}")
        return False
    finally:
        close_sap_session(session)

@log_step("Descarga informe FAGLL")
def download_FAGLL(start_date, end_date):
    folder_path = os.path.join(INPUT_FOLDER_PATH, 'FAGLL')
    final_path = os.path.join(folder_path, 'export_FAGLL.xlsx')
    first_day_month = start_date.strftime("%d.%m.%Y")
    current_day = end_date.strftime("%d.%m.%Y")
    session = None
    try:
        logger.info(f"Iniciando descarga del informe FAGLL | {first_day_month} a {current_day}")
        clean_folder(folder_path)
        remove_file(final_path)
        session = open_sap_session()
        session.findById("wnd[0]/tbar[0]/okcd").Text = "/nFAGLL03H"
        session.findById("wnd[0]").SendVKey(0)
        session.findById("wnd[0]/usr/ctxtS_RACCT-LOW").Text = os.getenv("SAP_ACCOUNT_PATTERN", "2000*")
        session.findById("wnd[0]/usr/radP_AI").Select()
        session.findById("wnd[0]/usr/ctxtS_PDATE-LOW").Text = first_day_month
        session.findById("wnd[0]/usr/ctxtS_PDATE-HIGH").Text = current_day
        session.findById("wnd[0]/usr/ctxtP_LAYOUT").Text = "/DETAL TERC"
        session.findById("wnd[0]/tbar[1]/btn[8]").Press()
        logger.info(f"FAGLL03H ejecutada | {sap_status(session)}")
        session.findById("wnd[0]/shellcont/shell").ContextMenu()
        session.findById("wnd[0]/shellcont/shell").SelectContextMenuItem("&XXL")
        session.findById("wnd[1]/usr/ssubSUB_CONFIGURATION:SAPLSALV_GUI_CUL_EXPORT_AS:0512/txtGS_EXPORT-FILE_NAME").Text = "export_FAGLL"
        session.findById("wnd[1]/tbar[0]/btn[20]").Press()
        session.findById("wnd[1]/usr/ctxtDY_PATH").Text = folder_path
        session.findById("wnd[1]/tbar[0]/btn[11]").Press()
        wait_for_export(final_path)
        logger.info('Informe FAGLL descargado exitosamente...')
        if not format_FAGLL(folder_path):
            raise RuntimeError("No se pudo aplicar el formato requerido al informe FAGLL.")
        return True
    except Exception as e:
        logger.error(f"Ocurrió un error al descargar el informe FAGLL:\n\n {str(e)} \n\n", exc_info=True)
        if session is not None:
            logger.error(f"Estado de SAP al fallar: {sap_status(session)}")
        return False
    finally:
        close_sap_session(session)

def format_table(file_path):
    from openpyxl import load_workbook 
    from openpyxl.worksheet.table import Table, TableStyleInfo
    wb = load_workbook(file_path)
    for ws in wb.worksheets:
        max_col, max_row = ws.max_column, ws.max_row
        if max_row < 2 or max_col < 1:
            continue
        for col in ws.columns:
            col_letter = col[0].column_letter
            max_length = 0
            for cell in col:
                if cell.value:
                    cell_length = len(str(cell.value))
                    max_length = max(max_length, cell_length)
            adjusted_width = max(8, min(50, max_length * 1.2))
            ws.column_dimensions[col_letter].width = adjusted_width
        table_range = f"{ws.cell(row=1, column=1).coordinate}:{ws.cell(row=max_row, column=max_col).coordinate}"
        table_name = f"Tabla_{ws.title.replace(' ', '_')}"
        if any(tbl.displayName == table_name for tbl in ws._tables):
            continue
        table = Table(displayName=table_name, ref=table_range)
        style = TableStyleInfo(
            name="TableStyleLight13", 
            showFirstColumn=False, 
            showLastColumn=False, 
            showRowStripes=True, 
            showColumnStripes=True
        )
        table.tableStyleInfo = style
        ws.add_table(table)
    wb.save(file_path)

def latest_file(folder):
    '''
    Retorna el archivo más reciente de la carpeta (ignora temporales de Excel '~$'). Si la carpeta no existe o está vacía
    lanza un error claro (antes os.listdir(...)[0] fallaba con IndexError o tomaba un archivo cualquiera).
    '''
    files = [os.path.join(folder, f) for f in os.listdir(folder) if not f.startswith("~$") and os.path.isfile(os.path.join(folder, f))] if os.path.isdir(folder) else []
    if not files:
        raise FileNotFoundError(f"No hay archivos de entrada en: {folder}")
    path = max(files, key=os.path.getmtime)
    logger.info(f"Archivo de entrada: '{os.path.basename(path)}' (modificado {datetime.fromtimestamp(os.path.getmtime(path)).strftime('%d/%m/%Y %I:%M %p')})")
    return path

@log_step("Validación del informe existente")
def existing_report_from_today():
    '''
    Cuando no se genera el informe en esta ejecución, solo se permite usar uno generado hoy (evita enviar un informe viejo).
    '''
    if not os.path.isfile(RESULT_FILE_PATH):
        logger.error(f"No existe el informe {RESULT_FILE_PATH}.")
        return None
    modified = datetime.fromtimestamp(os.path.getmtime(RESULT_FILE_PATH))
    if modified.date() != datetime.now().date():
        logger.error(f"El informe existente es del {modified.strftime('%d/%m/%Y %I:%M %p')}, no de hoy; no se usará.")
        return None
    logger.warning(f"Se usará el informe existente generado el {modified.strftime('%d/%m/%Y %I:%M %p')}.")
    return RESULT_FILE_PATH

@log_step("Generación de Resultado.xlsx")
def generate_final_report():
    """Genera el Resultado.xlsx. Retorna la ruta del archivo o None si falló."""
    import pandas as pd
    S_P00_folder_path = os.path.join(INPUT_FOLDER_PATH, 'S_P00')
    FAGLL_folder_path = os.path.join(INPUT_FOLDER_PATH, 'FAGLL')
    try:
        logger.info('Generando reporte final...')
        S_P00_file_path = latest_file(S_P00_folder_path)
        FAGLL_file_path = latest_file(FAGLL_folder_path)
        mapping_file_path = latest_file(MAPPING_FOLDER_PATH)
        S_P00_df = pd.read_excel(S_P00_file_path, usecols=['Nombre', 'Tp.rete', 'Ret', 'Importe en MD', 'Impte.base Qst en MI', 'Importe qst en MI'])
        FAGLL_df = pd.read_excel(FAGLL_file_path)
        mapping_df = pd.read_excel(mapping_file_path)
        logger.info(f"Registros leídos: S_P00={len(S_P00_df)}, FAGLL={len(FAGLL_df)}, MAESTRA={len(mapping_df)}")
        result_df = S_P00_df.copy()
        result_df['INDICADOR'] = result_df['Tp.rete'].astype(str) + result_df['Ret'].astype(str)
        result_df["Importe qst en MI"] = result_df['Importe qst en MI'].str.replace(',', '', regex=False).astype(int)
        result_df["Impte.base Qst en MI"] = result_df['Impte.base Qst en MI'].str.replace(',', '', regex=False).astype(int)
        result_df['% CALCULADO'] = (
            result_df['Importe qst en MI'] /
            result_df['Impte.base Qst en MI'] * 1000
        ).round(2)
        result_df = result_df.merge(
            mapping_df[['CODIGO', 'Tarifa x mil']],
            'left',
            left_on='INDICADOR',
            right_on='CODIGO'
        )
        result_df['DIFERENCIA'] = (
            result_df['Tarifa x mil'] -
            result_df['% CALCULADO']
        )
        dic = mapping_df.set_index('CODIGO')['MUNICIPIO']
        result_df['MUNICIPIO'] = result_df['CODIGO'].map(dic).fillna(0)
        result_df = result_df.merge(
            mapping_df[['CODIGO', 'Cuenta Contable']],
            'left',
            left_on='INDICADOR',
            right_on='CODIGO'
        )
        result_df = result_df.drop(columns=['CODIGO_x', 'CODIGO_y'])
        S_P00_pivot_table = pd.pivot_table(
            result_df,
            index='Cuenta Contable',
            values='Importe qst en MI',
            aggfunc='sum'
        )
        FAGLL_pivot_table = pd.pivot_table(
            FAGLL_df,
            index='Cuenta de mayor',
            values='Valor de moneda de sociedad',
            aggfunc='sum'
        )
        FAGLL_pivot_table = FAGLL_pivot_table.reset_index()
        S_P00_pivot_table = S_P00_pivot_table.reset_index()
        pivot_table_result = pd.merge(
            FAGLL_pivot_table,
            S_P00_pivot_table,
            left_on='Cuenta de mayor',
            right_on='Cuenta Contable',
            how='outer',
        )
        # pivot_table_result['DIFERENCIA'] = (pivot_table_result['Valor de moneda de sociedad'].fillna(0).astype(int) - pivot_table_result['Importe qst en MI'].fillna(0).astype(int))
        pivot_table_result['DIFERENCIA'] = (
            pivot_table_result['Importe qst en MI'].fillna(0).astype(int).abs() 
            - pivot_table_result['Valor de moneda de sociedad'].fillna(0).astype(int).abs()
        )
        pivot_table_result = pivot_table_result[['Cuenta de mayor', 'Cuenta Contable', 'Valor de moneda de sociedad', 'Importe qst en MI', 'DIFERENCIA']]
        pivot_table_result = pivot_table_result.rename(
            columns={
                "Cuenta de mayor": "Cuenta Contabilidad",
                "Cuenta Contable": "Cuenta Impuestos",
                "Valor de moneda de sociedad": "Valor Contabilidad",
                "Importe qst en MI": "Valor Impuestos",
            }
        )
        logger.info(f"Hojas generadas (filas): Cruce={len(result_df)}, Cruce tablas dinámicas={len(pivot_table_result)}, Data S_P00={len(S_P00_df)}, Maestra={len(mapping_df)}")
        unmatched = int(result_df['Tarifa x mil'].isna().sum())
        if unmatched:
            logger.warning(f"{unmatched} registro(s) de S_P00 sin indicador en la maestra (Tarifa x mil vacía).")
        os.makedirs(OUTPUT_FOLDER_PATH, exist_ok=True)
        temp_path = os.path.join(OUTPUT_FOLDER_PATH, f"_tmp_Resultado_{os.getpid()}.xlsx")
        try:
            with pd.ExcelWriter(temp_path, engine='openpyxl') as writer:
                result_df.to_excel(writer, sheet_name='Cruce', index=False)
                pivot_table_result.to_excel(writer, sheet_name='Cruce tablas dinámicas', index=False)
                # S_P00_pivot_table.to_excel(writer, sheet_name='Tabla Dinámica S_P00')
                # FAGLL_pivot_table.to_excel(writer, sheet_name='Tabla Dinámica FAGLL')
                S_P00_df.to_excel(writer, sheet_name='Data S_P00', index=False)
                mapping_df.to_excel(writer, sheet_name='Maestra', index=False)
            format_table(temp_path)
            try:
                os.replace(temp_path, RESULT_FILE_PATH)
            except PermissionError as e:
                raise PermissionError(f"No se pudo reemplazar '{RESULT_FILE_PATH}'. ¿Está abierto en Excel? Ciérrelo y vuelva a ejecutar.") from e
        finally:
            if os.path.exists(temp_path):
                os.remove(temp_path)
        logger.info(f'Informe generado exitosamente: {RESULT_FILE_PATH}')
        return RESULT_FILE_PATH
    except Exception as e:
        logger.error(f'Ocurrió un error al generar el informe final:\n\n {str(e)} \n\n', exc_info=True)
        return None

def kill_process(process):
    """Termina los procesos cuyo nombre sea EXACTAMENTE `process` (antes coincidía por subcadena en nombre y línea de comandos, pudiendo matar procesos ajenos)."""
    import psutil
    found = False
    target = process.lower()
    for proc in psutil.process_iter(['pid', 'name']):
        try:
            name = proc.info.get('name') or ''
            if name.lower() == target:
                logger.info(f"Cerrando proceso: {name} (PID: {proc.pid})")
                proc.terminate()
                try:
                    proc.wait(timeout=3)
                except psutil.TimeoutExpired:
                    proc.kill()
                found = True
        except (psutil.NoSuchProcess, psutil.AccessDenied, psutil.ZombieProcess):
            continue
    return found

def verify_process_running(process_name):
    import psutil
    for process in psutil.process_iter(['name']):
        if process.info['name'] and process.info['name'].lower() == process_name.lower():
            return True
    return False

def open_app(exe_paths, subprocess_exe, window_title=None, maximize=True, timeout=10):
    import time
    import subprocess
    for exe_path in exe_paths:
        if not os.path.isfile(exe_path):
            continue
        try:
            print(f"Intentando abrir la aplicación desde: {exe_path}")
            subprocess.Popen([exe_path])
            start_time = time.time()
            while not verify_process_running(subprocess_exe):
                if time.time() - start_time >= timeout:
                    raise TimeoutError(f"La aplicación no inició en {timeout} segundos.")
                print("Waiting for the app to open...")
                time.sleep(0.5)
            logger.info(f"Aplicación iniciada correctamente: {exe_path}")
            if maximize and window_title:
                wait_for_window(window_title, timeout=timeout)
            return True
        except Exception as e:
            logger.warning(f"No se pudo iniciar la aplicación desde: {exe_path}: {e}")
    logger.error("No fue posible iniciar la aplicación con ninguna de las rutas.")
    return False

def get_outlook():
    '''
    Usa el Outlook que ya está abierto si responde por COM (no cierra el del usuario); si no está abierto o no responde,
    lo reinicia y espera (con límite de tiempo) a que responda. Lanza un error claro si no responde.
    '''
    import time
    import win32com.client
    OUTLOOK_PATHS = [
        r"C:\Program Files\Microsoft Office\root\Office16\OUTLOOK.EXE",
        r"C:\Program Files (x86)\Microsoft Office\root\Office16\OUTLOOK.EXE"
    ]
    if verify_process_running("OUTLOOK.EXE"):
        try:
            outlook = win32com.client.Dispatch("Outlook.Application")
            outlook.GetNamespace("MAPI")
            logger.info("Outlook ya estaba abierto y responde; se usa esa instancia (no se reinicia).")
            return outlook
        except Exception as e:
            logger.warning(f"Outlook está abierto pero no responde por COM ({e}); se reinicia.")
    kill_process("OUTLOOK.EXE")
    open_app(OUTLOOK_PATHS, "OUTLOOK.EXE", "Bandeja de entrada", timeout=30)
    deadline = time.monotonic() + OUTLOOK_TIMEOUT
    while True:
        try:
            outlook = win32com.client.Dispatch("Outlook.Application")
            namespace = outlook.GetNamespace("MAPI")
            namespace.GetDefaultFolder(6)
            if outlook.ActiveExplorer() is None:
                raise RuntimeError("La ventana principal de Outlook aún no está cargada.")
            logger.info("Outlook completamente desplegado y disponible por COM.")
            return outlook
        except Exception as e:
            if time.monotonic() >= deadline:
                raise TimeoutError(f"Outlook no quedó completamente desplegado en {OUTLOOK_TIMEOUT}s.") from e
            time.sleep(2)

@log_step("Envío de correo")
def send_mail(file_path):
    try:
        logger.info("Enviando correo...")
        if not os.path.isfile(file_path):
            raise FileNotFoundError(f"No existe el adjunto: {file_path}")
        outlook = get_outlook()
        mail = outlook.CreateItem(0)
        mail.Attachments.Add(str(file_path))
        mail.Subject = "REPORTE INDICADORES RETEICA – Bot Indicadores Reteica"
        mail.HTMLBody = """
            <html>
                <body style="font-family: Calibri; font-size: 12pt;">
                    <p>Buen día,</p>
                    <p>Adjunto el reporte generado automáticamente por el <strong>Bot Indicadores de Reteica</strong>.</p>
                    <p>El archivo contiene el detalle de los registros resultantes del cruce entre la información
                    extraída de las transacciones S_P00 y FAGLL, y la maestra de indicadores de Reteica.</p>
                    <p>Agradezco revisar la información y, en caso de requerir ajustes o correcciones,
                    informar a la mayor brevedad posible para su gestión.</p>
                    <p>Este correo fue generado y enviado de manera automática por el Bot Indicadores de Reteica.</p>
                    <p>Quedo atento ante cualquier inquietud.</p>
                    <p><strong>Analista</strong><br>Equipo de Analítica</p>
                </body>
            </html>
        """
        # mail.To = 'analyst@example.com'  
        # mail.CC = 'analyst@example.com'
        mail.To = 'manager@example.com'
        mail.CC = 'controller@example.com; analyst@example.com'
        to, cc = mail.To, mail.CC
        mail.Send()
        logger.info(f"Correo enviado | Para: {to} | CC: {cc} | Adjunto: {os.path.basename(file_path)}")
        return True
    except Exception as e:
        logger.error(f"Ocurrió un error al enviar el correo:\n\n {str(e)} \n\n", exc_info=True)
        return False

def process_alive(pid, started_at=None):
    '''
    True si el proceso `pid` de este PC sigue vivo (y no es otro proceso que reutilizó el mismo PID después de
    `started_at`). Ante cualquier duda retorna True, para no liberar un lock que sí está en uso.
    '''
    import ctypes
    from ctypes import wintypes
    try:
        kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
        handle = kernel32.OpenProcess(0x1000, False, int(pid))
        if not handle:
            return ctypes.get_last_error() != 87
        try:
            exit_code = wintypes.DWORD()
            if kernel32.GetExitCodeProcess(handle, ctypes.byref(exit_code)) and exit_code.value != 259:
                return False
            times = [wintypes.FILETIME() for _ in range(4)]
            if started_at and kernel32.GetProcessTimes(handle, *[ctypes.byref(t) for t in times]):
                created = ((times[0].dwHighDateTime << 32) + times[0].dwLowDateTime) / 1e7 - 11644473600
                if created > float(started_at) + 5:
                    return False
            return True
        finally:
            kernel32.CloseHandle(handle)
    except Exception:
        return True

def acquire_bots_lock():
    '''
    Evita que este bot corra al mismo tiempo que una orden del orquestador u otro bot ejecutado a mano (comparten Chrome,
    SAP y Outlook): toma el mismo lock del orquestador. Si lo lanzó el orquestador (variable ORQUESTADOR_EN_EJECUCION)
    no hace nada, porque el orquestador ya tiene el lock. Un lock de este equipo creado antes del último arranque de
    Windows o cuyo proceso ya no existe se aparta y se descarta. Retorna False si otra ejecución tiene el lock; si no se
    puede acceder a la carpeta del orquestador deja una advertencia y continúa.
    '''
    import json
    import time
    import ctypes
    import getpass
    import platform
    from datetime import datetime
    if os.environ.get("ORQUESTADOR_EN_EJECUCION"):
        return True
    info = {"equipo": platform.node(), "usuario": getpass.getuser(), "pid": os.getpid(), "inicio": datetime.now().isoformat(timespec="seconds"), "inicio_ts": time.time(), "origen": f"manual: {LOGGER_NAME}"}
    try:
        for _ in range(2):
            try:
                fd = os.open(BOTS_LOCK_PATH, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
                with os.fdopen(fd, "w", encoding="utf-8") as file:
                    json.dump(info, file)
                return True
            except FileExistsError:
                try:
                    text = BOTS_LOCK_PATH.read_text(encoding="utf-8-sig")
                except FileNotFoundError:
                    continue
                try:
                    holder = json.loads(text)
                except json.JSONDecodeError:
                    holder = {}
                stale = False
                if holder.get("equipo") == platform.node():
                    try:
                        ctypes.windll.kernel32.GetTickCount64.restype = ctypes.c_ulonglong
                        boot_time = time.time() - ctypes.windll.kernel32.GetTickCount64() / 1000
                    except Exception:
                        boot_time = None
                    started_at = holder.get("inicio_ts")
                    if boot_time and (not isinstance(started_at, (int, float)) or started_at < boot_time):
                        stale = True
                    elif holder.get("pid"):
                        stale = not process_alive(holder["pid"], started_at)
                if not stale:
                    logger.error(f"Hay otra ejecución en curso (orquestador u otro bot): {holder or 'sin datos'}. No se ejecuta este bot para no chocar en Chrome, SAP u Outlook. Si no hay nada corriendo, borra el archivo {BOTS_LOCK_PATH}.")
                    return False
                aside_path = BOTS_LOCK_PATH.with_name(f"orquestador.lock.abandonado_{os.getpid()}")
                try:
                    os.replace(BOTS_LOCK_PATH, aside_path)
                except FileNotFoundError:
                    continue
                if aside_path.read_text(encoding="utf-8-sig") != text:
                    try:
                        os.rename(aside_path, BOTS_LOCK_PATH)
                    except OSError:
                        pass
                    logger.error("Otra ejecución tomó el lock en este momento; no se ejecuta este bot.")
                    return False
                logger.warning(f"Lock de bots abandonado descartado: {text}")
                aside_path.unlink(missing_ok=True)
    except OSError as e:
        logger.warning(f"No fue posible verificar el lock de bots en {BOTS_LOCK_PATH} ({e}); se continúa sin él.")
        return True
    return False

def release_bots_lock():
    '''
    Libera el lock de bots solo si lo tomó este proceso (ejecución manual).
    '''
    import json
    if os.environ.get("ORQUESTADOR_EN_EJECUCION"):
        return
    try:
        if json.loads(BOTS_LOCK_PATH.read_text(encoding="utf-8-sig")).get("pid") == os.getpid():
            BOTS_LOCK_PATH.unlink(missing_ok=True)
    except Exception:
        pass

def start_execution():
    '''
    Registra y devuelve la hora a la que inicia el flujo
    '''
    import platform
    start_date = datetime.now()
    logger.info(f"Inicio de la ejecución: {start_date.strftime('%d/%m/%Y %I:%M %p')}")
    logger.info(f"Script: {Path(__file__).resolve()} | Equipo: {platform.node()} | Python {platform.python_version()} | PID {os.getpid()}")
    flags = ', '.join(f'{name}={value}' for name, value in globals().items() if name.isupper() and isinstance(value, bool))
    if flags:
        logger.info(f"Configuración: {flags}")
    return start_date

def end_execution(start, exit_code=None):
    '''
    Registra la hora a la que finaliza el flujo, su duración total y el resumen de la ejecución
    (resultado de cada paso, advertencias, errores y resultado final).
    '''
    try:
        end = datetime.now()
        logger.info(f"Fin de ejecución: {end.strftime('%d/%m/%Y %I:%M %p')}")
        if start is not None:
            duration = end - start
            h, r = divmod(duration.total_seconds(), 3600)
            m, s = divmod(r, 60)
            logger.info(f"Duración total: {int(h):02}:{int(m):02}:{int(s):02}")
        logger.info("---------- RESUMEN DE LA EJECUCIÓN ----------")
        for step_name, status, elapsed in execution_steps:
            logger.info(f"{step_name} | {status} | {elapsed}")
        for handler in logger.handlers:
            if isinstance(handler, ResilientFileHandler) and handler.fallback_lines:
                logger.warning(f"{handler.fallback_lines} línea(s) de este log no se pudieron escribir en la carpeta de red y quedaron en el respaldo local: {handler.fallback_path}")
        counter = next((handler for handler in logger.handlers if isinstance(handler, LevelCounter)), None)
        counts = counter.counts if counter is not None else {}
        warnings = counts.get("WARNING", 0)
        errors = counts.get("ERROR", 0) + counts.get("CRITICAL", 0)
        if exit_code == 0 and errors == 0:
            logger.info(f"RESULTADO: EXITOSA | exit code {exit_code} | líneas WARNING: {warnings} | líneas ERROR: {errors}")
        elif exit_code == 0:
            logger.error(f"RESULTADO: COMPLETADA CON ERRORES | exit code {exit_code} | líneas WARNING: {warnings} | líneas ERROR: {errors}")
        else:
            logger.error(f"RESULTADO: FALLIDA | exit code {exit_code} | líneas WARNING: {warnings} | líneas ERROR: {errors}")
    except Exception as e:
        logger.error(f"Ocurrió un error al registrar la hora de finalización de la ejecución del script:\n\n {str(e)} \n\n", exc_info=True)

# ---LOGGER Y CREDENCIALES---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

logger = logging.getLogger(LOGGER_NAME)
config = None
execution_steps = []

# ---FLUJO PRINCIPAL---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

def main():
    '''
    Flujo principal de la automatización.
    '''
    global config
    exit_code = 0
    apply_arguments()
    init_logger()
    start = start_execution()
    try:
        if not acquire_bots_lock():
            exit_code = 1
            return exit_code
        try:
            config = load_credentials()
        except Exception as e:
            logger.critical(f"No fue posible cargar las credenciales desde las variables de entorno:\n\n {str(e)} \n\n", exc_info=True)
            exit_code = 1
            return exit_code

        downloads_ok = True

        if DESCARGAR_S_P00 or DESCARGAR_FAGLL:
            dates = get_dates()
            if dates is None:
                exit_code = 1
                return exit_code
            start_date, end_date = dates
        else:
            skip_step("Selección de fechas", "no hay descargas activas")

        if DESCARGAR_S_P00:
            downloads_ok &= download_S_P00(start_date, end_date)
        else:
            skip_step("Descarga informe S_P00", "DESCARGAR_S_P00=False")

        if DESCARGAR_FAGLL:
            downloads_ok &= download_FAGLL(start_date, end_date)
        else:
            skip_step("Descarga informe FAGLL", "DESCARGAR_FAGLL=False")

        report_path = None
        if GENERAR_INFORME_FINAL:
            if downloads_ok:
                report_path = generate_final_report()
            else:
                skip_step("Generación de Resultado.xlsx", "falló alguna descarga (se evitaría cruzar información incompleta o vieja)", is_error=True)
        else:
            report_path = existing_report_from_today()

        if ENVIAR_CORREO:
            if report_path:
                if not send_mail(report_path):
                    exit_code = 1
            else:
                skip_step("Envío de correo", "no hay un informe válido", is_error=True)
                exit_code = 1
        else:
            skip_step("Envío de correo", "ENVIAR_CORREO=False")

        if not downloads_ok or (GENERAR_INFORME_FINAL and not report_path):
            exit_code = 1
    except KeyboardInterrupt:
        logger.critical("Ejecución interrumpida manualmente (Ctrl+C).")
        exit_code = 1
    except Exception as e:
        logger.error(f"Ocurrió un error en el flujo principal:\n\n {str(e)} \n\n", exc_info=True)
        exit_code = 1
    finally:
        release_bots_lock()
        end_execution(start, exit_code)
    return exit_code

if __name__ == "__main__":
    sys.exit(main())
