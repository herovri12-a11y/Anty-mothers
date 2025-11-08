import keyboard
import win32gui
import win32con
import win32com.client
import pythoncom
import webbrowser
import urllib.parse
import time

# --- Funciones auxiliares ---

def listar_ventanas_abiertas():
    """Devuelve una lista con los títulos de todas las ventanas visibles."""
    ventanas = []

    def callback(hwnd, _):
        if win32gui.IsWindowVisible(hwnd):
            titulo = win32gui.GetWindowText(hwnd)
            if titulo.strip():
                ventanas.append((hwnd, titulo))
    win32gui.EnumWindows(callback, None)
    return ventanas


def activar_ventana(hwnd):
    """Trae la ventana al frente."""
    pythoncom.CoInitialize()
    shell = win32com.client.Dispatch("WScript.Shell")
    shell.SendKeys('%')
    win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
    win32gui.SetForegroundWindow(hwnd)


def abrir_busqueda_google(termino):
    """Abre una pestaña de Google con la búsqueda especificada."""
    url = "https://www.google.com/search?q=" + urllib.parse.quote(termino)
    webbrowser.open_new_tab(url)
    print(f"🌐 Buscando en Google: {termino}")


# --- Inicio del programa ---

# 1️⃣ Preguntar término de búsqueda
busqueda = input("🔎 ¿Qué quieres buscar en Google cuando presiones F1 + P?: ")

# 2️⃣ Listar ventanas abiertas
ventanas = listar_ventanas_abiertas()
print("\nVentanas abiertas:")

for i, (_, titulo) in enumerate(ventanas, start=1):
    print(f"{i}. {titulo}")

# 3️⃣ Elegir ventana a asociar (por ejemplo, Word)
indice = int(input("\nEscribe el número de la ventana que quieres activar después de abrir Google: ")) - 1
hwnd_seleccionado, titulo_seleccionado = ventanas[indice]
print(f"✅ Seleccionaste: {titulo_seleccionado}")

# 4️⃣ Definir acción del atajo
def accion():
    abrir_busqueda_google(busqueda)
    time.sleep(0.5)  # Espera 1.5 segundos para que el navegador abra
    activar_ventana(hwnd_seleccionado)
    print(f"🔵 Activaste la ventana: {titulo_seleccionado}")

# 5️⃣ Asociar el atajo
keyboard.add_hotkey('f1 + p', accion)

print("\nPresiona F1 + P para abrir Google y luego Word.")
print("Presiona ESC para salir.")
keyboard.wait('esc')
