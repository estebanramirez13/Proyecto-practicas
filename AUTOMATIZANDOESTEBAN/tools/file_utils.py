"""
Utilitario para verificar y liberar archivos bloqueados
"""
import os
import time
import psutil

def is_file_locked(filepath):
    """
    Verifica si un archivo está siendo usado por otro proceso
    """
    try:
        # Intentar abrir en modo exclusivo
        with open(filepath, 'a') as f:
            pass
        return False
    except IOError:
        return True

def wait_for_file_unlock(filepath, timeout=10, check_interval=0.5):
    """
    Espera hasta que un archivo esté disponible
    
    Args:
        filepath: Ruta del archivo
        timeout: Tiempo máximo de espera en segundos
        check_interval: Intervalo entre checks en segundos
    
    Returns:
        True si el archivo se liberó, False si timeout
    """
    start_time = time.time()
    
    while time.time() - start_time < timeout:
        if not is_file_locked(filepath):
            return True
        time.sleep(check_interval)
    
    return False

def get_processes_using_file(filepath):
    """
    Obtiene lista de procesos que están usando un archivo
    """
    processes = []
    filepath = os.path.abspath(filepath)
    
    for proc in psutil.process_iter(['pid', 'name']):
        try:
            for item in proc.open_files():
                if item.path == filepath:
                    processes.append({
                        'pid': proc.info['pid'],
                        'name': proc.info['name']
                    })
        except (psutil.NoSuchProcess, psutil.AccessDenied, psutil.ZombieProcess):
            pass
    
    return processes

def is_onedrive_syncing(filepath):
    """
    Detecta si OneDrive está sincronizando un archivo
    """
    # Buscar proceso OneDrive
    onedrive_running = False
    for proc in psutil.process_iter(['name']):
        try:
            if 'onedrive' in proc.info['name'].lower():
                onedrive_running = True
                break
        except (psutil.NoSuchProcess, psutil.AccessDenied):
            pass
    
    if not onedrive_running:
        return False
    
    # Si el archivo está en OneDrive y hay proceso activo
    filepath_lower = filepath.lower()
    if 'onedrive' in filepath_lower:
        # Verificar archivos de lock de OneDrive
        dirname = os.path.dirname(filepath)
        basename = os.path.basename(filepath)
        lock_file = os.path.join(dirname, f"~${basename}")
        
        return os.path.exists(lock_file)
    
    return False

if __name__ == "__main__":
    import sys
    
    if len(sys.argv) < 2:
        print("Uso: py file_utils.py <archivo>")
        sys.exit(1)
    
    filepath = sys.argv[1]
    
    print(f"Archivo: {filepath}")
    print(f"Existe: {os.path.exists(filepath)}")
    print(f"Bloqueado: {is_file_locked(filepath)}")
    print(f"OneDrive sincronizando: {is_onedrive_syncing(filepath)}")
    
    processes = get_processes_using_file(filepath)
    if processes:
        print(f"\nProcesos usando el archivo:")
        for p in processes:
            print(f"  - {p['name']} (PID: {p['pid']})")
    else:
        print("\nNingún proceso está usando el archivo")
    
    if is_file_locked(filepath):
        print(f"\n⏳ Esperando a que el archivo se libere (máximo 10s)...")
        if wait_for_file_unlock(filepath, timeout=10):
            print("✅ Archivo liberado")
        else:
            print("❌ Timeout - el archivo sigue bloqueado")
