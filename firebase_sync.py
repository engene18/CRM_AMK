import pyrebase
import threading
import database as db

firebase_config = {
    "apiKey": "AIzaSyCwsuisa75CP19_EkMCTQblUP_aqIutOjU",
    "authDomain": "amk-crm-desktop.firebaseapp.com",
    "databaseURL": "https://amk-crm-desktop-default-rtdb.europe-west1.firebasedatabase.app/",
    "projectId": "amk-crm-desktop",
    "storageBucket": "amk-crm-desktop.firebasestorage.app",
    "messagingSenderId": "387853615403",
    "appId": "1:387853615403:web:3cabd2df0695d00888056e"
}

firebase = pyrebase.initialize_app(firebase_config)
firebase_db = firebase.database()

def _sync_all_thread():
    try:
        clients = db.get_all_clients_simple()
        orders = db.get_all_orders_with_details()
        brigades = db.get_all_brigades()

        clients_data = {str(c[0]): {"name": c[1], "phone": c[2], "address": c[3]} for c in clients}
        orders_data = {str(o[0]): {"client": o[1], "status": o[5], "visit_date": o[7]} for o in orders}
        brigades_data = {str(b[0]): {"name": b[1], "master": b[2], "phone": b[3]} for b in brigades}

        firebase_db.child("clients").set(clients_data)
        firebase_db.child("orders").set(orders_data)
        firebase_db.child("brigades").set(brigades_data)
        print("[Firebase] Синхронизация успешна")
    except Exception as e:
        print(f"[Firebase] Ошибка синхронизации: {e}")

def sync_all_to_firebase():
    threading.Thread(target=_sync_all_thread, daemon=True).start()

# Опционально: загрузить данные из Firebase, если локальная база пуста
def load_initial_data():
    if db.get_total_orders() > 0 or db.get_all_clients_simple():
        return
    try:
        clients_remote = firebase_db.child("clients").get().val()
        if clients_remote:
            for key, data in clients_remote.items():
                db.add_client(data.get("name",""), data.get("phone",""), data.get("address",""))
        print("[Firebase] Начальные данные загружены")
    except Exception as e:
        print(f"[Firebase] Ошибка загрузки: {e}")

       