import os
import time
import base64
from email.mime.text import MIMEText
from dotenv import load_dotenv
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError

# Cargar variables de entorno desde el archivo .env
load_dotenv()

# --- CONFIGURACIÓN (cargada desde .env) ---
SPREADSHEET_ID = os.getenv('SPREADSHEET_ID')
SHEET_NAMES = [name.strip() for name in os.getenv('SHEET_NAMES', '').split(',')]
TEMPLATE_IDS = [id.strip() for id in os.getenv('TEMPLATE_IDS', '').split(',')]
FOLDER_IDS = [id.strip() for id in os.getenv('FOLDER_IDS', '').split(',')]
MONITOR_INTERVAL_SECONDS = int(os.getenv('MONITOR_INTERVAL_SECONDS', 60))
DELAY_AFTER_DETECTION_SECONDS = int(os.getenv('DELAY_AFTER_DETECTION_SECONDS', 120))

# --- Mapeo para 'ActaEntrantePaga' y 'ActaMáximaAutoridadPaga' ---
ENTRANTE_MAXIMA_AUTORIDAD_MAPPING = {
    'ciudadSuscripcion': '{{Ciudad}}',
    'fechaSuscripcion': '{{fechasuscripcion}}',
    'horaSuscripcion': '{{hora}}',
    'nombreOrgano': '{{nombreinstitucion}}',
    'direccionOrgano': '{{direccionubicacion}}',
    'nombreServidorEntrante': '{{nombreservidorentra}}',
    'cedulaServidorEntrante': '{{CIservidorentra}}',
    'profesionServidorEntrante': '{{profesionentra}}',
    'denominacionCargo': '{{denominacion}}',
    'designacionServidorEntrante': '{{designacionentra}}',
    'nombreServidorSaliente': '{{nombreservidorsaliente}}',
    'cedulaServidorSaliente': '{{CIservidorsaliente}}',
    'nombreTestigo1': '{{nombretestigo1}}',
    'profesionTestigo1': '{{profesiontestigo1}}',
    'cedulaTestigo1': '{{CItestigo1}}',
    'nombreTestigo2': '{{nombretestigo2}}',
    'profesionTestigo2': '{{profesiontestigo2}}',
    'cedulaTestigo2': '{{CItestigo2}}',
    'nombreAuditor': '{{nombreauditor}}',
    'profesionAuditor': '{{profesionauditor}}',
    'cedulaAuditor': '{{CIauditor}}',
    'motivoEntrega': '{{motivoentrega}}',
    'anexo6': '{{anexoVI}}',
    'anexos': '{{anexoextra}}',
    "estadoSuscripcion": '{{estado}}',
}

# --- Mapeo específico para 'ActaSalientePaga' ---
SALIENTE_MAPPING = {
    "ciudadSuscripcion": '{{ciudad}}',
    "estadoSuscripcion": '{{estado}}',
    "horaSuscripcion": '{{hora}}',
    "fechaSuscripcion": '{{fechasuscripcion}}',
    "nombreOrgano": '{{nombreinstitucion}}',
    "direccionOrgano": '{{direccionubicacion}}',
    "denominacionCargoEntrega": '{{cargoentrega}}',
    "nombreServidorSaliente": '{{nombreservidorentrega}}',
    "cedulaServidorSaliente": '{{CIservidorentraga}}',
    "designacionServidorSaliente": '{{designacionentrega}}',
    "motivoEntrega": '{{motivoentrega}}',
    "nombreServidorRecibe": '{{nombreservidorrecibe}}',
    "cedulaServidorRecibe": '{{CIservidorrecibe}}',
    "designacionServidorRecibe": '{{designacionrecibe}}',
}

# --- Diccionario principal que asigna un mapeo de datos a cada hoja ---
SHEET_MAPPINGS = {
    'ActaSalientePaga': SALIENTE_MAPPING,
    'ActaEntrantePaga': ENTRANTE_MAXIMA_AUTORIDAD_MAPPING,
    'ActaMáximaAutoridadPaga': ENTRANTE_MAXIMA_AUTORIDAD_MAPPING,
}

# --- Mapeo de Anexos (común para todas las hojas) ---
ANEXOS_MAPPING = {
    '{{anexo1}}': 'Anexo_1', '{{anexo2}}': 'Anexo_2', '{{anexo3}}': 'Anexo_3',
    '{{anexo4}}': 'Anexo_4', '{{anexo5}}': 'Anexo_5', '{{anexo6}}': 'Anexo_6',
    '{{anexo7}}': 'Anexo_7', '{{anexo8}}': 'Anexo_8', '{{anexo9}}': 'Anexo_9',
    '{{anexo10}}': 'Anexo_10', '{{anexo11}}': 'Anexo_11', '{{anexo12}}': 'Anexo_12',
    '{{anexo13}}': 'Anexo_13', '{{anexo14}}': 'Anexo_14', '{{anexo15}}': 'Anexo_15',
    '{{anexo16}}': 'Anexo_16', '{{anexo17}}': 'Anexo_17', '{{anexo18}}': 'Anexo_18',
    '{{anexo19}}': 'Anexo_19', '{{anexo20}}': 'Anexo_20', '{{anexo21}}': 'Anexo_21',
    '{{anexo22}}': 'Anexo_22', '{{anexo23}}': 'Anexo_23', '{{anexo24}}': 'Anexo_24',
    '{{anexo25}}': 'Anexo_25', '{{anexo26}}': 'Anexo_26', '{{anexo27}}': 'Anexo_27',
    '{{anexo28}}': 'Anexo_28', '{{anexo29}}': 'Anexo_29', '{{anexo30}}': 'Anexo_30',
    '{{anexo31}}': 'Anexo_31', '{{anexo32}}': 'Anexo_32', '{{anexo33}}': 'Anexo_33',
    '{{anexo34}}': 'Anexo_34', '{{anexo35}}': 'Anexo_35',
    '{{anexo36}}': 'Anexo_36', '{{anexo37}}': 'Anexo_37',
    '{{anexo38}}': 'Anexo_38', '{{anexo39}}': 'Anexo_39',
    '{{anexo40}}': 'Anexo_40', '{{anexo41}}': 'Anexo_41',
    '{{anexo42}}': 'Anexo_42', '{{anexo43}}': 'Anexo_43',
    '{{anexo44}}': 'Anexo_44', '{{anexo45}}': 'Anexo_45',
    '{{anexo46}}': 'Anexo_46', '{{anexo47}}': 'Anexo_47',
    '{{anexo48}}': 'Anexo_48', '{{anexo49}}': 'Anexo_49',
    '{{anexo50}}': 'Anexo_50', '{{anexo51}}': 'Anexo_51',
    '{{anexo52}}': 'Anexo_52', '{{anexo53}}': 'Anexo_53',
    '{{anexo54}}': 'Anexo_54', '{{anexo55}}': 'Anexo_55',
    '{{anexo56}}': 'Anexo_56'
}

# Scopes para todas las APIs de Google necesarias
SCOPES = [
    'https://www.googleapis.com/auth/spreadsheets', 'https://www.googleapis.com/auth/drive',
    'https://www.googleapis.com/auth/docs', 'https://www.googleapis.com/auth/gmail.send'
]

def autenticar_google():
    """Gestiona la autenticación del usuario y devuelve los servicios de la API."""
    creds = None
    if os.path.exists('token.json'):
        creds = Credentials.from_authorized_user_file('token.json', SCOPES)
    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            flow = InstalledAppFlow.from_client_secrets_file('credentials.json', SCOPES)
            creds = flow.run_local_server(port=0)
        with open('token.json', 'w') as token:
            token.write(creds.to_json())
    return (build('drive', 'v3', credentials=creds), build('sheets', 'v4', credentials=creds),
            build('docs', 'v1', credentials=creds), build('gmail', 'v1', credentials=creds))

def send_email(service, to_address, cc_address, subject, message_text, doc_link):
    """Crea y envía una notificación por correo electrónico."""
    full_message_text = f"{message_text}\n\nPuede acceder al documento aquí: {doc_link}"
    message = MIMEText(full_message_text)
    message['to'] = to_address
    if cc_address: message['cc'] = cc_address
    message['subject'] = subject
    raw_message = base64.urlsafe_b64encode(message.as_bytes()).decode()
    body = {'raw': raw_message}
    try:
        service.users().messages().send(userId='me', body=body).execute()
        print(f"    -> 📧 Correo enviado a {to_address} (y a {cc_address} si aplica).")
    except HttpError as error:
        print(f"    -> ❌ Error al enviar correo: {error}")

def to_column_name(index):
    """Convierte un índice de columna basado en cero a notación A1."""
    name = ''
    dividend = index + 1
    while dividend > 0:
        modulo = (dividend - 1) % 26
        name = chr(65 + modulo) + name
        dividend = (dividend - modulo) // 26
    return name
#llllllllllllllllllllllllllllllllllllllllllllllllllllllllll
def process_row(drive, sheets, docs, gmail, header, row, row_index, sheet_name, template_id, folder_id):
    """Procesa una fila para generar un documento, enviarlo y actualizar la hoja."""
    print(f'\n📄 Procesando fila {row_index} de la hoja "{sheet_name}"...')
    server_name = ''
    try:
        if 'nombreServidorEntrante' in header: server_name = row[header.index('nombreServidorEntrante')]
        elif 'nombreServidorSaliente' in header: server_name = row[header.index('nombreServidorSaliente')]
    except (ValueError, IndexError):
        print("     -> 🟡 Advertencia: No se encontraron columnas de nombre de servidor para el título.")
    
    new_doc_title = f"Acta de Entrega - {server_name or f'Fila {row_index}'}"
    copied_file = None
    for attempt in range(3):
        try:
            copied_file = drive.files().copy(fileId=template_id, body={'name': new_doc_title, 'parents': [folder_id]}).execute()
            print(f"     -> Documento creado con éxito: {copied_file.get('id')}")
            break
        except Exception as e:
            print(f"     -> ⚠️ Intento {attempt + 1} fallido al crear el documento: {e}")
            if attempt < 2:
                time.sleep(2 ** attempt)
            else:
                print(f"     -> ❌ Error definitivo al crear el documento después de 3 intentos.")
                return

    if not copied_file: return

    new_doc_id = copied_file.get('id')
    requests = []
    current_mapping = SHEET_MAPPINGS.get(sheet_name)
    
    if not current_mapping:
        print(f"     -> 🟡 Advertencia: No se encontró un mapeo de datos para la hoja '{sheet_name}'.")
    else:
        for column_name, placeholder in current_mapping.items():
            try:
                col_index = header.index(column_name)
                value = row[col_index] if len(row) > col_index else ''
                requests.append({'replaceAllText': {'containsText': {'text': placeholder, 'matchCase': False}, 'replaceText': str(value)}})
            except ValueError:
                print(f"     -> 🟡 ADVERTENCIA: La columna '{column_name}' del script no se encontró en las cabeceras de la hoja. Se omitirá este campo.")

    # --- INICIO DE LÓGICA ESPECIAL PARA ANEXOS (AHORA PARA MÚLTIPLES HOJAS) ---
    sheets_con_reglas_especiales = ['ActaSalientePaga', 'ActaEntrantePaga', 'ActaMáximaAutoridadPaga']
    if sheet_name in sheets_con_reglas_especiales:
        print(f"     -> Aplicando reglas especiales de anexos para '{sheet_name}'...")
        
        # Lógica para Anexo VI
        try:
            anexo_vi_col_index = header.index('Anexo_VI')
            anexo_vi_value = row[anexo_vi_col_index] if len(row) > anexo_vi_col_index else ''
            
            if anexo_vi_value.strip():
                # Si hay contenido, se reemplaza y se añade la nueva línea
                replacement_text = f"{anexo_vi_value}\nVER ANEXO 6"
            else:
                # Si no hay contenido, se borra el marcador
                replacement_text = ""
            
            requests.append({'replaceAllText': {'containsText': {'text': '{{anexoVI}}', 'matchCase': False}, 'replaceText': replacement_text}})
            print("     -> Regla para {{anexoVI}} preparada.")
        except ValueError:
            # Esta advertencia es normal si una de las hojas no tiene la columna 'Anexo_VI'
            print(f"     -> 🟡 Info: No se encontró la columna 'Anexo_VI' en '{sheet_name}'. No se procesará {{anexoVI}}.")

        # Lógica para Anexo VII
        try:
            anexo_vii_col_index = header.index('Anexos_VII')
            anexo_vii_value = row[anexo_vii_col_index] if len(row) > anexo_vii_col_index else ''
            
            if anexo_vii_value.strip().lower() == 'no aplica' or not anexo_vii_value.strip():
                replacement_text = ""
            else:
                replacement_text = f"Anexo Séptimo: Otros anexos del acta: {anexo_vii_value}"
            
            requests.append({'replaceAllText': {'containsText': {'text': '{{anexoVII}}', 'matchCase': False}, 'replaceText': replacement_text}})
            print("     -> Regla para {{anexoVII}} preparada.")
        except ValueError:
            # Esta advertencia es normal si una de las hojas no tiene la columna 'Anexos_VII'
            print(f"     -> 🟡 Info: No se encontró la columna 'Anexos_VII' en '{sheet_name}'. No se procesará {{anexoVII}}.")
    # --- FIN DE LÓGICA ESPECIAL ---

    # Reemplazos de Anexos (lógica común para todas las hojas)
    for placeholder, column_name in ANEXOS_MAPPING.items():
        try:
            col_index = header.index(column_name)
            value = row[col_index] if len(row) > col_index else ''
            requests.append({'replaceAllText': {'containsText': {'text': placeholder, 'matchCase': False}, 'replaceText': str(value)}})
        except ValueError:
            requests.append({'replaceAllText': {'containsText': {'text': placeholder, 'matchCase': False}, 'replaceText': ''}})
    
    if requests:
        try:
            docs.documents().batchUpdate(documentId=new_doc_id, body={'requests': requests}).execute()
            print('     -> ✏️ Documento completado con los datos.')
        except Exception as e:
            print(f"     -> ❌ Error al actualizar el documento: {e}")

    new_link = f'https://docs.google.com/document/d/{new_doc_id}/edit'
    user_email = row[header.index('email')] if 'email' in header and len(row) > header.index('email') else None
    
    if user_email:
        send_email(gmail, user_email, None, f"Nuevo Documento Generado: {new_doc_title}", "Se ha generado un nuevo documento.", new_link)
    
    try:
        link_col_index = header.index('LinkDocumento')
        link_col_letter = to_column_name(link_col_index)
        update_range = f"'{sheet_name}'!{link_col_letter}{row_index}"
        sheets.spreadsheets().values().update(spreadsheetId=SPREADSHEET_ID, range=update_range, valueInputOption='USER_ENTERED', body={'values': [[new_link]]}).execute()
        print(f"     -> 🔗 Enlace actualizado en la celda {link_col_letter}{row_index} de la hoja '{sheet_name}'.")
    except ValueError:
        print("     -> ❌ Error: No se encontró la columna 'LinkDocumento' para actualizar el enlace.")

def main():
    """Bucle principal con reinicio automático en caso de error."""
    while True:  # Bucle externo para reiniciar el script si falla
        try:
            if not all([SPREADSHEET_ID, SHEET_NAMES, TEMPLATE_IDS, FOLDER_IDS]):
                print("❌ Error Crítico: Faltan variables en .env.")
                return

            if not (len(SHEET_NAMES) == len(TEMPLATE_IDS) == len(FOLDER_IDS)):
                print("❌ Error Crítico: El número de hojas, plantillas y carpetas en .env no coincide.")
                return

            drive, sheets, docs, gmail = autenticar_google()
            print('✅ Autenticación exitosa. Iniciando monitoreo...')
            last_processed_rows = {}

            for name in SHEET_NAMES:
                try:
                    result = sheets.spreadsheets().values().get(spreadsheetId=SPREADSHEET_ID, range=f"'{name}'").execute()
                    rows = result.get('values', [])
                    last_processed_rows[name] = len([row for row in rows if row and any(row)])
                    print(f'- Monitoreando "{name}" a partir de la fila {last_processed_rows[name] + 1}.')
                except HttpError as e:
                    print(f"    -> ❌ Error al inicializar la hoja '{name}': {e}. Será omitida.")

            while True:
                time.sleep(MONITOR_INTERVAL_SECONDS)
                print("\n...Buscando actualizaciones...")
                for i, sheet_name in enumerate(SHEET_NAMES):
                    if sheet_name not in last_processed_rows:
                        continue
                    template_id, folder_id = TEMPLATE_IDS[i], FOLDER_IDS[i]
                    
                    result = sheets.spreadsheets().values().get(spreadsheetId=SPREADSHEET_ID, range=f"'{sheet_name}'").execute()
                    all_rows = result.get('values', [])
                    current_row_count = len([row for row in all_rows if row and any(row)])

                    if current_row_count > last_processed_rows[sheet_name]:
                        print(f'\n✨ Detectadas {current_row_count - last_processed_rows[sheet_name]} filas nuevas en "{sheet_name}". Esperando {DELAY_AFTER_DETECTION_SECONDS}s...')
                        time.sleep(DELAY_AFTER_DETECTION_SECONDS)
                        header = [h.strip() for h in all_rows[0]] if all_rows else []
                        
                        # --- LÍNEA DE DEPURACIÓN AÑADIDA ---
                        print(f"DEBUG: Cabeceras leídas de '{sheet_name}': {header}")
                        # ----------------------------------------------
                        
                        if 'LinkDocumento' not in header:
                            print(f"    -> ❌ Error: Falta la columna 'LinkDocumento' en '{sheet_name}'.")
                            continue
                        
                        start_index = last_processed_rows[sheet_name]
                        rows_to_process = all_rows[start_index:current_row_count]
                        
                        for j, row in enumerate(rows_to_process):
                            row_index_in_sheet = start_index + j + 1
                            if not row or not any(row):
                                continue
                            
                            link_documento_cell = row[header.index('LinkDocumento')] if len(row) > header.index('LinkDocumento') else ''
                            if not link_documento_cell.strip():
                                process_row(drive, sheets, docs, gmail, header, row, row_index_in_sheet, sheet_name, template_id, folder_id)
                        
                        last_processed_rows[sheet_name] = current_row_count
                        print(f'\n✅ Lote de "{sheet_name}" procesado.')

        except FileNotFoundError:
            print("Error: No se encontró 'credentials.json'. El script se detendrá.")
            break
        except Exception as e:
            print(f"--- ⚠️ Ocurrió un error: {e}. Reiniciando el script en {MONITOR_INTERVAL_SECONDS} segundos... ---")
            time.sleep(MONITOR_INTERVAL_SECONDS)

if __name__ == '__main__':
    main()