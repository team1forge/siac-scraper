# siac-scraper

Robot que consulta RUCs en **SIAC Único** (portal de distribuidores de TIM) y guarda en un CSV los datos del cliente: razón social, contacto, representante legal, teléfono y correo.

Solo funciona en **Windows**: usa `pywinauto` para teclear las credenciales en la ventana de autenticación de Windows, el Administrador de credenciales para la contraseña y Tkinter para la pantalla de carga.

## Archivos

| Archivo | Qué hace |
|---|---|
| `toques_y_selenium.py` | Robot principal: abre el portal, entra a SIAC Único y recorre los RUCs del Excel. |
| `pantalla_carga.py` | Ventana de progreso mientras el robot trabaja, y resumen si el programa se cae. |
| `divisor_csv.py` | Separa `resultado_rucs.csv` en `rucs_validos.csv` y `rucs_vacios.csv`. |

## Requisitos

- Windows 10 u 11.
- Python 3.9 o superior, instalado desde python.org con la opción **tcl/tk and IDLE** marcada (trae Tkinter).
- Google Chrome o Microsoft Edge.
- Acceso a la VPN de TIM y un usuario del portal de distribuidores.

## Instalación

```
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
```

Selenium descarga solo el driver del navegador (Selenium Manager). Si hay un `chromedriver.exe` viejo en el PATH (por ejemplo, en `C:\chromedriver`), bórralo o actualízalo: si no coincide con la versión de Chrome, el navegador no abre.

## Uso

1. **Conecta la VPN a mano.** El script no la toca.
2. La primera vez, guarda la contraseña en el Administrador de credenciales de Windows:
   ```
   python toques_y_selenium.py --guardar-password
   ```
3. Pon el Excel con los RUCs en la carpeta (por defecto `80k.xlsx`; la columna RUC/documento se detecta sola) y ejecuta:
   ```
   python toques_y_selenium.py
   ```

Otras opciones:

```
python toques_y_selenium.py --verificar-password        # prueba la contraseña guardada contra el portal
python toques_y_selenium.py --guardar-password-portal   # contraseña aparte para el portal (ver abajo)
python toques_y_selenium.py --metricas                  # resumen del CSV: OK / sin datos / bloqueo / fallo
python toques_y_selenium.py --reintentar-fallos         # vuelve a buscar solo los RUC con FALLO (máx. 3 fallos por RUC)
python toques_y_selenium.py --excel FPP_..._3.xlsx      # usar otro Excel de entrada sin editar el código
python divisor_csv.py                                   # separa válidos y vacíos de resultado_rucs.csv
python divisor_csv.py otro_resultado.csv                # lo mismo, con otro CSV de entrada
```

Por defecto el portal usa el mismo usuario y contraseña que la VPN. Si usa otros, pon `REUSAR_CREDENCIALES_VPN = False`, ajusta `USUARIO_PORTAL` y guarda esa contraseña con `--guardar-password-portal`.

## Configuración

Está al inicio de `toques_y_selenium.py`, en la sección `CONFIG`. Lo que más se cambia:

| Variable | Para qué |
|---|---|
| `USUARIO_VPN` | Usuario con el que se entra a la VPN y al portal. |
| `ARCHIVO_VALORES`, `HOJA_VALORES`, `COLUMNA_VALORES` | Excel de entrada, hoja y columna de RUCs (`None` = detectar sola). |
| `VALOR_BUSQUEDA` | Un solo RUC para probar. Vacío = recorre todo el Excel. |
| `NAVEGADOR` | `"chrome"` o `"edge"`. |
| `PAUSA_TECLA`, `ESPERA_FOCO` | Súbelos si la ventana de credenciales se come caracteres. |
| `PAUSA_ENTRE_BUSQUEDAS` y los `TIMEOUT_*` | Tiempos de espera; súbelos si la red está lenta. |
| `MANTENER_ABIERTO` | `True` deja el navegador abierto al terminar. |
| `PANTALLA_CARGA` | `False` para trabajar sin la ventana de progreso. |

## Resultado

`resultado_rucs.csv` (UTF-8 con BOM, para que Excel muestre bien las tildes), con las columnas:

```
ruc, estado_ruc, cliente, contacto, representante_legal, telefono, email, estado, detalle
```

| `estado` | `estado_ruc` | Significado |
|---|---|---|
| `OK` | `VALIDO` | Se leyó la ficha del cliente. |
| `SIN_DATOS` | `VACIO` | SIAC no tiene datos para ese RUC. |
| `FALLO` | `VACIO` | El robot no pudo completar la consulta (en `detalle` está el motivo). |
| `BLOQUEO` | `BLOQUEADO` | SIAC respondió "No está autorizado". |

Si el navegador se cae, el robot lo abre de nuevo y retoma desde el último RUC guardado en el CSV. Si el mismo RUC tumba el navegador `MAX_CAIDAS_POR_RUC` veces, lo guarda como `FALLO` y sigue con el siguiente; tras `MAX_REINICIOS_SIN_AVANCE` reinicios seguidos sin guardar nada, se detiene.

## Problemas comunes

| Síntoma | Qué hacer |
|---|---|
| El navegador no abre o falla al arrancar. | Cierra cualquier Chrome/Edge que esté usando la carpeta `perfil_*` y revisa que no haya un `chromedriver.exe` viejo en el PATH. |
| La ventana de credenciales queda incompleta o rechaza la contraseña. | Prueba con `--verificar-password`; si la contraseña es correcta, sube `PAUSA_TECLA` y `ESPERA_FOCO`. |
| "No se pudo conectar" o el portal no carga. | La VPN no está conectada. |
| Muchos `FALLO` seguidos. | Sube los `TIMEOUT_*` y revisa el motivo en la columna `detalle`. |

## Seguridad

- La contraseña **nunca** va en el código: se guarda en el Administrador de credenciales de Windows (`keyring`).
- Los Excel y CSV tienen datos personales de clientes y los perfiles de navegador (`perfil_*/`) tienen sesiones abiertas. Todos están en `.gitignore`: no los subas al repositorio.
