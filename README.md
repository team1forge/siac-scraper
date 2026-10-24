# siac-scraper

Robot que consulta RUCs en **SIAC Único** (portal de distribuidores de TIM) y guarda en un CSV los datos del cliente: razón social, contacto, representante legal, teléfono y correo.

Solo funciona en **Windows**: usa `pywinauto` para teclear las credenciales en la ventana de autenticación de Windows y Tkinter para la pantalla de carga.

## Archivos

| Archivo | Qué hace |
|---|---|
| `toques_y_selenium.py` | Robot principal: abre el portal, entra a SIAC Único y recorre los RUCs del Excel. |
| `pantalla_carga.py` | Ventana de progreso mientras el robot trabaja, y resumen si el programa se cae. |
| `divisor_csv.py` | Separa `resultado_rucs.csv` en `rucs_validos.csv` y `rucs_vacios.csv`. |

## Instalación

```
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
python toques_y_selenium.py --verificar-password   # prueba la contraseña guardada contra el portal
python toques_y_selenium.py --metricas             # resumen del CSV: OK / sin datos / bloqueo / fallo
python divisor_csv.py                              # separa válidos y vacíos
```

La configuración (usuario, archivo de entrada, navegador, tiempos de espera) está al inicio de `toques_y_selenium.py`, en la sección `CONFIG`.

## Resultado

`resultado_rucs.csv`, con las columnas:

```
ruc, estado_ruc, cliente, contacto, representante_legal, telefono, email, estado, detalle
```

| `estado` | `estado_ruc` | Significado |
|---|---|---|
| `OK` | `VALIDO` | Se leyó la ficha del cliente. |
| `SIN_DATOS` | `VACIO` | SIAC no tiene datos para ese RUC. |
| `FALLO` | `VACIO` | El robot no pudo completar la consulta (en `detalle` está el motivo). |
| `BLOQUEO` | `BLOQUEADO` | SIAC respondió "No está autorizado". |

Si el navegador se cae, el robot lo abre de nuevo y retoma desde el último RUC guardado en el CSV.

## Seguridad

- La contraseña **nunca** va en el código: se guarda en el Administrador de credenciales de Windows (`keyring`).
- Los Excel y CSV tienen datos personales de clientes y los perfiles de navegador (`perfil_*/`) tienen sesiones abiertas. Todos están en `.gitignore`: no los subas al repositorio.
