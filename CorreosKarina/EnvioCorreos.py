import time
import os
import csv
import smtplib
import urllib.parse
from email.message import EmailMessage

RUTA_CARPETA = rf"\\192.168.0.96\Servidor$$\XML\LayoutsDisposiciones"

def EnviarCorreo(correo, nombre):
    base_url = "https://docs.google.com/forms/d/e/1FAIpQLSeHZL1mMYA94xEyGe4qEGtrjlqmyc3eKjwvFzF0VSU72dOvhQ/viewform"
    entry_nombre = "entry.833193320"
    entry_valor = "entry.1073911087"
    nombre_codificado = urllib.parse.quote(nombre)
    asunto = "Tu opinión es clave para seguir mejorando 🤝"
    
    cuerpo_html = f"""
    <html>
        <body style="font-family: Arial, sans-serif; color: #333; line-height: 1.6; margin: 0; padding: 0;">
            <div style="max-width: 800px; margin: 0 auto; border: 1px solid #ddd; padding: 20px; border-radius: 10px;">
                
                <div style="text-align: center; width: 100%;">
                    <img src="cid:logo" width="250" height="100" style="display: block; margin: 0 auto;">
                </div>

                <div style="text-align: center; width: 100%; margin-top: 20px;">
                    <img src="cid:imagen_principal" height="400" style="display: block; margin: 0 auto;">
                </div>
                
                <div style="text-align: left; margin-top: 20px;">
                    <p style="color: #2c3e50;">Estimado/a socio/a</p>
                    <p>En <strong> Unión de Crédito General </strong> trabajamos todos los días para ofrecerte soluciones 
                    financieras que realmente aporten valor a tu empresa. 
                    Por eso, tu opinión es muy importante para nosotros.</p>
                    <p style="color: #2c3e50;">  Te invitamos a responder una breve encuesta (1 sola pregunta) 
                    que no te tomará más de un minuto y nos ayudará a seguir mejorando nuestro servicio.
                    </p>
                </div>

                <div style="text-align: center; margin: 30px 0; width: 100%;">
                    <table role="presentation" cellspacing="0" cellpadding="0" border="0" style="margin: 0 auto;">
                        <tr>
                            <td style="padding: 0 4px;"><a href="{base_url}?usp=pp_url&{entry_nombre}={nombre_codificado}&{entry_valor}=1" style="background-color: #0e273f; color: #ffffff; display: block; padding: 10px 10px; text-decoration: none; font-weight: bold; border-radius: 4px; text-align: center;">1</a></td>
                            <td style="padding: 0 4px;"><a href="{base_url}?usp=pp_url&{entry_nombre}={nombre_codificado}&{entry_valor}=2" style="background-color: #0e273f; color: #ffffff; display: block; padding: 10px 10px; text-decoration: none; font-weight: bold; border-radius: 4px; text-align: center;">2</a></td>
                            <td style="padding: 0 4px;"><a href="{base_url}?usp=pp_url&{entry_nombre}={nombre_codificado}&{entry_valor}=3" style="background-color: #0e273f; color: #ffffff; display: block; padding: 10px 10px; text-decoration: none; font-weight: bold; border-radius: 4px; text-align: center;">3</a></td>
                            <td style="padding: 0 4px;"><a href="{base_url}?usp=pp_url&{entry_nombre}={nombre_codificado}&{entry_valor}=4" style="background-color: #0e273f; color: #ffffff; display: block; padding: 10px 10px; text-decoration: none; font-weight: bold; border-radius: 4px; text-align: center;">4</a></td>
                            <td style="padding: 0 4px;"><a href="{base_url}?usp=pp_url&{entry_nombre}={nombre_codificado}&{entry_valor}=5" style="background-color: #0e273f; color: #ffffff; display: block; padding: 10px 10px; text-decoration: none; font-weight: bold; border-radius: 4px; text-align: center;">5</a></td>
                            <td style="padding: 0 4px;"><a href="{base_url}?usp=pp_url&{entry_nombre}={nombre_codificado}&{entry_valor}=6" style="background-color: #0e273f; color: #ffffff; display: block; padding: 10px 10px; text-decoration: none; font-weight: bold; border-radius: 4px; text-align: center;">6</a></td>
                            <td style="padding: 0 4px;"><a href="{base_url}?usp=pp_url&{entry_nombre}={nombre_codificado}&{entry_valor}=7" style="background-color: #0e273f; color: #ffffff; display: block; padding: 10px 10px; text-decoration: none; font-weight: bold; border-radius: 4px; text-align: center;">7</a></td>
                            <td style="padding: 0 4px;"><a href="{base_url}?usp=pp_url&{entry_nombre}={nombre_codificado}&{entry_valor}=8" style="background-color: #0e273f; color: #ffffff; display: block; padding: 10px 10px; text-decoration: none; font-weight: bold; border-radius: 4px; text-align: center;">8</a></td>
                            <td style="padding: 0 4px;"><a href="{base_url}?usp=pp_url&{entry_nombre}={nombre_codificado}&{entry_valor}=9" style="background-color: #0e273f; color: #ffffff; display: block; padding: 10px 10px; text-decoration: none; font-weight: bold; border-radius: 4px; text-align: center;">9</a></td>
                            <td style="padding: 0 4px;"><a href="{base_url}?usp=pp_url&{entry_nombre}={nombre_codificado}&{entry_valor}=10" style="background-color: #0e273f; color: #ffffff; display: block; padding: 10px 10px; text-decoration: none; font-weight: bold; border-radius: 4px; text-align: center;">10</a></td>
                        </tr>
                    </table>
                </div>

                <hr style="border: 0; border-top: 1px solid #eee;">
                <p style="font-size: 0.8em; color: #999; text-align: center;">
                    Este es un mensaje automático, por favor no responda a este correo.
                </p>
            </div>
        </body>
    </html>
    """

    mensaje = EmailMessage()
    mensaje["From"] = "informacion@ucg.com.mx"
    mensaje["To"] = correo
    mensaje["Subject"] = asunto
    mensaje.add_alternative(cuerpo_html, subtype="html")

    try:
        with open("Logo.png", "rb") as img:
            mensaje.get_payload()[0].add_related(img.read(), maintype="image", subtype="png", cid="logo")
        with open("Imaenxd.jpg", "rb") as img:
            mensaje.get_payload()[0].add_related(img.read(), maintype="image", subtype="jpeg", cid="imagen_principal")

        with smtplib.SMTP("ucg.com.mx", 587) as servidor:
            servidor.starttls()
            servidor.login("informacion@ucg.com.mx", "UcG911_@!#")
            servidor.send_message(mensaje)
        return True
    except Exception as e:
        print(f"Error enviando a {correo}: {e}")
        return False

def procesar_archivos():
    if not os.path.exists(RUTA_CARPETA):
        print(f"Ruta no accesible: {RUTA_CARPETA}")
        return

    for archivo_nombre in os.listdir(RUTA_CARPETA):
        if archivo_nombre.endswith(".txt") or archivo_nombre.endswith(".csv"):
            ruta_completa = os.path.join(RUTA_CARPETA, archivo_nombre)
            lineas_actualizadas = []
            cambio_realizado = False

            with open(ruta_completa, "r", encoding="utf-8") as f:
                lector = csv.reader(f)
                for fila in lector:
                    if len(fila) >= 3:
                        correo, nombre, status = fila[0].strip(), fila[1].strip(), fila[2].strip()
                        
                        if status.lower() == "no enviado":
                            print(f"Procesando: {nombre} ({correo})")
                            if EnviarCorreo(correo, nombre):
                                fila[2] = "enviado"
                                cambio_realizado = True
                    
                    lineas_actualizadas.append(fila)

            if cambio_realizado:
                with open(ruta_completa, "w", newline="", encoding="utf-8") as f:
                    escritor = csv.writer(f)
                    escritor.writerows(lineas_actualizadas)
                print(f"Archivo {archivo_nombre} actualizado.")

#if __name__ == "__main__":
#    print("Servicio de monitoreo iniciado...")
#    while True:
#        try:
#            procesar_archivos()
#        except Exception as e:
#            print(f"Error en el ciclo: {e}")
#        
#        time.sleep(20)
#EnviarCorreo("kgonzalez@ucg.com.mx","Karina Gonzalez")
#EnviarCorreo("daudiffred@ucg.com.mx","Diego Audi")
#EnviarCorreo("d1360.audi@gmail.com","Diego Audi")