from email.message import EmailMessage
import smtplib

def EnviarCorreo(correo, nombre):
    destinatario = correo
    dominio = "Link para recibir la valoracion"
    url_final = f"{dominio}/"
    asunto = "Tu opinión es clave para seguir mejorando 🤝"
    
    cuerpo_texto = f"""
    {nombre}  
    """

    cuerpo_html = f"""
    <html>
        <body style="font-family: Arial, sans-serif; color: #333; line-height: 1.6; margin: 0; padding: 0;">
            <div style="max-width: 800px; margin: 0 auto; border: 1px solid #ddd; padding: 20px; border-radius: 10px;">
                
                <div style="text-align: center; width: 100%;">
                    <img src="cid:logo" width="250" height="100" style="width: 250px; height: 100px; outline: none; text-decoration: none; border: none; margin: 0 auto;">
                </div>

                <div style="text-align: center; width: 100%; margin-top: 20px;">
                    <img src="cid:imagen_principal" height="400" style="height: 400px; width: auto; outline: none; text-decoration: none; border: none; margin: 0 auto;">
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
                            <td style="padding: 0 4px;"><a href="{url_final}?p=1" style="background-color: #0e273f; color: #ffffff; display: block; padding: 10px 10px; text-decoration: none; font-weight: bold; border-radius: 4px; text-align: center;">1</a></td>
                            <td style="padding: 0 4px;"><a href="{url_final}?p=2" style="background-color: #0e273f; color: #ffffff; display: block; padding: 10px 10px; text-decoration: none; font-weight: bold; border-radius: 4px; text-align: center;">2</a></td>
                            <td style="padding: 0 4px;"><a href="{url_final}?p=3" style="background-color: #0e273f; color: #ffffff; display: block; padding: 10px 10px; text-decoration: none; font-weight: bold; border-radius: 4px; text-align: center;">3</a></td>
                            <td style="padding: 0 4px;"><a href="{url_final}?p=4" style="background-color: #0e273f; color: #ffffff; display: block; padding: 10px 10px; text-decoration: none; font-weight: bold; border-radius: 4px; text-align: center;">4</a></td>
                            <td style="padding: 0 4px;"><a href="{url_final}?p=5" style="background-color: #0e273f; color: #ffffff; display: block; padding: 10px 10px; text-decoration: none; font-weight: bold; border-radius: 4px; text-align: center;">5</a></td>
                            <td style="padding: 0 4px;"><a href="{url_final}?p=6" style="background-color: #0e273f; color: #ffffff; display: block; padding: 10px 10px; text-decoration: none; font-weight: bold; border-radius: 4px; text-align: center;">6</a></td>
                            <td style="padding: 0 4px;"><a href="{url_final}?p=7" style="background-color: #0e273f; color: #ffffff; display: block; padding: 10px 10px; text-decoration: none; font-weight: bold; border-radius: 4px; text-align: center;">7</a></td>
                            <td style="padding: 0 4px;"><a href="{url_final}?p=8" style="background-color: #0e273f; color: #ffffff; display: block; padding: 10px 10px; text-decoration: none; font-weight: bold; border-radius: 4px; text-align: center;">8</a></td>
                            <td style="padding: 0 4px;"><a href="{url_final}?p=9" style="background-color: #0e273f; color: #ffffff; display: block; padding: 10px 10px; text-decoration: none; font-weight: bold; border-radius: 4px; text-align: center;">9</a></td>
                            <td style="padding: 0 4px;"><a href="{url_final}?p=10" style="background-color: #0e273f; color: #ffffff; display: block; padding: 10px 10px; text-decoration: none; font-weight: bold; border-radius: 4px; text-align: center;">10</a></td>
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

    SMTP_HOST = "ucg.com.mx"
    SMTP_PORT = 587
    USUARIO = "informacion@ucg.com.mx"
    CONTRASENA = "UcG911_@!#"

    mensaje = EmailMessage()
    mensaje["From"] = USUARIO
    mensaje["To"] = ", ".join(destinatario) if isinstance(destinatario, list) else destinatario
    mensaje["Subject"] = asunto
    
    mensaje.set_content(cuerpo_texto)
    mensaje.add_alternative(cuerpo_html, subtype="html")

    with open("Logo.png", "rb") as img:
        mensaje.get_payload()[1].add_related(img.read(), maintype="image", subtype="png", cid="logo")

    with open("Imaenxd.jpg", "rb") as img:
        mensaje.get_payload()[1].add_related(img.read(), maintype="image", subtype="jpeg", cid="imagen_principal")

    try:
        servidor = smtplib.SMTP(SMTP_HOST, SMTP_PORT)
        servidor.starttls()
        servidor.login(USUARIO, CONTRASENA)
        servidor.send_message(mensaje)
        servidor.quit()
        print("Correo enviado correctamente")
    except Exception as e:
        print("Error al enviar correo:", e)

EnviarCorreo("d1360.audi@gmail.com")