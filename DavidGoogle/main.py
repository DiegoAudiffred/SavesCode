import requests
from requests.structures import CaseInsensitiveDict

GEOAPIFY_API_KEY = "564cda424f5d46f48525a98718fc7c0b"

def buscar_direccion():
    direccion = input("Ingresa la direccion que deseas consultar: ")
    
    url = "https://api.geoapify.com/v1/geocode/search"
    params = {
        "text": direccion,
        "apiKey": GEOAPIFY_API_KEY
    }
    
    headers = CaseInsensitiveDict()
    headers["Accept"] = "application/json"
    
    resp = requests.get(url, headers=headers, params=params)
    
    print(f"Status Code: {resp.status_code}")
    if resp.status_code == 200:
        print(resp.json())
    else:
        print("Error en la consulta")

if __name__ == "__main__":
    buscar_direccion()