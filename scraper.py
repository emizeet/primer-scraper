import requests
from bs4 import BeautifulSoup
import openpyxl

url = "https://books.toscrape.com"

respuesta = requests.get(url)
soup = BeautifulSoup(respuesta.text, "html.parser")

libros = soup.find_all("article", class_="product_pod")

# Creamos el archivo Excel
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Libros"
ws.append(["Título", "Precio"])

# Llenamos con los datos
for libro in libros:
    titulo = libro.find("h3").find("a")["title"]
    precio = libro.find("p", class_="price_color").text
    ws.append([titulo, precio])

# Guardamos el archivo
wb.save("libros.xlsx")
print(f"Listo! Se guardaron {len(libros)} libros en libros.xlsx")