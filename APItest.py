import requests
import pandas as pd

url = "https://pokeapi.co/api/v2/type/fire"

response = requests.get(url)
data = response.json()

pokemons = []

for pokemon in data["pokemon"]:

    details = requests.get(pokemon["pokemon"]["url"]).json()

    pokemons.append({
        "name": details["name"],
        "height": details["height"],
        "weight": details["weight"],
        "base_experience": details["base_experience"],
        "type": details["types"][0]["type"]["name"]
    })

df = pd.DataFrame(pokemons)

print(df.head())

df.to_csv("pokemon_fire.csv", index=False)

print("Arquivo salvo!")