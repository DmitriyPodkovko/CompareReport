from PIL import Image

img = Image.open("sunflower.jpg")
img = img.resize((256, 256))
img.save("sunflower.ico", format="ICO")
print("Done! The file sunflower.ico has been created.")
