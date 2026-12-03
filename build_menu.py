# -*- coding: utf-8 -*-
"""North 6 menu: print HTML and a Canva-editable PowerPoint."""
import html
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Mm, Pt

ROOT = Path(r"C:\Users\Shreyam\Downloads\North6-Menu")
ADDR = "Akhaura Rd, Border, Ram Nagar, Agartala, Tripura 799002"
PHONE = "8777845949"

def I(name, price, desc="", diet="", spicy=False):
    return {"name": name, "price": str(price), "desc": desc, "diet": diet, "spicy": spicy}

EURO = {
    "starters": [
        I("AIR FRIED CHICKEN", 389, "Crumbed and airfried chicken served with garlic aioli and French fries(naf)", "n"),
        I("CHICKEN POPCORN", 289, "Bite sized cheesy chicken pops. Crumb fried with a hint of peri peri & served with traditional tartare sauce", "n"),
        I("CHICKEN WRAP PRAWN", 389, "Big shrimps wrapped in a blanket of chicken then griddled and smoked served with honey mustard sauce", "n"),
        I("FISH N CHIPS", 469, "Traditional english white fish fried in crispy batter, a la orly, served with tartare sauce and french fries.", "n"),
        I("LOADED FRIES BASKET", "299 / 399", "Veg: beans/french fries/paneer pakoda/paan. Non veg: chicken popcorn/french fries, chicken wings/cocktail fish finger", "b"),
        I("JALAPENO CHEESE BALL", 299, "Dripping cheesy jalapeno fritters with olives and cocktail sauce", "v"),
        I("BELGIAN LOADED FRY", "279 / 389", "Belgian style french fries with chilli corn bean & cheese/chicken fajita & cheese.", "b"),
        I("HONEY-GLAZED ONION RINGS", 249, "Sweet vidalia onions, deep fried in beer batter, glazed with thyme honey", "v"),
        I("FISH FINGER", 499, "White fish marinated in tangy parsley cilantro sauce and crumb fried till crispy served with tartare sauce and house dip", "n"),
        I("ORANGE GLAZE FISH", 399, "Caramelised orange flavoured fish served with cream cheese topping", "n"),
    ],
    "soups": [
        I("RED BELLPEPPER CAPPUCCINO", 249, "Roasted bellpepper and cilantro soup with cream foam topping", "v"),
        I("TOMATO BASIL SOUP", 199, "Goodness of Italian tomato and basil infused soup", "v"),
        I("CREME OF MUSHROOM", 249, "Straight from France a creamy soup with strong mushroomy flavor, silky & light.", "v"),
        I("CRÈME OF CHICKEN SOUP", 269, "Mexican subtle tasted soup with sharpness of jalapeno with chicken in broth style", "n"),
    ],
    "sandwiches": [
        I("CLASSIC CHICKEN SANDWICH", 349, "Proper English chicken sandwich on white bread served with salad and fries", "n"),
        I("CHILLY CHEESE TOAST", 299, "Very famous chilli cheese on toast and gratinated", "v"),
    ],
    "pasta": [
        I("AGLIO E OLIO", "229 / 299", "Aglio: garlic / Olio: olive oil. Garlic flavored spaghetti with olive oil and a hint of spices", "b"),
        I("AL ARRABIATA", "229 / 299", "Spicy and tangy tomato sauce", "b"),
        I("ALFREDO", "229 / 299", "Buttery & creamy sauce with parmesan cheese", "b"),
        I("LASAGNE", "289 / 369", "Layered & gratinated Italian bake dish", "b"),
    ],
    "mains": [
        I("BBQ CHICKEN DRUMSTICK SIZZLER", 449, "Char grilled chicken drumstick coated in barbeque sauce served with veggies & herbed rice on a sizzling platter", "n"),
        I("GRILLED CHICKEN SIZZLER", 449, "Grilled chicken steak with veggies & rice on sizzling tray", "n"),
        I("CHELO KEBAB SIZZLER", 549, "Peter cat famous Chelo kebab served with buttered rice and sunny side up", "n"),
        I("CHEESE MEDALLION SIZZLER", 399, "Cottage cheese patty with creamy white sauce with herbed rice.", "v"),
        I("CHICKEN STROGANOFF", 469, "Russian favorite paprika flavored smoked chicken with white cheesy sauce with pesto rice.", "n"),
        I("POT ROASTED MUTTON", 569, "Succulent lamb roasted in a pot with aromatics & vegetables", "n"),
        I("TWO FISH CAKE", 329, "Famous English fish cake out of two types of fish with a citrusy tinge", "n"),
        I("GRILLED CHICKEN STEAK", 369, "Grilled chicken steak with veggies & mash served with pepper sauce and garlic bread.", "n"),
    ],
    "platters": [
        I("NACHOS PLATTER", 379, "Mexican corn tortilla chips served with Mexican refried beans, sour cream & guacamole.", "v"),
        I("BBQ CHICKEN PLATTER", 599, "Chicken in 03 ways: barbequed chicken wings, crispy chicken supreme, grilled chicken sausage with iceberg salad and Ranch.", "n"),
    ],
    "desserts": [
        I("SIZZLING BROWNIE", 229, "Sizzling chocolaty brownie with vanilla ice cream create a twist of temperature in mouth.", "v"),
        I("RASMALAI TRES LECHES", 249, "Rasmalai and condensed milk and saffron infused milk cake.", "v"),
        I("PINEAPPLE CRUMBLE", 249, "English crumble with pineapple or apple depending on season of availability served with ice cream.", "v"),
        I("CHOCOLATE AVALANCHE", 249, "Chocolate too much on a sizzling tray", "v"),
        I("CHOCOLATE MOUSSE", 249, "French creamy chocolate mousse bowl with richness of Belgian chocolate and fluffy in texture.", "v"),
    ],
}

TANDOOR = {
    "lamb": [
        I("CHICKEN BANJARA KEBAB", 369, "Juicy chicken in yellow marination with hint of saffron"),
        I("CHICKEN SEEKH KEBAB", 369, "Juicy minced chicken kebab cooked in tandoor"),
        I("CHRIS GAYLE TANGDI", 449, "Juicy healthy leg pieces of chicken marinated in Carribean spices and cooked in tandoor"),
        I("CLASSIC CHICKEN TIKKA", 369, "Traditional chicken tikka marinated in red masala and griddled in tandoor till juicy"),
        I("MUTTON SEEKH KEBAB", 459, "Juicy minced lamb kebab cooked in tandoor"),
        I("SULTANI KEBAB", 449, "Mutton galauti kebab wrapped ina blanket of chciken tikka."),
        I("TANDOORI CHICKEN FULL / HALF", "499 / 289", "Chicken marinated in indian spices and cooked in tandoor to perfection"),
        I("TANDOORI CHICKEN WINGS", 369, "Chicken wings marinated and griddled in tandoor"),
        I("MUTTON GALAWATI KEBAB", 549, "Lucknawi speciality kebab which melts-in-mouth served with ulte tawa paratha"),
    ],
    "shakahari": [
        I("ACHARI PANEER TIKKA", 349, "Paneer tikka with a twist of indian pickles."),
        I("ALOO NAZAKAT", 349, "Potato stuffed with cottage cheese dry fruits and cooked in tandoor"),
        I("MALAI BROCCOLI", 369, "Creamy flavorful marination on broccoli and cooked in tandoor"),
        I("TIKKA-E-KUMBH", 369, "Veg mixture cooked in tandoor like seekh kebab"),
        I("ROASTED PAPAD", 99, ""),
    ],
    "fish": [
        I("TANDOORI FISH TIKKA", 399, "Traditional fish tikka in ajwaini flavor red marination"),
        I("TANDOORI JHEENGA", 499, "Succulent prawn on skewers"),
        I("WHOLE FISH TANDOORI", 699, "Whole bekti cooked in tandoor"),
    ],
    "platters": [
        I("TANDOORI PLATTER NON-VEG", 699, "Chicken tikka, chicken seekh, mutton seekh, tandoori prawn, ajwani fish tikka served with french fries, tandoori mayo and mint chuteny"),
        I("TANDOORI PLATTER VEG", 599, "Tandoori paneer tikka aachari aloo, cheesy paneer tikka, veg seekh kebab, hara bhara kebab served with french fries, tandoori mayo and mint chutney"),
        I("SEEKH KEBAB NAAN", 449, "A small combo of naan and juicy seekh kebab"),
    ],
    "breads": [
        I("TANDOORI ROTI", 59, "Very common roti from tandoor"),
        I("TANDOORI ROTI BUTTER", 69, "Tandoori roti smeared in butter"),
        I("BLACK SESAME CHARCOAL PIZZA NAAN", 99, "Black seasame naan with western flavor topping"),
        I("BUTTER NAAN / NAAN", "89 / 79", "Naan smeared with butter"),
        I("CHURCHUR NAAN", 89, "Crispy naan with hyderabadi churchur masala"),
        I("GARLIC NAAN", 89, "Naan smeared with butter and chopped garlic"),
        I("LAHSUNI THECHA NAAN", 89, "Chatpata mirch aur lahsooni thecha on naan"),
    ],
}

INDIAN = {
    "starters": [
        I("CHICKEN 65", 329, "Fiery, crispy, and irresistibly spiced — south india's iconic chicken 65!"),
        I("LAMB PEPPER DRY", 549, "Fiery and fragrant, this south indian-style lamb pepper dry is a bold blend of black pepper, curry leaves, and tradition."),
        I("PANEER 65", 309, "Crispy, fiery, and bursting with south Indian spice — paneer 65 is a bold vegetarian delight!"),
        I("PEPPER CHICKEN", 329, "Fiery and fragrant, this south indian-style chicken pepper dry is a bold blend of black pepper, curry leaves, and tradition."),
        I("MALWANI GARLIC PRAWN RAWA FRY", 499, "Succulent prawn marinated in malwani masala with garlic and coated in rawa and deep fried and served with tamarind chutney"),
        I("RAITA", 129, "Cool, creamy, and spiced just right — the perfect raita to refresh every bite."),
        I("GARDEN FRESH SALAD", 129, "A crisp medley of garden-fresh greens with lime and seasoning."),
        I("ONION SALAD", 99, "Onion lachha with masala onion."),
    ],
    "dal": [
        I("DAL MAKHANI", 349, "Creamy, slow-cooked black lentils simmered in rich spices for that classic North Indian indulgence."),
        I("LAHSOONI DAL TADKA", 309, "A hearty lentil delight infused with the rich aroma of garlic and a fiery tadka twist."),
        I("YELLOW DAL FRY", 299, "Homestyle yellow dal tempered with spices—comforting, flavorful, and soul-satisfying in every serving."),
    ],
    "veg": [
        I("ACHARI PANEER TIKKA MASALA", 349, "A fiery and tangy twist on classic paneer tikka, achari paneer tikka masala sizzles with bold Pickling spices in a rich, creamy gravy."),
        I("HANDI KI SABJI", 379, "A rich medley of seasonal vegetables slow-cooked in a traditional clay pot for deep, earthy flavors."),
        I("KADAI PANEER", 349, "A spicy, delight—Kadhai Paneer sizzles with bold flavors, bell peppers, and rustic masalas."),
        I("MALAI KOFTA", 379, "Creamy, rich, and melt-in-the-mouth—Malai Kofta is indulgence in every bite."),
        I("METHI MALAI MATAR MAKHANA", 349, "Creamy, aromatic, and nutty—this Methi Malai Matar Makhana is a luxurious blend of greens and crunch."),
        I("KUMBH MAKAI MATAR MASALA", 389, "Mushrooms cooked with American corn and green peas in a semi spicy red gravy."),
        I("MUSHROOM DO-PYAZA", 379, "Mushrooms cooked with two types of onion in a subtle and spicy gravy."),
        I("PANEER DELHI 6", 349, "Paneer cooked in a old delhi style gravy"),
        I("PANEER KOLHAPURI", 349, "Fiery and flavorful, this panner Kolhapuri brings the bold spices of Maharashtra to your plate."),
        I("PANEER LABABDAR", 349, "Creamy, rich, and indulgently spiced — Paneer Lababdar is comfort in every royal bite, a smooth labab wala gravy"),
        I("PANEER MAKHANI", 349, "Creamy, rich, and indulgently spiced — Paneer Makhani is North Indian comfort in every bite."),
        I("PANEER TIKKA MASALA", 349, "Succulent paneer tikka simmered in a rich, spiced tomato gravy — a North Indian classic that never fails to impress."),
    ],
    "nonveg": [
        I("MURGH KOLHAPURI", 379, "Fiery and flavorful, this Murgh Kolhapuri brings the bold spices of Maharashtra to your plate."),
        I("METHI MALAI MATAR MAKHANA", 349, "Creamy, aromatic, and nutty—this Methi Malai Matar Makhana is a luxurious blend of greens and crunch."),
        I("SMOKED MALAI CHICKEN", 389, "White chicken tandoori in a smokey flavored gravy."),
        I("KADAI MURGH", 369, "A spicy, delight—Kadhai Murg sizzles with bold flavors, bell peppers, and rustic masalas."),
        I("CHICKEN DAKBUNGALOW", 389, "A rich, colonial-era curry — Chicken Dak Bungalow is a hearty blend of rustic spices and homestyle charm."),
        I("RAILWAY MUTTON CURRY", 549, "A colonial-era classic, this Mutton Railway Curry blends tender meat with rich, mildly spiced gravy for a nostalgic journey of flavor."),
        I("CHAMPARAN MUTTON", 599, "Slow-cooked to perfection, this rustic Champaran mutton bursts with bold, smoky flavors straight from Bihar's heartland."),
        I("MUTTON RARA MASALA", 599, "A rich and hearty delight, Murgh Rara Masala blends tender mutton with spiced keema in a luscious, slow-cooked gravy."),
        I("MUTTON ROGAN JOSH", 549, "A rich, aromatic Kashmiri classic—mutton Rogan Josh simmered in spiced gravy for melt-in-mouth indulgence."),
        I("MUTTON KOSHA", 549, "A rich, aromatic bengali delicacy with the flavor of bengali garam masala in a spicy gravy for melt-in-mouth indulgence."),
    ],
    "rice": [
        I("CHICKEN HYD DUM BIRYANI / KOLKATA CHICKEN DUM BIRYANI", 349, "BIRYANI WITH PAPAD & SALAD. Mughlai special lucknow style biryani with succul;ent chicken pieces with egg or without"),
        I("MUTTON HYD DUM BIRYANI / KOLKATA MUTTON DUM BIRYANI", 389, "BIRYANI WITH PAPAD & SALAD. Very famous mutton biryani cooked in dum"),
        I("STEAMED RICE", 129, "Fluffy, fragrant steamed rice — the perfect canvas for every flavorful bite."),
        I("JEERA RICE", 169, "Plain rice with a hint of jeera and beresta"),
        I("VEGETABLE & PEAS PULAO", 189, "Green peas and vegetables pulao"),
        I("KASHMIRI PULAO", 209, "Pulao with dry fruits and fresh fruits to give sweet tinge to the fluffy rice with a hint of saffron"),
        I("BASANTI PULAO", 250, "Typical bengali aromatic yellow pulao with sweet and saffron flavor"),
    ],
    "sweets": [
        I("FIRNI", 129, "Creamy, fragrant, and delicately spiced — a timeless indulgence in every spoon of Firni."),
        I("ANGURI GULABJAMUN WITH ICE CREAM", 199, "Hot gulab jamun with vanilla ice cream"),
    ],
}

ORIENTAL = {
    "soups": [
        I("TOMYUM SOUP", 209, "A bold tangy thai classic bursting with spice and citrusy zest", spicy=True),
        I("SWEET CORN SOUP", "179 / 209", "A comforting blend of sweet corn in every sooting spoonfull"),
        I("CLEAR SOUP", 209, "A hearty himalayan noodle soup rich with spices and wholesome warmth"),
        I("BURMESE KHOWSUEY", 349, "A comforting burmese coconut curry noodle soup bursting with exotic flavors."),
        I("MANCHOW SOUP", "179 / 209", "A spicy indo chinese favourite loaded with veggies or chicken/prawn and topped with crispy noodles", spicy=True),
    ],
    "bao": [
        I("KOREAN CHICKEN", 369, "Korean spiced chicken tossed in wok & stuffed in steamed Bao bun", "n"),
        I("KOREAN VEGETABLE", 329, "Korean spiced vegetables & tofu tossed in wok & stuffed in steamed bun", "v"),
        I("PRAWN SWEET & SOUR", 449, "Chinese style sweet & sour prawn cooked till perfection and stuffed in steamed bao. Veg: sweet & sour Paneer in bao bun", "b"),
        I("SMOKED CHICKEN", 429, "Spicy smoked chicken stuffed bao.", "n"),
    ],
    "starters": [
        I("CHICKEN SPRING ROLL", 349, "Crispy golden roll filled with a medley of chicken and Spiced veggies.", "n"),
        I("PRAWN SPRING ROLL", 409, "Crispy golden roll filled with a medley of prawn and Spiced veggies.", "n"),
        I("DRUMS OF HEAVEN", 369, "Crispy chicken lollipop tossed in a fiery indo chinese Sauce made to thrill", "n", True),
        I("GOLDEN FRIED PRAWN", 529, "Juicy marinated prawns coated in a crispy batter.", "n"),
        I("WASABI PRAWN", 499, "Grilled prawns coated in wasabi to give it a extra punch of spicyness.", "n", True),
        I("DRAGON CHICKEN", 369, "Strips of Chicken tossed in spicy indo chinese sauce", "n", True),
        I("SPRING CHICKEN", 349, "Crunchy fried Strips of Chicken", "n", True),
        I("TYANGRA CHILLI CHICKEN", 349, "Tyangra the famous chinese colony in koklkata style Chilli chicken", "n", True),
        I("TYANGRA CHILLI PRAWN", 349, "Prawn cooked in kolkata style chilli sauce", "n", True),
        I("VEG SPRING ROLL", 299, "Crispy golden roll filled with a medley of fresh spiced Vegetables.", "v"),
        I("CRISPY CORN SALT & PEPPER", 299, "Crispy golen corn tossed in bold salt n pepper seasoning with the perfect crunch to munch.", "v"),
        I("TYANGRA CHILLI PANEER", 329, "Kolkata style chilli paneer", "v", True),
        I("SPRING MUSHROOM", 329, "Crunchy fried Mushrooms", "v", True),
    ],
}

SAUCE_HEAD = ["CHICKEN", "FISH", "LAMB", "PRAWN", "PANEER"]
SAUCES = [
    ("1. MANCHURIAN", False, ["329", "369", "399", "499", "549"]),
    ("2. CHILLI", True, ["329", "369", "399", "499", "549"]),
    ("3. HOT GARLIC", True, ["329", "369", "399", "499", "549"]),
    ("4. SWEET N SOUR", False, ["329", "369", "399", "499", "549"]),
    ("5. KUNG PAO", False, ["329", "369", "399", "499", "549"]),
    ("6. GINGER WINE", False, ["329", "369", "399", "499", "549"]),
    ("7. CHILLI OYESTER", True, ["329", "369", "399", "499", "549"]),
]
THAI_CURRY = [
    ("RED THAI CURRY", "349", "369", "389"),
    ("GREEN THAI CURRY", "349", "369", "389"),
]
THAI_DISHES = [
    I("SPICY THAI BASIL CHICKEN", 389, "Spicy chicken in basil flavored sauce with hint of citrus", "n", True),
    I("SPICY THAI BASIL FISH", 389, "Spicy fish in basil flavored sauce with hint of citrus", "n", True),
    I("BBQ KOREAN DRUMS STICK", 449, "Juicy chicken drumsticks glazed in a sweet, smoky and spicy Korean BBQ sauce, grilled to perfection.", "n"),
]
NOODLE_HEAD = ["VEG", "CHICKEN", "PRAWN", "MIXED"]
NOODLES = [
    ("SCHEZWAN HAKKA", True, ["289", "329", "349", "379"]),
    ("CANTONESE", False, ["289", "329", "349", "379"]),
    ("PAN FRIED", False, ["289", "329", "349", "379"]),
    ("CHILLI GARIC", True, ["289", "329", "349", "379"]),
]
RICE = [
    ("SCHEZWAN", True, ["289", "329", "349", "379"]),
    ("BURNT GARIC", False, ["289", "329", "349", "379"]),
    ("CHILLI GARIC", True, ["289", "329", "349", "379"]),
]


def dots(diet):
    if diet == "v":
        return '<i class="dot v"></i>'
    if diet == "n":
        return '<i class="dot n"></i>'
    if diet == "b":
        return '<i class="dot v"></i><i class="dot n"></i>'
    return ""


def chilli():
    return '<svg class="chilli" viewBox="0 0 14 14" aria-hidden="true"><path d="M7.2 1.2c.2 1 .9 1.5 1.6 1.4-.2.7-1 1.2-1.5 1.1C6.6 2.8 7 1.8 7.2 1.2z" fill="#C4553A"/><path d="M8.6 3.4c1.6.5 2.6 2.2 2.2 4.1-.5 2.2-2.4 4-4.3 4.2-2 .2-3.8-1.2-4.2-3.1C1.8 6.2 3 4 5 3.5c.7-.2 1.3-.1 1.8.2.4-.5 1.1-.6 1.8-.3z" fill="#C4553A"/></svg>'


def item_html(it):
    mark = chilli() if it.get("spicy") else ""
    mark += dots(it.get("diet", ""))
    desc = f'<p>{html.escape(it["desc"])}</p>' if it.get("desc") else ""
    return (
        f'<article class="item"><div class="row">'
        f'<h3>{html.escape(it["name"])}{mark}</h3>'
        f'<b>{html.escape(it["price"])}</b></div>{desc}</article>'
    )


def section_html(title, items):
    body = "".join(item_html(it) for it in items)
    return f'<section class="block"><h2><span>{html.escape(title)}</span></h2>{body}</section>'


def legend_html():
    return '<p class="legend"><i class="dot v"></i> Vegetarian <i class="dot n"></i> Non-vegetarian</p>'


def price_table(title, corner, headers, rows):
    ths = "".join(f"<th>{html.escape(h)}</th>" for h in headers)
    body = []
    for name, spicy, prices in rows:
        mark = chilli() if spicy else ""
        tds = "".join(f"<td>{html.escape(p)}</td>" for p in prices)
        body.append(f"<tr><th>{html.escape(name)}{mark}</th>{tds}</tr>")
    return (
        f'<section class="block"><h2><span>{html.escape(title)}</span></h2>'
        f'<table class="grid"><thead><tr><th>{html.escape(corner)}</th>{ths}</tr></thead>'
        f'<tbody>{"".join(body)}</tbody></table></section>'
    )


ORNAMENTS = r'''
<svg class="deco euro-frame" viewBox="0 0 210 297" preserveAspectRatio="none">
  <rect x="8" y="8" width="194" height="281" fill="none" stroke="#243533" stroke-width="0.35"/>
  <rect x="10.2" y="10.2" width="189.6" height="276.6" fill="none" stroke="#1F6A66" stroke-width="0.22"/>
  <rect x="7.2" y="7.2" width="2.2" height="2.2" fill="#1F6A66"/>
  <rect x="200.6" y="7.2" width="2.2" height="2.2" fill="#1F6A66"/>
  <rect x="7.2" y="287.6" width="2.2" height="2.2" fill="#1F6A66"/>
  <rect x="200.6" y="287.6" width="2.2" height="2.2" fill="#1F6A66"/>
</svg>
<svg class="deco olive" viewBox="0 0 160 90">
  <g fill="none" stroke="#1F6A66" stroke-width="1.1" stroke-linecap="round">
    <path d="M8 70 C40 68 55 40 78 28 C100 16 130 18 152 8"/>
    <path d="M46 62 C44 50 52 46 58 50"/>
    <path d="M62 52 C58 40 68 34 74 40"/>
    <path d="M78 42 C74 30 86 24 92 32"/>
    <path d="M96 32 C94 20 106 16 110 26"/>
    <path d="M114 24 C116 14 128 14 130 24"/>
  </g>
  <g fill="#1F6A66" opacity="0.85">
    <ellipse cx="52" cy="56" rx="7" ry="3.2" transform="rotate(-30 52 56)"/>
    <ellipse cx="68" cy="45" rx="7" ry="3.2" transform="rotate(-40 68 45)"/>
    <ellipse cx="86" cy="35" rx="7" ry="3.2" transform="rotate(-28 86 35)"/>
    <ellipse cx="104" cy="26" rx="6.5" ry="3" transform="rotate(-18 104 26)"/>
    <ellipse cx="122" cy="20" rx="6" ry="2.8" transform="rotate(-8 122 20)"/>
  </g>
</svg>
<svg class="deco jali" viewBox="0 0 210 297" preserveAspectRatio="none">
  <defs>
    <pattern id="jali" width="14" height="22" patternUnits="userSpaceOnUse">
      <rect width="14" height="22" fill="#6E2E32"/>
      <path d="M7 1.6c3.2 0 5.2 2.6 5.2 6.2 0 4.2-5.2 7.2-5.2 12.4 0-5.2-5.2-8.2-5.2-12.4C1.8 4.2 3.8 1.6 7 1.6z" fill="#F4E6D0"/>
      <circle cx="7" cy="8.2" r="1.7" fill="none" stroke="#6E2E32" stroke-width="0.45"/>
      <path d="M7 6.4l.7 1.8L7 10l-.7-1.8z" fill="#6E2E32"/>
    </pattern>
  </defs>
  <rect width="16" height="297" fill="url(#jali)"/>
  <rect x="194" width="16" height="297" fill="url(#jali)"/>
  <path d="M16 36 V22 Q16 12 28 12 H182 Q194 12 194 22 V36" fill="#F4E6D0" stroke="#6E2E32" stroke-width="1.1"/>
  <path d="M16 33 V24 Q16 15 27 15 H183 Q194 15 194 24 V33" fill="none" stroke="#6E2E32" stroke-width="0.35"/>
</svg>
<svg class="deco mandala" viewBox="0 0 200 200">
  <g fill="none" stroke="#0E6E73" stroke-width="0.6">
    <circle cx="100" cy="100" r="96"/>
    <circle cx="100" cy="100" r="78"/>
    <circle cx="100" cy="100" r="58"/>
    <circle cx="100" cy="100" r="36"/>
    <circle cx="100" cy="100" r="16"/>
  </g>
  <g fill="#0E6E73">
    ''' + "".join(
        f'<ellipse cx="100" cy="42" rx="7" ry="16" transform="rotate({a} 100 100)" opacity="0.85"/>'
        for a in range(0, 360, 30)
    ) + "".join(
        f'<ellipse cx="100" cy="62" rx="5" ry="12" transform="rotate({a} 100 100)" opacity="0.55"/>'
        for a in range(15, 375, 30)
    ) + r'''
    <circle cx="100" cy="100" r="8" fill="#F4E7C8"/>
    <circle cx="100" cy="100" r="4" fill="#0E6E73"/>
  </g>
</svg>
'''

ROSETTE = """
<svg class="rosette {cls}" viewBox="0 0 120 120">
  <g fill="{petal}">
    {petals}
  </g>
  <circle cx="60" cy="60" r="16" fill="{core}"/>
  <circle cx="60" cy="60" r="7" fill="{heart}"/>
</svg>
"""


def rosette(cls, petal, core, heart):
    petals = "".join(
        f'<ellipse cx="60" cy="28" rx="10" ry="22" transform="rotate({a} 60 60)"/>'
        for a in range(0, 360, 30)
    )
    return ROSETTE.format(cls=cls, petal=petal, core=core, heart=heart, petals=petals)


LOTUS = r'''
<svg class="deco lotus" viewBox="0 0 80 70">
  <g fill="none" stroke="#B64032" stroke-width="0.8">
    <path d="M40 62 C40 40 28 28 18 22 C28 30 34 42 40 62z"/>
    <path d="M40 62 C40 40 52 28 62 22 C52 30 46 42 40 62z"/>
    <path d="M40 62 C40 36 32 24 24 14 C32 24 36 40 40 62z"/>
    <path d="M40 62 C40 36 48 24 56 14 C48 24 44 40 40 62z"/>
    <path d="M40 62 C40 30 38 16 40 8 C42 16 40 30 40 62z"/>
  </g>
</svg>
'''

LATTICE = r'''
<svg class="deco lattice" viewBox="0 0 210 297" preserveAspectRatio="none">
  <g fill="none" stroke="#F3E2C8" stroke-width="0.35" opacity="0.55">
    <path d="M0 18 H28 M8 0 V28 M0 8 H18 M18 0 V18"/>
    <path d="M210 18 H182 M202 0 V28 M210 8 H192 M192 0 V18"/>
    <path d="M0 279 H28 M8 297 V269 M0 289 H18 M18 297 V279"/>
    <path d="M210 279 H182 M202 297 V269 M210 289 H192 M192 297 V279"/>
  </g>
</svg>
'''

WAVES = r'''
<svg class="deco waves" viewBox="0 0 210 16">
  <path d="M0 8 Q5 2 10 8 T20 8 T30 8 T40 8 T50 8 T60 8 T70 8 T80 8 T90 8 T100 8 T110 8 T120 8 T130 8 T140 8 T150 8 T160 8 T170 8 T180 8 T190 8 T200 8 T210 8" fill="none" stroke="#B64032" stroke-width="0.6"/>
</svg>
'''


def euro_page(inner, extra=""):
    return f'<section class="page euro">{ORNAMENTS}{extra}<div class="sheet">{inner}<footer><span>NORTH 6</span><span>{ADDR}</span><span>{PHONE}</span></footer></div></section>'


def tandoor_page(inner):
    return f'<section class="page tandoor"><svg class="deco jali" viewBox="0 0 210 297" preserveAspectRatio="none"><use href="#jaliUse"/></svg><div class="sheet">{inner}<footer><span>MEHFIL-E-ANGAAR</span><span>{ADDR}</span><span>{PHONE}</span></footer></div></section>'


def indian_page(inner):
    flowers = rosette("r1", "#E7A0A4", "#F6E2B8", "#0E6E73") + rosette("r2", "#F2C14E", "#F7E7C4", "#C4553A") + rosette("r3", "#E38B78", "#0E6E73", "#F6E2B8")
    return f'<section class="page indian"><div class="side">{flowers}</div><div class="sheet">{inner}<footer><span>NOOR-E-ZAIQA</span><span>{ADDR}</span><span>{PHONE}</span></footer></div></section>'


def oriental_page(inner):
    return f'<section class="page oriental">{LOTUS}{WAVES}<div class="sheet">{inner}<footer><span>MANDARIN COURT</span><span>{ADDR}</span><span>{PHONE}</span></footer></div></section>'


def head(kicker, title):
    return f'<header class="top"><p class="kicker">NORTH 6</p><p class="eyebrow">{html.escape(kicker)}</p><h1>{html.escape(title)}</h1></header>'


def build_html():
    euro_s = euro_page(
        head("Olive &amp; Rosemary", "") + legend_html()
        + '<div class="cols">'
        + section_html("Starters", EURO["starters"])
        + section_html("Soups", EURO["soups"])
        + "</div>",
        extra="",
    )
    # fix double head - I'll construct pages explicitly below
    pages = []

    pages.append(f'''
    <section class="page euro cover">
      {ORNAMENTS}
      <div class="sheet cover-sheet">
        <p class="brand">NORTH 6</p>
        <p class="rule"></p>
        <h1>Olive<br>&amp; Rosemary</h1>
        <p class="tag">Where timeless traditions meet contemporary flavors.</p>
        <div class="sprig"></div>
        <p class="langs">Bon Appétit · Buon Appetito · Guten Appetit · ¡Buen Provecho!</p>
        <p class="place">{ADDR}<br>{PHONE}</p>
      </div>
    </section>''')

    pages.append(euro_page(
        '<header class="top"><p class="kicker">NORTH 6 · OLIVE &amp; ROSEMARY</p>'
        + legend_html() + "</header>"
        + '<div class="cols"><div>'
        + section_html("Starters", EURO["starters"])
        + '</div><div>'
        + section_html("Soups", EURO["soups"])
        + "</div></div>"
    ))

    pages.append(euro_page(
        '<header class="top"><p class="kicker">NORTH 6 · OLIVE &amp; ROSEMARY</p></header>'
        + '<div class="cols"><div>'
        + section_html("Sandwiches", EURO["sandwiches"])
        + section_html("Pasta", EURO["pasta"])
        + '</div><div>'
        + section_html("Main Course", EURO["mains"])
        + "</div></div>"
    ))

    pages.append(euro_page(
        '<header class="top"><p class="kicker">NORTH 6 · OLIVE &amp; ROSEMARY</p></header>'
        + '<div class="cols"><div>'
        + section_html("Platter", EURO["platters"])
        + '</div><div>'
        + section_html("Dessert", EURO["desserts"])
        + "</div></div>"
        + '<div class="air"></div>'
    ))

    pages.append(f'''
    <section class="page tandoor cover">
      <div class="arch"></div>
      <div class="sheet cover-sheet">
        <p class="brand">NORTH 6</p>
        <p class="small">MEHFIL-E-ANGAAR</p>
        <h1>Tandoor</h1>
        <p class="tag">Heat held in clay, the way the Indus valley kept it — charcoal, bread, and the long simmer of a sanjha chulha.</p>
        <p class="place">{ADDR}<br>{PHONE}</p>
      </div>
    </section>''')

    pages.append(
        '<section class="page tandoor">'
        + '<div class="sheet">'
        + '<header class="top"><p class="kicker">MEHFIL-E-ANGAAR</p><h1>Tandoor</h1><p class="sub">Food Menu</p></header>'
        + section_html("Lamb & Poultry", TANDOOR["lamb"])
        + f'<footer><span>NORTH 6</span><span>{ADDR}</span><span>{PHONE}</span></footer></div></section>'
    )

    pages.append(
        '<section class="page tandoor">'
        + '<div class="sheet">'
        + '<header class="top"><p class="kicker">MEHFIL-E-ANGAAR</p><h1>Tandoor</h1></header>'
        + section_html("Shakahari Tandoor", TANDOOR["shakahari"])
        + section_html("Fish & Sea Food", TANDOOR["fish"])
        + f'<footer><span>NORTH 6</span><span>{ADDR}</span><span>{PHONE}</span></footer></div></section>'
    )

    pages.append(
        '<section class="page tandoor">'
        + '<div class="sheet">'
        + '<header class="top"><p class="kicker">MEHFIL-E-ANGAAR</p><h1>From the oven</h1></header>'
        + section_html("Platters", TANDOOR["platters"])
        + section_html("Indian Breads", TANDOOR["breads"])
        + f'<footer><span>NORTH 6</span><span>{ADDR}</span><span>{PHONE}</span></footer></div></section>'
    )

    pages.append(f'''
    <section class="page indian cover">
      <div class="side">{rosette("r1","#E7A0A4","#F6E2B8","#0E6E73")}{rosette("r2","#F2C14E","#F7E7C4","#C4553A")}{rosette("r3","#E38B78","#0E6E73","#F6E2B8")}</div>
      <div class="sheet cover-sheet">
        <p class="brand">NORTH 6</p>
        <h1>Noor-E-Zaiqa</h1>
        <p class="tag">The soul of India, served on a plate.</p>
        <p class="line">Rooted in tradition. Inspired by the present.</p>
        <p class="place">{ADDR}<br>{PHONE}</p>
      </div>
    </section>''')

    pages.append(
        '<section class="page indian"><div class="side">'
        + rosette("r1", "#E7A0A4", "#F6E2B8", "#0E6E73")
        + rosette("r2", "#F2C14E", "#F7E7C4", "#C4553A")
        + '</div><div class="sheet">'
        + '<header class="top"><p class="kicker">NOOR-E-ZAIQA</p><h1>Indian</h1><p class="sub">Food Menu</p></header>'
        + section_html("Starters / Salads", INDIAN["starters"])
        + section_html("Daal, the Soul of Indian Meal", INDIAN["dal"])
        + f'<footer><span>NORTH 6</span><span>{ADDR}</span><span>{PHONE}</span></footer></div></section>'
    )

    pages.append(
        '<section class="page indian"><div class="side">'
        + rosette("r1", "#E7A0A4", "#F6E2B8", "#0E6E73")
        + rosette("r3", "#E38B78", "#0E6E73", "#F6E2B8")
        + '</div><div class="sheet">'
        + '<header class="top"><p class="kicker">NOOR-E-ZAIQA</p><h1>Indian</h1></header>'
        + section_html("Main Course", INDIAN["veg"])
        + f'<footer><span>NORTH 6</span><span>{ADDR}</span><span>{PHONE}</span></footer></div></section>'
    )

    pages.append(
        '<section class="page indian"><div class="side">'
        + rosette("r2", "#F2C14E", "#F7E7C4", "#C4553A")
        + rosette("r3", "#E38B78", "#0E6E73", "#F6E2B8")
        + '</div><div class="sheet">'
        + '<header class="top"><p class="kicker">NOOR-E-ZAIQA</p><h1>Indian</h1></header>'
        + section_html("Main Course", INDIAN["nonveg"])
        + f'<footer><span>NORTH 6</span><span>{ADDR}</span><span>{PHONE}</span></footer></div></section>'
    )

    pages.append(
        '<section class="page indian"><div class="side">'
        + rosette("r1", "#E7A0A4", "#F6E2B8", "#0E6E73")
        + rosette("r2", "#F2C14E", "#F7E7C4", "#C4553A")
        + '</div><div class="sheet">'
        + '<header class="top"><p class="kicker">NOOR-E-ZAIQA</p><h1>To go with</h1></header>'
        + section_html("Rice, to go with....", INDIAN["rice"])
        + section_html("Sweets", INDIAN["sweets"])
        + '<p class="thanks">Thank You!</p>'
        + f'<footer><span>NORTH 6</span><span>{ADDR}</span><span>{PHONE}</span></footer></div></section>'
    )

    pages.append(f'''
    <section class="page oriental cover">
      {LATTICE}
      <div class="seal">
        <p class="brand">NORTH 6</p>
        <h1>Mandarin Court</h1>
        <p class="han">万事如意</p>
        <p class="quote">Everyone eats and drinks; yet only few appreciate the taste of food.<br>— Confucius</p>
        <p class="place">{ADDR}<br>{PHONE}</p>
      </div>
    </section>''')

    pages.append(oriental_page(
        '<header class="top"><p class="kicker">MANDARIN COURT</p><h1>Oriental</h1>'
        + legend_html() + "</header>"
        + section_html("Soups", ORIENTAL["soups"])
        + section_html("Bao", ORIENTAL["bao"])
    ))

    pages.append(oriental_page(
        '<header class="top"><p class="kicker">MANDARIN COURT</p><h1>Oriental</h1></header>'
        + '<div class="cols"><div>'
        + section_html("Starters", ORIENTAL["starters"][:7])
        + '</div><div>'
        + '<section class="block continued">'
        + "".join(item_html(it) for it in ORIENTAL["starters"][7:])
        + "</section>"
        + "</div></div>"
    ))

    thai = (
        '<section class="block"><h2><span>Thai / Korean</span></h2>'
        '<div class="thai">'
        '<table class="grid compact"><thead><tr><th></th><th>VEG</th><th>CHICKEN</th><th>PRAWN</th></tr></thead><tbody>'
        + "".join(
            f'<tr><th>{html.escape(n)}</th><td>{a}</td><td>{b}</td><td>{c}</td></tr>'
            for n, a, b, c in THAI_CURRY
        )
        + '</tbody></table><p class="served">Served with rice</p>'
        + '<div class="thai-side">'
        + "".join(item_html(it) for it in THAI_DISHES)
        + "</div></div></section>"
    )

    pages.append(oriental_page(
        '<header class="top"><p class="kicker">MANDARIN COURT</p><h1>Oriental</h1></header>'
        + price_table("Main Course", "CHOICE OF SAUCE", SAUCE_HEAD, SAUCES)
        + thai
    ))

    pages.append(oriental_page(
        '<header class="top"><p class="kicker">MANDARIN COURT</p><h1>Oriental</h1></header>'
        + price_table("Noodles", "", NOODLE_HEAD, NOODLES)
        + price_table("Fried Rice", "", NOODLE_HEAD, RICE)
        + '<p class="note">Noodles and fried rice: veg, chicken, prawn, mixed — in that order.</p>'
    ))

    # Shared jali pattern lives once
    jali_def = '''
    <svg width="0" height="0" style="position:absolute">
      <defs>
        <pattern id="jalip" width="14" height="22" patternUnits="userSpaceOnUse">
          <rect width="14" height="22" fill="#6E2E32"/>
          <path d="M7 1.6c3.2 0 5.2 2.6 5.2 6.2 0 4.2-5.2 7.2-5.2 12.4 0-5.2-5.2-8.2-5.2-12.4C1.8 4.2 3.8 1.6 7 1.6z" fill="#F4E6D0"/>
          <circle cx="7" cy="8.2" r="1.7" fill="none" stroke="#6E2E32" stroke-width="0.45"/>
          <path d="M7 6.4l.7 1.8L7 10l-.7-1.8z" fill="#6E2E32"/>
        </pattern>
      </defs>
    </svg>'''

    css = CSS
    doc = f'''<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8"/>
<title>North 6 — Menu</title>
<style>{css}</style>
</head>
<body>
{jali_def}
{"".join(pages)}
</body>
</html>'''
    (ROOT / "index.html").write_text(doc, encoding="utf-8")
    print("html", len(pages), "pages")


CSS = r'''
@font-face { font-family: "Cormorant Garamond"; src: url("fonts/CormorantGaramond-Regular.ttf") format("truetype"); font-weight: 400 700; font-style: normal; font-display: swap; }
@font-face { font-family: "Cormorant Garamond"; src: url("fonts/CormorantGaramond-Italic.ttf") format("truetype"); font-weight: 400 700; font-style: italic; font-display: swap; }
@font-face { font-family: "Outfit"; src: url("fonts/Outfit.ttf") format("truetype"); font-weight: 300 700; font-style: normal; font-display: swap; }
@page { size: A4; margin: 0; }
* { box-sizing: border-box; }
html, body { margin: 0; padding: 0; background: #d9d3c8; }
body { -webkit-print-color-adjust: exact; print-color-adjust: exact; }
.page { width: 210mm; height: 297mm; position: relative; overflow: hidden; page-break-after: always; break-after: page; background: #f6f1e7; }
.deco { position: absolute; pointer-events: none; }
.euro-frame { left: 0; top: 0; width: 210mm; height: 297mm; z-index: 6; }
.jali, .mandala { display: none; }
.sheet { position: relative; z-index: 2; height: 100%; padding: 14mm 16mm 12mm; display: flex; flex-direction: column; }
footer { margin-top: auto; display: flex; justify-content: space-between; gap: 4mm; border-top: 0.3mm solid currentColor; padding-top: 2.2mm; font-family: Outfit, sans-serif; font-size: 6.4pt; letter-spacing: 0.04em; font-weight: 400; opacity: 0.78; }
footer span:nth-child(2) { text-align: center; flex: 1; }
h1, h2, h3, p { margin: 0; }
.kicker { font-family: Outfit, sans-serif; font-size: 7.5pt; letter-spacing: 0.28em; font-weight: 500; }
.top { margin-bottom: 3.5mm; }
.top h1 { font-family: "Cormorant Garamond", Georgia, serif; font-weight: 500; font-size: 28pt; line-height: 0.9; letter-spacing: -0.02em; }
.sub { font-family: Outfit, sans-serif; font-size: 8pt; letter-spacing: 0.22em; text-transform: uppercase; margin-top: 1mm; }
.legend { font-family: Outfit, sans-serif; font-size: 7pt; letter-spacing: 0.04em; margin-top: 1.5mm; display: flex; align-items: center; gap: 1.4mm; }
.block { margin-bottom: 3.2mm; }
.continued { margin-top: 7.2mm; }
.block h2 { font-family: Outfit, sans-serif; font-size: 8pt; font-weight: 600; letter-spacing: 0.2em; text-transform: uppercase; margin: 0 0 1.6mm; display: flex; align-items: center; gap: 2.5mm; }
.block h2::before, .block h2::after { content: ""; height: 0.25mm; background: currentColor; opacity: 0.45; }
.block h2::before { width: 4mm; }
.block h2::after { flex: 1; }
.item { break-inside: avoid; margin: 0 0 2.15mm; }
.row { display: flex; align-items: baseline; gap: 1.6mm; }
.row h3 { font-family: Outfit, sans-serif; font-weight: 600; font-size: 8.3pt; letter-spacing: 0.04em; line-height: 1.2; }
.row::after { content: ""; flex: 1; border-bottom: 0.25mm dotted currentColor; opacity: 0.35; transform: translateY(-0.6mm); }
.row b { font-family: "Cormorant Garamond", Georgia, serif; font-weight: 600; font-size: 12pt; letter-spacing: 0.02em; }
.item p { font-family: "Cormorant Garamond", Georgia, serif; font-weight: 500; font-size: 9pt; line-height: 1.2; opacity: 0.82; margin: 0.2mm 0 0; max-width: 92%; }
.dot { width: 1.7mm; height: 1.7mm; border-radius: 50%; display: inline-block; margin-left: 1mm; vertical-align: middle; }
.dot.v { background: #2f7d46; }
.dot.n { background: #b4332a; }
.chilli { width: 3mm; height: 3mm; margin-left: 0.8mm; vertical-align: -0.4mm; }
.cols { display: grid; grid-template-columns: 1fr 1fr; gap: 0 8mm; }
table.grid { width: 100%; border-collapse: collapse; font-family: Outfit, sans-serif; }
table.grid th, table.grid td { text-align: right; font-weight: 500; font-size: 8pt; padding: 1.15mm 1.2mm; border-bottom: 0.2mm solid rgba(80,40,30,0.18); }
table.grid th:first-child, table.grid thead th { text-align: left; letter-spacing: 0.06em; font-size: 7.2pt; font-weight: 600; }
table.grid thead th { border-bottom: 0.35mm solid currentColor; }
.thai { display: grid; grid-template-columns: 1.1fr 0.9fr; gap: 6mm; align-items: start; }
.served { font-family: Outfit, sans-serif; font-size: 7pt; letter-spacing: 0.16em; text-transform: uppercase; margin-top: 1.5mm; }
.note { font-family: "Cormorant Garamond", serif; font-style: italic; font-size: 10pt; margin-top: 3mm; }
.thanks { font-family: "Cormorant Garamond", serif; font-style: italic; font-size: 22pt; text-align: right; margin-top: 4mm; color: #0E6E73; }

.euro { background: #f7f3ea; color: #24332f; }
.euro .row b, .euro .kicker, .euro .block h2 { color: #1c5e5b; }
.euro footer { color: #1c5e5b; }
.euro .olive { position: absolute; width: 70mm; right: 8mm; bottom: 16mm; opacity: 0.55; z-index: 1; }
.euro.cover .sheet { padding: 28mm 22mm; }
.euro.cover .brand { font-family: Outfit, sans-serif; letter-spacing: 0.42em; font-size: 9pt; color: #1c5e5b; }
.euro.cover .rule { width: 18mm; height: 0.4mm; background: #1c5e5b; margin: 8mm 0; }
.euro.cover h1 { font-family: "Cormorant Garamond", serif; font-weight: 500; font-size: 64pt; line-height: 0.86; color: #24332f; }
.euro.cover .tag { font-family: "Cormorant Garamond", serif; font-style: italic; font-size: 16pt; max-width: 120mm; margin-top: 8mm; }
.euro.cover .langs { margin-top: auto; font-family: Outfit, sans-serif; font-size: 8pt; letter-spacing: 0.08em; color: #1c5e5b; }
.euro.cover .place { margin-top: 4mm; font-family: Outfit, sans-serif; font-size: 8pt; line-height: 1.45; }

.tandoor { background: #f3e6cf; color: #3c241c; }
.tandoor .sheet { padding: 18mm 20mm 12mm; }
.tandoor::before, .tandoor::after {
  content: ""; position: absolute; top: 0; bottom: 0; width: 14mm; z-index: 3;
  background-color: #6e2e32;
  background-image: radial-gradient(circle at 50% 8mm, #f3e6cf 1.5mm, transparent 1.6mm),
    radial-gradient(ellipse at 50% 16mm, #f3e6cf 3.2mm 5mm, transparent 3.4mm);
  background-size: 14mm 22mm;
}
.tandoor::before { left: 0; }
.tandoor::after { right: 0; }
.tandoor .arch, .tandoor .sheet::before {
  content: ""; position: absolute; left: 14mm; right: 14mm; top: 0; height: 18mm; z-index: 1;
  background:
    radial-gradient(120% 100% at 50% 130%, transparent 62%, #6e2e32 63%, #6e2e32 68%, transparent 69%);
}
.tandoor .top h1 { font-style: italic; font-size: 36pt; color: #6e2e32; }
.tandoor .kicker { color: #6e2e32; }
.tandoor .block h2 span { background: #6e2e32; color: #f6efe4; padding: 0.7mm 2.4mm 0.9mm; letter-spacing: 0.14em; }
.tandoor .block h2::before, .tandoor .block h2::after { display: none; }
.tandoor .row b { color: #6e2e32; }
.tandoor footer { color: #6e2e32; border-color: #6e2e32; }
.tandoor.cover .sheet { padding: 42mm 24mm 20mm; text-align: center; align-items: center; }
.tandoor.cover .brand { font-family: Outfit, sans-serif; letter-spacing: 0.4em; font-size: 9pt; color: #6e2e32; }
.tandoor.cover .small { font-family: Outfit, sans-serif; letter-spacing: 0.32em; font-size: 9pt; margin-top: 14mm; }
.tandoor.cover h1 { font-family: "Cormorant Garamond", serif; font-style: italic; font-weight: 500; font-size: 78pt; color: #6e2e32; line-height: 0.85; }
.tandoor.cover .tag { font-family: "Cormorant Garamond", serif; font-size: 13pt; max-width: 125mm; margin-top: 8mm; line-height: 1.35; }
.tandoor.cover .place { margin-top: auto; font-family: Outfit, sans-serif; font-size: 8pt; line-height: 1.45; }

.indian { background: #fbf6ee; color: #24312e; }
.indian .side { position: absolute; left: 0; top: 0; bottom: 0; width: 28mm; z-index: 1; overflow: hidden; }
.indian .side::before {
  content: ""; position: absolute; inset: -20mm -30mm -20mm -40mm;
  background:
    radial-gradient(circle at 40% 18%, transparent 18mm, #0e6e73 18.3mm 18.5mm, transparent 18.8mm),
    radial-gradient(circle at 40% 18%, transparent 28mm, rgba(14,110,115,0.45) 28.2mm 28.5mm, transparent 28.8mm),
    radial-gradient(circle at 40% 50%, transparent 22mm, rgba(14,110,115,0.35) 22.2mm, transparent 22.6mm),
    radial-gradient(circle at 40% 82%, transparent 16mm, rgba(14,110,115,0.4) 16.2mm, transparent 16.6mm);
}
.indian .rosette { position: absolute; width: 34mm; height: 34mm; left: -8mm; }
.indian .r1 { top: -6mm; }
.indian .r2 { top: 118mm; left: -12mm; width: 40mm; height: 40mm; }
.indian .r3 { bottom: -8mm; }
.indian .sheet { margin-left: 18mm; padding: 14mm 14mm 12mm 8mm; }
.indian .top h1 { color: #0e6e73; font-style: italic; }
.indian .kicker, .indian .block h2, .indian .row b, .indian footer { color: #0e6e73; }
.indian footer { border-color: #0e6e73; }
.indian.cover .sheet { margin-left: 24mm; padding: 36mm 16mm 18mm 10mm; }
.indian.cover .brand { font-family: Outfit, sans-serif; letter-spacing: 0.38em; font-size: 9pt; color: #0e6e73; }
.indian.cover h1 { font-family: "Cormorant Garamond", serif; font-style: italic; font-weight: 500; font-size: 58pt; line-height: 0.9; color: #0e6e73; margin-top: 10mm; }
.indian.cover .tag { font-family: Outfit, sans-serif; font-size: 11pt; letter-spacing: 0.14em; text-transform: uppercase; margin-top: 8mm; max-width: 120mm; }
.indian.cover .line { font-family: "Cormorant Garamond", serif; font-style: italic; font-size: 16pt; margin-top: 6mm; }
.indian.cover .place { margin-top: auto; font-family: Outfit, sans-serif; font-size: 8pt; line-height: 1.45; }

.oriental { background: #f6f1e6; color: #3a2a24; }
.oriental .lotus { position: absolute; width: 28mm; left: 12mm; top: 10mm; z-index: 1; }
.oriental .waves { position: absolute; left: 14mm; right: 14mm; top: 12mm; width: 182mm; z-index: 1; }
.oriental .sheet { padding: 18mm 14mm 12mm; }
.oriental .top h1 { font-style: italic; color: #9d342c; }
.oriental .kicker, .oriental .block h2, .oriental .row b, .oriental footer { color: #9d342c; }
.oriental footer { border-color: #9d342c; }
.oriental .top { padding-left: 24mm; }
.oriental.cover { background: #9d342c; color: #f6efe4; }
.oriental.cover .seal {
  position: absolute; inset: 16mm; border: 0.3mm solid rgba(246,239,228,0.7);
  display: flex; flex-direction: column; align-items: center; justify-content: center; text-align: center;
  padding: 16mm;
}
.oriental.cover .seal::before { content: ""; position: absolute; inset: 2.5mm; border: 0.2mm solid rgba(246,239,228,0.45); }
.oriental.cover .brand { font-family: Outfit, sans-serif; letter-spacing: 0.42em; font-size: 9pt; position: relative; }
.oriental.cover h1 { font-family: "Cormorant Garamond", serif; font-weight: 500; font-size: 48pt; line-height: 0.95; margin-top: 6mm; position: relative; }
.oriental.cover .han { font-family: "Microsoft YaHei", "SimSun", serif; font-size: 28pt; letter-spacing: 0.28em; margin-top: 6mm; position: relative; }
.oriental.cover .quote { font-family: "Cormorant Garamond", serif; font-style: italic; font-size: 13pt; max-width: 120mm; margin-top: 8mm; line-height: 1.35; position: relative; }
.oriental.cover .place { margin-top: 12mm; font-family: Outfit, sans-serif; font-size: 8pt; line-height: 1.45; position: relative; letter-spacing: 0.03em; }
'''


# ---------- PowerPoint (Canva-editable text) ----------

THEMES = {
    "euro": {"bg": "F7F3EA", "ink": "24332F", "accent": "1C5E5B", "paper": "F7F3EA"},
    "tandoor": {"bg": "F3E6CF", "ink": "3C241C", "accent": "6E2E32", "paper": "F3E6CF"},
    "indian": {"bg": "FBF6EE", "ink": "24312E", "accent": "0E6E73", "paper": "FBF6EE"},
    "oriental": {"bg": "F6F1E6", "ink": "3A2A24", "accent": "9D342C", "paper": "F6F1E6"},
}


def rgb(hexs):
    return RGBColor.from_string(hexs)


def _set_run(run, text, font, size, color, bold=False, italic=False):
    run.text = text
    run.font.name = font
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = rgb(color)
    # Ask Canva/PowerPoint for the exact family on latin script
    rPr = run._r.get_or_add_rPr()
    for tag in ("latin", "cs", "ea"):
        el = rPr.find(qn(f"a:{tag}"))
        if el is None:
            el = rPr.makeelement(qn(f"a:{tag}"))
            rPr.append(el)
        el.set("typeface", font)


def add_tb(slide, l, t, w, h, lines, align="left", anchor="top"):
    """lines: list of (text, font, size, color, bold, italic)"""
    box = slide.shapes.add_textbox(Mm(l), Mm(t), Mm(w), Mm(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    tf.margin_left = Mm(0.4)
    tf.margin_right = Mm(0.4)
    tf.margin_top = Mm(0.2)
    tf.margin_bottom = Mm(0)
    anchor_map = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE}
    tf.paragraphs[0].alignment = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}[align]
    # anchor
    body = tf._txBody
    bodyPr = body.find(qn("a:bodyPr"))
    bodyPr.set("anchor", "ctr" if anchor == "middle" else "t")
    first = True
    for text, font, size, color, bold, italic in lines:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.alignment = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}[align]
        p.space_before = Pt(0)
        p.space_after = Pt(0)
        run = p.add_run()
        _set_run(run, text, font, size, color, bold, italic)
    return box


def add_rect(slide, l, t, w, h, fill):
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Mm(l), Mm(t), Mm(w), Mm(h))
    sh.fill.solid()
    sh.fill.fore_color.rgb = rgb(fill)
    sh.line.fill.background()
    # no shadow
    spPr = sh._element.spPr
    effect = spPr.find(qn("a:effectLst"))
    if effect is not None:
        spPr.remove(effect)
    return sh


def add_line(slide, l, t, w, color):
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Mm(l), Mm(t), Mm(w), Mm(0.3))
    sh.fill.solid()
    sh.fill.fore_color.rgb = rgb(color)
    sh.line.fill.background()
    return sh


def bg(slide, color):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = rgb(color)


def diet_label(diet):
    return {"v": "  · Veg", "n": "  · Non-veg", "b": "  · Veg / Non-veg"}.get(diet, "")


def spicy_label(spicy):
    return "  · Spicy" if spicy else ""


def paint_items(slide, items, theme, x, y, w, bottom=278):
    ink = theme["ink"]
    accent = theme["accent"]
    for it in items:
        desc = it.get("desc") or ""
        marks = diet_label(it.get("diet", "")) + spicy_label(it.get("spicy"))
        # width in mm ~ chars. 1mm ~ 2.4 chars at 9pt
        chars = max(28, int(w * 2.15))
        lines = 1 if not desc else max(1, (len(desc) + chars - 1) // chars)
        h = 6.2 + lines * 4.0
        if y + h > bottom:
            break
        add_tb(slide, x, y, w - 22, h, [
            (it["name"] + marks, "Outfit", 9, ink, True, False),
            (desc, "Cormorant Garamond", 11, ink, False, True),
        ])
        add_tb(slide, x + w - 22, y, 22, 7, [
            (it["price"], "Cormorant Garamond", 14, accent, True, False),
        ], align="right")
        y += h + 1.2
    return y


def paint_section(slide, title, theme, x, y, w):
    add_tb(slide, x, y, w, 6, [(title.upper(), "Outfit", 10, theme["accent"], True, False)])
    add_line(slide, x, y + 5.4, w, theme["accent"])
    return y + 7


def menu_slide(prs, theme_name, kicker, sections, columns=1):
    theme = THEMES[theme_name]
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg(slide, theme["bg"])
    if theme_name == "tandoor":
        add_rect(slide, 0, 0, 12, 297, theme["accent"])
        add_rect(slide, 198, 0, 12, 297, theme["accent"])
    elif theme_name == "indian":
        add_rect(slide, 0, 0, 8, 297, theme["accent"])
    elif theme_name == "oriental":
        add_rect(slide, 0, 0, 210, 4, theme["accent"])
    else:
        add_rect(slide, 8, 8, 194, 0.4, theme["accent"])
        add_rect(slide, 8, 288, 194, 0.4, theme["accent"])
    add_tb(slide, 16, 10, 178, 6, [(kicker, "Outfit", 9, theme["accent"], True, False)])
    y = 18
    if columns == 2 and len(sections) >= 2:
        # split sections across two columns by given order: first half / second
        mid = (len(sections) + 1) // 2
        left, right = sections[:mid], sections[mid:]
        # if only two named groups, put them in columns as authored when a flag... 
        col_w = 86
        for col_x, group in ((16, left), (112, right)):
            yy = y
            for title, items in group:
                yy = paint_section(slide, title, theme, col_x, yy, col_w)
                yy = paint_items(slide, items, theme, col_x, yy, col_w)
        footer_y = 282
    else:
        for title, items in sections:
            y = paint_section(slide, title, theme, 16 if theme_name != "tandoor" else 18, y, 176 if theme_name != "tandoor" else 170)
            y = paint_items(slide, items, theme, 16 if theme_name != "tandoor" else 18, y, 176 if theme_name != "tandoor" else 170)
        footer_y = 282
    add_tb(slide, 14, footer_y, 182, 8, [
        (f"NORTH 6   ·   {ADDR}   ·   {PHONE}", "Outfit", 8, theme["accent"], False, False),
    ], align="center")
    return slide


def cover_slide(prs, theme_name, lines):
    theme = THEMES[theme_name]
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    if theme_name == "oriental":
        bg(slide, theme["accent"])
        ink = "F6EFE4"
        accent = "F6EFE4"
        add_rect(slide, 12, 12, 186, 273, theme["accent"])
        # inner frame via line-like rects
        add_rect(slide, 16, 16, 178, 0.4, "F6EFE4")
        add_rect(slide, 16, 280, 178, 0.4, "F6EFE4")
        add_rect(slide, 16, 16, 0.4, 264, "F6EFE4")
        add_rect(slide, 193.6, 16, 0.4, 264, "F6EFE4")
    else:
        bg(slide, theme["bg"])
        ink = theme["ink"]
        accent = theme["accent"]
        if theme_name == "tandoor":
            add_rect(slide, 0, 0, 12, 297, accent)
            add_rect(slide, 198, 0, 12, 297, accent)
        elif theme_name == "indian":
            add_rect(slide, 0, 0, 10, 297, accent)
        else:
            add_rect(slide, 12, 12, 186, 0.5, accent)
            add_rect(slide, 12, 284, 186, 0.5, accent)
    y = 48 if theme_name != "euro" else 40
    x = 22 if theme_name == "indian" else 18
    for text, font, size, bold, italic in lines:
        color = accent if font == "Outfit" else ink
        if theme_name == "oriental":
            color = "F6EFE4"
        h = size * 0.55
        add_tb(slide, x, y, 170, h, [(text, font, size, color, bold, italic)],
               align="center" if theme_name in ("tandoor", "oriental") else "left")
        y += h + 2
    add_tb(slide, 18, 268, 174, 12, [
        (ADDR, "Outfit", 10, "F6EFE4" if theme_name == "oriental" else accent, False, False),
        (PHONE, "Outfit", 10, "F6EFE4" if theme_name == "oriental" else accent, False, False),
    ], align="center" if theme_name in ("tandoor", "oriental") else "left")


def table_slide(prs, kicker, blocks):
    """blocks: list of (title, corner, headers, rows)"""
    theme = THEMES["oriental"]
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg(slide, theme["bg"])
    add_rect(slide, 0, 0, 210, 4, theme["accent"])
    add_tb(slide, 14, 8, 180, 6, [(kicker, "Outfit", 9, theme["accent"], True, False)])
    y = 16
    for title, corner, headers, rows in blocks:
        y = paint_section(slide, title, theme, 14, y, 182)
        head = "    ".join([corner] + headers)
        add_tb(slide, 14, y, 182, 6, [(head, "Outfit", 9, theme["ink"], True, False)])
        y += 6
        for name, spicy, prices in rows:
            label = name + ("  · Spicy" if spicy else "")
            line = label + "    " + "    ".join(prices)
            add_tb(slide, 14, y, 182, 5.5, [(line, "Outfit", 10, theme["ink"], False, False)])
            y += 5.6
        y += 3
    add_tb(slide, 14, 282, 182, 8, [
        (f"NORTH 6   ·   {ADDR}   ·   {PHONE}", "Outfit", 8, theme["accent"], False, False),
    ], align="center")


def build_pptx():
    prs = Presentation()
    prs.slide_width = Mm(210)
    prs.slide_height = Mm(297)
    prs.core_properties.title = "North 6 Menu — editable in Canva"
    prs.core_properties.subject = "Olive & Rosemary, Mehfil-E-Angaar, Noor-E-Zaiqa, Mandarin Court"

    cover_slide(prs, "euro", [
        ("NORTH 6", "Outfit", 14, True, False),
        ("Olive & Rosemary", "Cormorant Garamond", 54, False, False),
        ("Where timeless traditions meet contemporary flavors.", "Cormorant Garamond", 16, False, True),
        ("Bon Appétit  ·  Buon Appetito  ·  Guten Appetit  ·  ¡Buen Provecho!", "Outfit", 11, False, False),
    ])
    menu_slide(prs, "euro", "OLIVE & ROSEMARY", [
        ("Starters", EURO["starters"]),
        ("Soups", EURO["soups"]),
    ], columns=2)
    menu_slide(prs, "euro", "OLIVE & ROSEMARY", [
        ("Sandwiches", EURO["sandwiches"]),
        ("Pasta", EURO["pasta"]),
        ("Main Course", EURO["mains"]),
    ], columns=2)
    menu_slide(prs, "euro", "OLIVE & ROSEMARY", [
        ("Platter", EURO["platters"]),
        ("Dessert", EURO["desserts"]),
    ], columns=2)

    cover_slide(prs, "tandoor", [
        ("NORTH 6", "Outfit", 14, True, False),
        ("MEHFIL-E-ANGAAR", "Outfit", 14, True, False),
        ("Tandoor", "Cormorant Garamond", 60, False, True),
        ("Heat held in clay, from the Indus valley to the sanjha chulha.", "Cormorant Garamond", 16, False, True),
    ])
    menu_slide(prs, "tandoor", "MEHFIL-E-ANGAAR  ·  TANDOOR", [
        ("Lamb & Poultry", TANDOOR["lamb"]),
    ])
    menu_slide(prs, "tandoor", "MEHFIL-E-ANGAAR  ·  TANDOOR", [
        ("Shakahari Tandoor", TANDOOR["shakahari"]),
        ("Fish & Sea Food", TANDOOR["fish"]),
    ])
    menu_slide(prs, "tandoor", "MEHFIL-E-ANGAAR  ·  TANDOOR", [
        ("Platters", TANDOOR["platters"]),
        ("Indian Breads", TANDOOR["breads"]),
    ])

    cover_slide(prs, "indian", [
        ("NORTH 6", "Outfit", 14, True, False),
        ("Noor-E-Zaiqa", "Cormorant Garamond", 48, False, True),
        ("The soul of India, served on a plate.", "Outfit", 14, False, False),
        ("Rooted in tradition. Inspired by the present.", "Cormorant Garamond", 18, False, True),
    ])
    menu_slide(prs, "indian", "NOOR-E-ZAIQA  ·  INDIAN", [
        ("Starters / Salads", INDIAN["starters"]),
        ("Daal, the Soul of Indian Meal", INDIAN["dal"]),
    ])
    menu_slide(prs, "indian", "NOOR-E-ZAIQA  ·  INDIAN", [
        ("Main Course", INDIAN["veg"]),
    ])
    menu_slide(prs, "indian", "NOOR-E-ZAIQA  ·  INDIAN", [
        ("Main Course", INDIAN["nonveg"]),
    ])
    menu_slide(prs, "indian", "NOOR-E-ZAIQA  ·  INDIAN", [
        ("Rice, to go with....", INDIAN["rice"]),
        ("Sweets", INDIAN["sweets"]),
    ])

    cover_slide(prs, "oriental", [
        ("NORTH 6", "Outfit", 14, True, False),
        ("Mandarin Court", "Cormorant Garamond", 44, False, False),
        ("万事如意", "Microsoft YaHei", 32, False, False),
        ("Everyone eats and drinks; yet only few appreciate the taste of food.", "Cormorant Garamond", 16, False, True),
        ("— Confucius", "Cormorant Garamond", 14, False, True),
    ])
    menu_slide(prs, "oriental", "MANDARIN COURT  ·  ORIENTAL", [
        ("Soups", ORIENTAL["soups"]),
        ("Bao", ORIENTAL["bao"]),
    ])
    menu_slide(prs, "oriental", "MANDARIN COURT  ·  ORIENTAL", [
        ("Starters", ORIENTAL["starters"][:7]),
        ("Starters", ORIENTAL["starters"][7:]),
    ], columns=2)
    table_slide(prs, "MANDARIN COURT  ·  MAIN COURSE", [
        ("Main Course — choice of sauce", "SAUCE", SAUCE_HEAD, SAUCES),
    ])
    # thai + noodles need room; separate slides so nothing clips
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    theme = THEMES["oriental"]
    bg(slide, theme["bg"])
    add_rect(slide, 0, 0, 210, 4, theme["accent"])
    add_tb(slide, 14, 10, 180, 6, [("MANDARIN COURT  ·  THAI / KOREAN", "Outfit", 9, theme["accent"], True, False)])
    y = paint_section(slide, "Thai curry — served with rice", theme, 14, 20, 182)
    add_tb(slide, 14, y, 182, 6, [("VEG     CHICKEN     PRAWN", "Outfit", 10, theme["ink"], True, False)])
    y += 6
    for n, a, b, c in THAI_CURRY:
        add_tb(slide, 14, y, 182, 6, [(f"{n}     {a}     {b}     {c}", "Outfit", 12, theme["ink"], False, False)])
        y += 7
    y += 4
    y = paint_section(slide, "Thai / Korean", theme, 14, y, 182)
    paint_items(slide, THAI_DISHES, theme, 14, y, 182)

    table_slide(prs, "MANDARIN COURT  ·  NOODLES & FRIED RICE", [
        ("Noodles — veg, chicken, prawn, mixed", "NOODLES", NOODLE_HEAD, NOODLES),
        ("Fried Rice — veg, chicken, prawn, mixed", "FRIED RICE", NOODLE_HEAD, RICE),
    ])

    out = ROOT / "North-6-Menu-Canva.pptx"
    prs.save(out)
    print("pptx", out, "slides", len(prs.slides))


if __name__ == "__main__":
    build_html()
    build_pptx()
    (ROOT / "EDIT-IN-CANVA.txt").write_text(
        """NORTH 6 MENU\n\nPrint file\n  North-6-Menu-Print.pdf\n  A4, full colour. This is the file for the printer. Text is vector, so it stays sharp.\n\nEdit in Canva\n  1. Open canva.com\n  2. Create a design → Import → Upload\n  3. Upload North-6-Menu-Canva.pptx (not the PDF)\n  4. Each page becomes a slide. Dish names, descriptions and prices are text boxes — click and edit.\n  5. In Canva, set headings to Cormorant Garamond and small text to Outfit if the import substitutes a font.\n  6. Veg / non-veg is written beside the dish (“· Veg”, “· Non-veg”) so you can change it without redrawing a dot.\n  7. Spelling follows the current card, including the kitchen’s own spellings. Change any of them directly in the text box.\n\nWhat was kept exact\n  Every dish name and every price from MENU CARD copy_merged.pdf.\n  Story pages (the long history essays) are not reprinted. The lines on the covers are taken from the card.\n""",
        encoding="utf-8",
    )
