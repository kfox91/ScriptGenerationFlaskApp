
from flask import Flask, redirect, url_for, render_template, request, session, flash
from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image
from datetime import datetime
import smtplib
from email.message import EmailMessage

app = Flask(__name__)

app.secret_key = "vrcs0715"

VET_DICT = [] # Hidden for privacy

FEEDLOTS = [
"AGRI BEEF - BOISE VALLEY FEEDERS   2201 RIDGEVIEW RD      PARMA   ID  83660",
"AGRI BEEF - COULEE CATTLE FEEDERS   21668 RAOD 6 SE      WARDEN   WA  98857",
"AGRI BEEF - DH   PO BOX???   8320 BLANTON RD   ETOPIA   WA  99330",
"AGRI BEEF - EL ORO   18857 RD 2.7. SE      MOSES LAKE   WA  98837",
"AGRI BEEF - PAR4   11655 HWY 17 S   ???   WARDEN   WA   98857",
"AGRI BEEF - SNAKE RIVER   2394 FEEDLOT RD      AMERICAN FALLS   ID  83211",
"AGRI BEEF CORPORATE   PO BOX 6640   1555 SHORELINE DRIVE FLOOR 3   BOISE   ID  83702",
"BEEFLAND FEEDYARD   12500 S BEEF ROAD      GARDEN CITY   KS  67846",
"BROOKOVER FEEDYARD   3013 N TAYLOR AVE      GARDEN CITY   KS  67846",
"BROOKOVER RANCH FEEDYARD   5250 BROOKOVER RANCH RD      GARDEN CITY   KS  67846",
"C2 CATTLE CO.   PO BOX 234      BOISE CITY    OK  73933",
"COBALT CATTLE - ECKLEY   12998 COUNTY RD 42       ECKLEY   CO  80727",
"COBALT CATTLE - HEREFORD   5150 GREAT PLAINS DRIVE      HEREFORD   TX  79045",
"COBALT CATTLE - KISMET   19016 ROAD I      KISMET   KS  67859",
"COBALT CATTLE - LEOTI   857 N HIGHWAY 25      LEOTI   KS  67861",
"COBALT CATTLE - SUBLETTE   1291 US HWY 160      SUBLETTE   KS  67877",
"COBALT CATTLE - TULIA   6443 FM 928      TULIA   TX  79088",
"COBALT CATTLE CORPORATE   921 LARUE RD SUITE A      GARDEN CITY   KS  67846",
"COBALT CATTLE SATANTA   521 RD 50      SATANTA   KS  67870",
"DINKLAGE - FORT MORGAN   12946 CO RD 21      FORT MORGAN   CO  80701",
"DINKLAGE - PROCTOR   31838 ROAD 385      ILIFF   CO  80736",
"DINKLAGE - SIDNEY   10152 ROAD 20      SIDNEY   NE  69162",
"DINKLAGE - TORRINGTON   5596 US HWY 26      TORRINGTON   WY  82240",
"DINKLAGE CORPORATE   PO BOX 134      SIDNEY   NE  69162",
"DINSDALE - PALMER   PO BOX 38   901 ZURICH ST   PALMER   NE  68864",
"DORENKAMP   34500 COUNTY RD 19      HOLLY   CO  81047",
"DRINNIN FEEDLOTS   XXX",
"ELBERTA VALLEY AG   71750 S. 12100 W.      ELBERTA   UT  84626",
"FRIONA - BOVINA CATTLE COMPANY   PO BOX 150   600 US HWY 60   BOVINA    TX  79009",
"FRIONA - DALHART CATTLE FEEDERS   2795 US-54      DALHART   TX  79022",
"FRIONA - FRIONA FEEDYARD   2730 FM 3140       FRIONA    TX  79035",
"FRIONA - LITTLEFIELD FEEDYARD   1640 FM 37      AMHERST   TX  79312",
"FRIONA - RANDALL COUNTY FEEDERS   15000 FM 2219      AMARILLO   TX  79119",
"FRIONA - SWISHER COUNTY CATTLE COMPANY    6656 FM 214       HAPPY    TX  79042",
"FRIONA CATTLE FEEDERS NORTH #1   922 90TH ROAD      SUBLETTE    KS  67877",
"FRIONA CATTLE FEEDERS NORTH #2   1174 EMPIRE CIRCLE      SATANTA   KS  67870",
"FRIONA CORPORATE   500 S TAYLOR SUITE 601 (LB 253)      AMARILLO   TX  79102",
"FRONTERA FEEDYARD   531 CO RD 153      MULESHOE   TX  79347",
"H & H CATTLE   16708 102ND RD      BURDEN    KS  67019",
"HARRIS FEEDING COMPANY   29475 FRESNO  - COALINGA RD   RT 1 BOX 400   COALINGA   CA  93210",
"HAYWIRE FEEDYARD   3501 SE TETER RD      EL DORADO   KS  67042",
"HERITAGE BEEF   1506 ROAD 30      SUBLETTE   KS  67877",
"HI-GAIN COZAD   401 1 STREET      GOTHENBURG   NE  69138",
"HI-GAIN FARNUM",
"HIGH PLAINS FEEDYARD   2001 S-C ROAD      MITCHELL   NE  69357",
"HY PLAINS FEEDYARD   PO BOX 356      MONTEZUMA   KS  67867",
"JAMIE JARNIGIN",
"JDS LIVESTOCK   10740 HWY 71      SCOTTSBLUFF   NE  69361",
"KADOKA FEEDLOT   24651 FRANKLIN CR. RD      PHILLIP    SD  57567",
"ML Cattle & Feeding, LLC   980 Henry RD      MORRILL   NE  69358",
"LAKIN DAIRY   828 KS-25       LAKIN   KS  67860",
"LOST TRAIL   HC1 BOX 3A      BOISE CITY   OK  73933",
"MAGNUM FEEDYARD   PO BOX 126   11665 MORGAN COUNTY ROAD 1   WIGGINS   CO  80654",
"MASCOW   499N COUNTY ROAD 20      MOSCOW   KS  67952",
"MAVERICK BEEF   10377 US 385      BRIDGEPORT   NE  69336",
"MAVERIC2 BEEF   10377 US 385      BRIDGEPORT   NE  69336",
"NEOSHO VALLEY FEEDERS   26059 VICTORY RD      PARSONS   KS  67357",
"OLSON FARMS   PO BOX 307      HERSHEY   NE  69143",
"PADLOCK RANCH   8420 US HIGHWAY 14      RANCHESTER   WY  82839",
"PAUL MILLER CATTLE COMPANY   4756 STATE HIGHWAY 154      TORRINGTON   WY  82240",
"PERRYTON FEEDERS   13210 HWY 70      PERRYTON   TX  79070",
"PORTER FARMS   3309 RD W7      READING   KS  66868",
"PRATT - ASHLAND FEEDERS   2590 CR L      ASHLAND   KS  67831",
"PRATT - BUFFALO FEEDERS   PO BOX 409   19438 US HWY 64   BUFFALO   OK  73834",
"PRATT - PRATT FEEDERS   PO BOX 945   40010 NW 20TH AVE   PRATT   KS  67124",
"RANDY MILLER CATTLE COMPANY",
"ROAD 5 CATTLE CO",
"ROODE FEEDLOT   PO BOX 510   57010 710TH RD   FAIRBURY   NE  68352",
"SAGE ASSET MANAGEMENT   951 ROAD 13       HUGOTON   KS  67951",
"SMITH VALLEY CATTLE FEEDERS   PO BOX 18   500 HUDSON WAY   SMITH   NV  89430",
"SNAKE CREEK RANCH   2618 CR GG      ASHLAND   KS  67831",
"STROMBERGER FARMS   PO BOX 787      IMPERIAL    NE  69033",
"T&E CATTLE COMPANY   444 W 13TH       GRAND ISLAND   NE  68803",
"THUNDERSTRUCK FARMS   955 S CIRCLE LAND RD      GARDEN CITY   KS  67846",
"TULS   12631 ROAD C      LIBERAL    KS  67901",
"VALLEY FEEDYARD   7775 L 62A      BAYARD    NE  69334",
"VAQUERO TRADING   6510 MCNUTT RD      ANTHONY    NM  88021"
]

PRODUCTS = [
'Acepromazine',
'Advocin',
'Anased La 100mg/ml',
'Banamine',
'Banamine Transdermal',
'Banamine Paste',
'Baytril 100',
'BioMycin 200',
'PenOne Pro',
'Component E-C with Tylan',
'Component TE-IH with Tylan',
'Component TE-IS with Tylan',
'Component TE-G with Tylan',
'Component TE-200 with Tylan',
'Caldex CMPK',
'Ceftiflex',
'Cefenil RTU',
'Cystorelin',
'Dormosedan',
'Dormosedan Gel',
'Depomedrol',
'Dexamethasone',
'Dormosedan',
'Dormosedan Gel',
'Draxxin',
'E-SE',
'Equi Bute Paste Apple',
'Epinephrine',
'EstroPlan',
'Estrumate',
'Excede',
'Excenel RTU',
'Factrel',
'Fertagyl',
'Iodine',
'Lasix',
'Lidocaine',
'Lutalyse',
'Lutalyse (high con)',
'Micotil',
'Multimin 90',
'Mu-SE',
'Naxcel',
'NeoPoly Dex Ophthalmic Ointment',
'Norfenicol',
'NuFlor',
'Oxytocin',
'Polyflex',
'Prostamate',
'Phenylzone Paste',
'Rabvac 3',
'ResFlor Gold',
'Salix or Furosemide',
'Salmonella Newport SRP',
'Sodium Bicarbonate',
'Sodium iodide',
'Sterile Water',
'Sulfadimethoxine 12.5%',
'Sulfadimethoxine 40%',
'Super B complex',
'Sustain III boluses',
'Synchsure',
'Thiamine 200',
'Thiamine 500',
'Uniprim',
'Valcor',
'Vetribute',
'Vitamin B-12, 1000mcg',
'Vitamin B Complex',
'Vitamin E IU',
'Vitamin K',
'Vitamin C',
'Xlyazine',
'Zactran',
'Zuprevo',
]

PRODUCT_DICT = {
    "Acepromazine" : "Acepromazine maleate, 10 mg/ml",
    "Advocin" : "Danofloxacin Mesylate, 180mg/ml",
    "Anased La 100mg/ml" : "Xylazine, 100 mg/ml",
    "Banamine " : "Flunixin Meglumine, 50 mg/ml",
    "Banamine Transdermal" : "Flunixin meglumine, 50 mg/ml",
    "Banamine Paste" : "Flunixin Meglumine Paste, 1500 mg/30-g syringe",
    "Baytril 100" : "Enrofloxacin, 100 mg/ml",
    "BioMycin 200" : "Oxytetracycline, 200 mg/ml",
    "PenOne Pro" : "",
    "Component E-C with Tylan" : "",
    "Component TE-IH with Tylan" : "",
    "Component TE-IS with Tylan" : "",
    "Component TE-G with Tylan" : "",
    "Component TE-200 with Tylan" : "",
    "Caldex CMPK" : "10.8g-8g-2.5g-1.6g-75g/500 ml",
    "Ceftiflex" : "Ceftiofur, 50 mg/ml",
    "Cefenil RTU" : "Ceftiofur, 50 mg/ml",
    "Cystorelin" : "Gonadorelin, 50 mcg/ml",
    "Depomedrol" : "Methylprednisolone, 10 mg/ml",
    "Dexamethasone" : "Dexamethasone, 2 mg/ml",
    "Dormosedan" : "10 mg/ml",
    "Dormosedan Gel" : "7.6 mg/mL detomidine hydrochloride",
    "Draxxin" : "Tulathromycin, 100 mg/ml",
    "E-SE" : "Sodium selenite, 5.48 mg/ml; Vitamin E, 68 IU/ml",
    "Equi Bute Paste Apple" : "Phenylbutazone, 20gm/60ml",
    "Epinephrine" : "Epinephrine, 1 mg/ml",
    "EstroPlan" : "Cloprostenol, 250 mcg/ml",
    "Estrumate" : "Cloprostenol, 250 mcg/ml",
    "Excede" : "Ceftiofur Crystalline Free acid, 200 mg/ml",
    "Excenel RTU" : "Ceftiofur HCl, 50 mg/ml",
    "Factrel" : "Gonadorelin, 50 mg/ml",
    "Fertagyl" : "Gonadorelin, 43 mcg/ml",
    "Iodine" : "",
    "Lasix" : "Furosemide, 5%",
    "Lidocaine" : "Lidocaine HCl, 2.0%",
    "Lutalyse" : "Dinoprost promethamine, 5 mg/ml",
    "Lutalyse (high con)" : "Dinoprost promethamine, 12.5 mg/ml",
    "Micotil" : "Tilmicosin, 300mg/ml",
    "Multimin 90" : "Zn 60mg; Mn 10mg; Se 5 mg;Cu 15 mg /ml",
    "Mu-SE" : "5 mg Selenium, 50 mg Vit E/ml",
    "Naxcel" : "Ceftiofur, 50 mg/ml",
    "NeoPoly Dex Ophthalmic Ointment" : "Neomycin, Polymyxin B, Dexamethasone, 3.5 g",
    "Norfenicol" : "Florfenicol, 300 mg/ml",
    "NuFlor" : "Florfenicol, 300 mg/ml",
    "Oxytocin" : "Oxytocin, 20 USP/ml",
    "Polyflex" : "Ampicillin, 25 g",
    "Prostamate" : "Dinoprost tromethamine, 5 mg/ml",
    "Phenylzone Paste" : "Phenylbutazone, 1g/3ml ",
    "Rabvac 3" : "Killed Rabies Virus Vaccine",
    "ResFlor Gold" : "Florfenicol, 300 mg/ml; Flunixin meglumine 16.5 mg/ml",
    "Salix or Furosemide" : "Furosemide, 50 mg/ml",
    "Salmonella Newport SRP" : "",
    "Sodium Bicarbonate " : "Sodium Bicarbonate, 8.4%",
    "Sodium iodide" : "Sodium Iodide, 200 mg/ml",
    "Sterile Water" : "Water, 100%",
    "Sulfadimethoxine 12.5%" : "SDM 12.5% Sulfadimethoxine",
    "Sulfadimethoxine 40%" : "40% Sulfadimethoxine",
    "Super B complex" : "Thiamine HCL 100mg, Riboflavin 5mg, Pyridoxine HCL 10mg, Niacinamide 100mg, d-Panthenol 10mg, Cyanocobalamin 100mcg per ml",
    "Sustain III boluses" : "Sulfamethazine, 8.02 g/bolus",
    "Synchsure" : "Cloprostenol, 250 mcg/ml",
    "Thiamine 200" : "Thiamine HCl, 200 mg/ml",
    "Thiamine 500" : "Thiamine HCl, 500 mg/ml",
    "Uniprim" : "67 mg trimethoprim, 333 mg sulfadiazine/g",
    "Valcor" : "5 mg/mL doramectin, 150 mg/mL levamisole",
    "Vetribute" : "Phenylbutazone, 20 gm",
    "Vitamin B-12, 1000mcg" : "Cyanocobalamin, 1000mcg/ml",
    "Vitamin B Complex" : "Thiamine, 50 mg; Riboflavin, 2mg; Pyridoxine, 2mg; Niacin, 100mg; Panthenol, 10mg; Cobalt, 0.4 ppm/ml",
    "Vitamin E IU" : "Tocopherol, 300 mg/ml or 500 mg/ml",
    "Vitamin K" : "Phytonadione, 10 mg/ml",
    "Vitamin C" : "Sodium ascorbate, 250 mg/ml",
    "Xylazine" : "Xylazine 100mg/ml",
    "Zactran" : "Gamithromycin, 150 mg/ml",
    "Zuprevo" : "Tildopirosin, 180 mg/ml"
  }

# Basic route - home page
@app.route('/')
def home():
    return render_template('vet_select.html', vet_dict = VET_DICT)

# Select Feedlot
@app.route('/feedlot', methods=['POST', 'GET'])
def feedlot():
    # get selected form options and save in a session for later
    if request.method == 'POST':
        vet = request.form.get('vet_select')
        if vet:
            session['selected_vet'] = vet
        feedlot = request.form.get('feedlot_select')
        if feedlot:
            session['selected_feedlot'] = feedlot

            return redirect(url_for('drugs'))


    return render_template('feedlot_select.html', feedlots = FEEDLOTS)

@app.route('/drugs', methods=['POST', 'GET'])
def drugs():
    if request.method == 'POST':
        return redirect('/generate')

    return render_template('drugs.html', products = PRODUCTS)

@app.route('/generate', methods=['POST', 'GET'])
def generate():
    if request.method == 'POST':

        # get each set of inputs as a list
        species = request.form.getlist('species[]')
        products = request.form.getlist('product[]')
        chemicals = [PRODUCT_DICT[key] for key in products]
        quantities = request.form.getlist('quantity[]')
        sizes = request.form.getlist('size[]')
        notes = request.form.getlist('notes[]')



        # load in workbook
        wb = load_workbook("/home/kyzerfox/mysite/Template.xlsx")
        ws = wb["Sheet1"]

        # add vet name to signature and info
        vet = session['selected_vet']
        ws["E6"].value = vet
        ws["B44"].value = vet

        # add feedlot name to info
        feedlot = session['selected_feedlot']
        ws["B5"].value = feedlot

        # ADD DRUG DATA
        alphabet_map = ['A', 'B', 'C', 'D', 'E', 'F']
        row_num = 13

        for row in zip(species, products, chemicals, quantities, sizes, notes):
            for index, item in enumerate(row):
                coord = alphabet_map[index] + str(row_num)
                ws[coord].value = item
            row_num += 1

        # ADD TODAY'S DATE AND EXPIRATION
        now = datetime.now()
        format_now = now.strftime("%m/%d/%Y")
        ws["F2"].value = format_now
        x = datetime.today()
        quarters = ["3/31", "6/30", "9/30", "12/31"]
        quarter = (x.month-1)//3
        this_quarter = quarters[quarter] + "/" + str(datetime.today().year)
        ws["F3"].value = this_quarter

        # ADD VET SIGNATURE
        for d in VET_DICT:
            if d['name'] == vet:
                img = Image(d['signature'])

        # adjust image dimensions
        img.width = 220.8  # width in pixels
        img.height = 48 # height in pixels

        # add the image to the specified cell
        ws.add_image(img, 'A40')

        # ADD LICENSE
        for d in VET_DICT:
            if d['name'] == vet:
                licenses = d['licenses']
                state = feedlot[-8:-6]
                for lic in licenses:
                    if lic[0:2] == state:
                        ws['E10'].value = lic




        # save script
        wb.save("Script.xlsx")
        wb.close()


        # email script
        EMAIL_ADDRESS = '' # Hidden for Privacy
        EMAIL_PASSWORD = '' # Hidden for Privacy

        msg = EmailMessage()
        msg["Subject"] = "Authorization Script"
        msg["From"] = EMAIL_ADDRESS
        msg["To"] = "" # Hidden for Privacy


        files = ["Script.xlsx"]
        for file in files:
            with open(file, "rb") as f:
                file_data = f.read()
                file_name = f.name
                msg.add_attachment(file_data, maintype="application", subtype="octet_stream", filename=file_name)


        with smtplib.SMTP_SSL("smtp.gmail.com", 465) as smtp:
            smtp.login(EMAIL_ADDRESS, EMAIL_PASSWORD)

            smtp.send_message(msg)

        return redirect(url_for("confirmation"))

    return render_template('generate.html')

@app.route('/confirmation', methods=['GET'])
def confirmation():
    return render_template('confirm.html')


if __name__ == "__main__":
    app.run(debug=True)