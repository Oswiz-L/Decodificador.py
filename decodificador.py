import pandas as pd
import io
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

csv_data = """Empresa solicitada,Dominio,Empresa en Apollo,Nombre,Apellido oculto,Cargo,ID Apollo,Email disponible,Tel directo,Estatus
Grupo Bimbo,grupobimbo.com,Grupo Bimbo,Daniel,Se***e,Executive President,615f3426466e6f0001ad01ea,true,Yes,Encontrado
Grupo Bimbo,grupobimbo.com,Grupo Bimbo,Satyam,Ma***r,Director,60b77780c9c38400019a0106,true,Yes,Encontrado
Fresh Del Monte Produce México,freshdelmonte.com,Fresh Del Monte,Nazeen,Az***d,Human Resources Manager,606d9d112b88720001123261,true,Yes,Encontrado
Fresh Del Monte Produce México,freshdelmonte.com,Fresh Del Monte,Jorge,Pe***z,Human Resourses Director México,5d53d069a3ae614c62105a13,true,Yes,Encontrado
Mission Produce México,missionproduce.com,Mission Produce Perú,Wendy,Ca***o,Analista Sr de Seleccion del Talento,6799e6b1433ce1000183b654,true,Maybe,Encontrado
Mission Produce México,missionproduce.com,Mission Produce Perú,Pamela,Ve***z,Analista Corporativa de Formación y Entrenamiento,6735d1695e06990001c5d441,true,Maybe,Encontrado
Calavo de México,calavo.com,Calavo Growers,Joseph,Ma***e,Packing House Manager,66f2b692e935b4000175a70d,true,Yes,Encontrado
Calavo de México,calavo.com,Calavo Growers,James,Sn***r,Chief Financial Officer,65978d22a4c59d0001c4808e,true,Yes,Encontrado
Hortifrut México,hortifrut.com,HORTIFRUT,Yasha,Ti***a,Corporate Leader of Change Management and Culture,6009a5a16688ed0001780418,true,Yes,Encontrado
Hortifrut México,hortifrut.com,HORTIFRUT,Gabriel,Go***a,CFO,67c030b0590cb000016d1b62,true,Yes,Encontrado
Pilgrim's México,pilgrims.com.mx,Pilgrim´s México,Alejandro,Ga***s,Gerente Recursos Humanos Complejo Norte,6331c0af130f800001e1c4e4,true,Yes,Encontrado
Pilgrim's México,pilgrims.com.mx,Pilgrim´s México,Camila,Re***k,Marketing Manager Premium Brands,6061c95a34c5e100011e3915,true,Yes,Encontrado
Sigma Foods,sigma-alimentos.com,Sigma,Ivonne,Ba***s,Global Talent Planning & Development Director,69033a2a8b84fe000169a5d5,true,Yes,Encontrado
Sigma Foods,sigma-alimentos.com,Sigma,Martin,Ru***z,Generalista de Capital Humano,60c65109bbeb3f000146e055,true,Yes,Encontrado
Gruma / Maseca,gruma.com,GRUMA,Pedro,Go***z,Gerente Corporativo de Seguridad y Salud,5d39316aa3ae61898c25ab00,true,Yes,Encontrado
Gruma / Maseca,gruma.com,GRUMA,Sebastian,Le***n,Regional EHS Chief Centroamérica y Ecuador,68618b199565ca0001f6e173,true,Yes,Encontrado
Industrias Bachoco,bachoco.com.mx,Grupo Bachoco,Luis,Va***a,Digital Marketing Leader,64a843ab98e1f70001776885,true,Yes,Encontrado
Industrias Bachoco,bachoco.com.mx,Grupo Bachoco,Miguel,Lo***z,Gerente de Recursos Humanos UN Peninsula,5d4192cea3ae61721ca2a632,true,Yes,Encontrado
Grupo Herdez,grupoherdez.com.mx,Grupo Herdez,Lidia,Va***s,Gerencia de Atracción de Talento,60640c0080e0be00016053e9,true,Yes,Encontrado
Grupo Herdez,grupoherdez.com.mx,Grupo Herdez,Jorge,Lo***z,Gerente de Programa ERP SAP S/4 Hana,676f2278f8360a0001439d2c,true,Yes,Encontrado
ADM México,adm.com,ADM,Pierre-Luc,Ma***i,Risk Manager,630c6d55604a690001e029c7,true,Yes,Encontrado
ADM México,adm.com,ADM,Barbara,Ma***s,Latam Talent Acquisition Specialist,619e4c1d4c06a200011f7206,true,Yes,Encontrado
Bunge México,bunge.com,Bunge,Roque,Si***a,Especialista de RH,671c9628f069b1000132c7ba,true,Yes,Encontrado
Bunge México,bunge.com,Bunge,Carolina,Ga***i,HR Business Partner Manager,60ffe7f9313f1c00019362e2,true,Yes,Encontrado
Ingredion México,ingredion.com,Ingredion Incorporated,Gabriel,Ce***e,HR Manager Mogi Guaçu Plant,5aa866c8a3ae61530f8f20ac,true,Yes,Encontrado
Ingredion México,ingredion.com,Ingredion Incorporated,Mehwish,If***r,Sr. HR Professional,680b147cf9a16a0001886af9,true,Yes,Encontrado
Camposol México,camposol.com,Camposol S. A.,Bruno,Ca***n,Gerente de Personas Cultura y Organización - Perú,54a794857468696220863f42,true,Yes,Encontrado
Camposol México,camposol.com,Camposol S. A.,Jose,Ro***z,Jefe de Atracción y Selección,5f06f38c4bcafd000185149c,true,Yes,Encontrado
Tyson Foods México,tyson.com,Tyson Foods,Jason,Ri***r,Plant Engineering,54a736c1746869730a819a1f,true,Yes,Encontrado
Tyson Foods México,tyson.com,Tyson Foods,Ryan,Lo***n,Head of HR Policy Administration and Governance,65dacee26d2dda0001f301a8,true,Yes,Encontrado
Cargill México,cargill.com.mx,Cargill de México S.A. De C.V.,David,Ga***a,NA PM&S Services Buyer,57dd3fc5a6da987b3d3d32d3,true,Yes,Encontrado
Cargill México,cargill.com.mx,Cargill de México S.A. De C.V.,Leticia,Gu***n,Assistant Director,6129bd7efe04a900017b0da3,true,Yes,Encontrado
Driscoll's México / BerryMex,driscolls.com,Driscoll's,Otman,Qa***i,Social & Environnemental Impact Manager,57d943a8a6da98723a19450c,true,Yes,Encontrado
Driscoll's México / BerryMex,driscolls.com,Driscoll's,Oumaima,Bo***a,HR Employee Experience Specialist,6550bfb8b43c08000140924d,true,Yes,Encontrado
NatureSweet México,naturesweet.com,NatureSweet,Mario,Ro***o,Coordinador de Atracción y Desarrollo,60cb4def5f927200018ed545,true,Yes,Encontrado
NatureSweet México,naturesweet.com,NatureSweet,Fernanda,Su***z,Sustainability and Social Impact Director,64ed38e2a32cb10001f04518,true,Yes,Encontrado
Grupo West Pak de México,westpakavocado.com,West Pak Avocado Inc.,Jennifer,Ze***s,National Director of Sales & Business Development,54a557e97468692fa231db90,true,Yes,Encontrado
Grupo West Pak de México,westpakavocado.com,West Pak Avocado Inc.,Joe,Na***a,Vice President of Sales and Business Development,66fc21a1f3686a00011dd8d8,true,Yes,Encontrado
Agrovision México,agrovisioncorp.com,AGROVISION PERÚ,Silvia,Be***s,Superintendente de Gestión y Desarrollo Humano,60927582f4a922000133058a,true,Yes,Encontrado
Agrovision México,agrovisioncorp.com,AGROVISION PERÚ,Renato,No***a,Superintendente de Compras,6748e4105eecb80001f50f5f,true,Yes,Encontrado
Berries Paradise,berriesparadise.com,Berries Paradise Official,Manolo,Re***s,Chief Executive Officer NorthAmerica,66f7b9bed120320001935e00,true,Yes,Encontrado
Berries Paradise,berriesparadise.com,Berries Paradise Official,Cesar,Me***a,CEO,5f5c49827e35b50001f44f93,true,Yes,Encontrado
Mastronardi Produce México / SUNSET,sunsetgrown.com,Mastronardi Produce,Eder,Ri***s,Procurement Manager Berries,57dfc13ea6da980ae7a9c077,true,Yes,Encontrado
Mastronardi Produce México / SUNSET,sunsetgrown.com,Mastronardi Produce,Conor,Ch***s,Account Manager,66ff2f23607297000150dc2a,true,Yes,Encontrado
Red Sun Farms México,redsunfarms.com,Red Sun Farms,Jose,Go***z,Gerente Sr de RH y Relaciones Laborales,60c4cc013b67cb00012a9fcc,true,Yes,Encontrado
Red Sun Farms México,redsunfarms.com,Red Sun Farms,Paul,Ma***i,Business Development Account Manager,612a60f9fe1e8900012fa216,true,Maybe,Encontrado
Index Fresh México,indexfresh.com,Index Fresh Inc,John,Dm***w,Vice President of Business Development,66f6d296d8ba5a0001dcc7fe,true,Yes,Encontrado
Index Fresh México,indexfresh.com,Index Fresh Inc,Susie,Rea,Sales Business Development,54a7349c7468696b7fddd51e,true,Yes,Encontrado
FreshKampo,freshkampo.com,FreshKampo,Lizeth,Ro***z,Purchasing Manager,627fac2f13a69e0001d0493d,true,Yes,Encontrado
FreshKampo,freshkampo.com,FreshKampo,Elizabeth,Ro***z,Manager of rr. hh.,63c1c11adce96c00011d9651,true,Yes,Encontrado
Naturipe Farms México,naturipefarms.com,Naturipe Farms,Ryan,Re***y,Key Account Manager,557131757369645345120900,true,Yes,Encontrado
Naturipe Farms México,naturipefarms.com,Naturipe Farms,Ashley,Fi***r,Vice President Marketing,60ede5454b099d0001db59fd,true,Yes,Encontrado
Agroberries México,agroberries.cl,AgroBerries,Hermann,Me***g,Market Manager Asia,57d5fee8a6da98616172bd12,true,Yes,Encontrado
Agroberries México,agroberries.cl,AgroBerries,Francisco,Da***o,Quality Assurance and Postharvest Manager,6139e72dd6997b0001ddcf9b,true,Yes,Encontrado
Frusan México,frusan.cl,Frusan S.A.,Francisca,Ca***g,Commercial Manager,667c27939959c40001fbe94f,true,Yes,Encontrado
Frusan México,frusan.cl,Frusan S.A.,Ariel,Po***o,Jefe de Departamento Técnico de Arándano,54a3c39a746869344215eb10,true,Yes,Encontrado
SanLucar México,sanlucar.com,SanLucar Company,Faycal,Gh***i,Country HRD & CR,5ef249f52d13c90001c7f42d,true,Maybe,Encontrado
SanLucar México,sanlucar.com,SanLucar Company,Bilal,Is***a,Commercial Director- Middle East & Far East,557093db73696425d2de5000,true,Yes,Encontrado
Wholesum Harvest México,wh.farm,Wholesum,Luis,Re***s,Propagation Grower,6349b9b4533aef0001c2d12d,true,Yes,Encontrado
Wholesum Harvest México,wh.farm,Wholesum,Jose,Paz,Head Grower,54a598147468692fa2ee1a9d,true,Yes,Encontrado
Grupo KUO / Kekén,kuo.com.mx,Kekén,Alfonso,Ol***e,Gerente Comercial Valle de Mexico,611d25838db9cb000111f3bb,true,Yes,Encontrado por alias Kekén
Grupo KUO / Kekén,kuo.com.mx,Kekén,Ivette,Vi***o,Gerente Sr de Capital Humano de Plantas Industriales México,5d942260a3ae612a28d4a0d4,true,Yes,Encontrado por alias Kekén
Grupo Porcícola Mexicano / Kekén,keken.com.mx,Kekén,Alfonso,Ol***e,Gerente Comercial Valle de Mexico,611d25838db9cb000111f3bb,true,Yes,Encontrado
Grupo Porcícola Mexicano / Kekén,keken.com.mx,Kekén,Ivette,Vi***o,Gerente Sr de Capital Humano de Plantas Industriales México,5d942260a3ae612a28d4a0d4,true,Yes,Encontrado
Bayer Crop Science México,bayer.com,Bayer,Simon,Ma***g,Innovation Manager,66f8aa521fb6a70001039eb0,true,Yes,Encontrado
Bayer Crop Science México,bayer.com,Bayer,Malu,Na***r,Regional Head Crop Science Asia,5e77be03b72f4e000153fb77,true,Yes,Encontrado
Corteva Agriscience México,corteva.mx,Corteva Agriscience,Reiny,Pu***i,Country HR Leader,6119e7a7e071ea00018ceb58,true,Maybe,Encontrado
Corteva Agriscience México,corteva.mx,Corteva Agriscience,Geraldo,D'***s,Head Commercial Excellence,67c84c4c3707030001349e01,true,Maybe,Encontrado
BASF Agricultural Solutions México,basf.com,BASF,Markus,Ka***h,,67ab19bd768f9100015fe91f,true,Yes,Encontrado
BASF Agricultural Solutions México,basf.com,BASF,Trusha,Pa***r,Human Resources Generalist,61e7bb060de9880001491ee0,true,Yes,Encontrado
UPL México,upl-ltd.com,UPL,Shan,Ja***a,Regional Supply Chain & Finance Manager,54a4fd837468692fa2fb1474,true,Yes,Encontrado
UPL México,upl-ltd.com,UPL,Parth,Pa***h,Talent Acquisition Specialist & HR,5f9a85a455d3d60001baee50,true,Yes,Encontrado
AGCO México / Massey Ferguson,agcocorp.com,AGCO Corporation,Laura,Da***r,"HR Manager – Employee Communications, Diversity, Equity & Inclusion, Change Management, HRBP IT SA",60798b77fd24f20001828716,true,Yes,Encontrado
AGCO México / Massey Ferguson,agcocorp.com,AGCO Corporation,Umut,Al***n,"Senior Director, Finance, AGCO Budapest SSC and Global FP&A",60deca00ac2a98000150085a,true,Yes,Encontrado
Trimble Agriculture México,agriculture.trimble.com,Trimble Inc.,Adam,Go***z,"Expert in Product Design, UX/UI Design, Design Systems, Branding, Graphic & Web Design",66577b6d51a6f6000192d3d1,true,Yes,Encontrado
Trimble Agriculture México,agriculture.trimble.com,Trimble Inc.,Marcelo,Ca***o,Senior Database Administrator,66fa1549611997000192b2dc,true,Yes,Encontrado
SuKarne,sukarne.com,SuKarne,Eduardo,Fe***z,Gte Universidad SuKarne,54a2014f746869382588ce04,true,Yes,Solo 1 lead encontrado
Berry Lovers,berrylovers.net,Berry Lovers,Ricardo,Ce***a,Gerente de Informtica,54a5f34e7468692abff133b6,false,Yes,Encontrado
Berry Lovers,berrylovers.net,Berry Lovers,Vanessa,Co***s,Jefe de Riego,64280c7f9784d50001229985,false,Maybe,Encontrado
Divemex,divemex.com,,,,,,,Sin 2 leads confirmados en Apollo
Del Campo Supreme,delcampomexico.com,,,,,,,Sin 2 leads confirmados en Apollo
Pinos Produce,pinosproduce.com,,,,,,,Sin 2 leads confirmados en Apollo
Avomex / Simplot México,simplot.com,,,,,,,Sin 2 leads confirmados en Apollo
Syngenta México,syngenta.com.mx,,,,,,,Sin 2 leads confirmados en Apollo
FMC Agroquímica México,fmcagroquimica.com.mx,,,,,,,Sin 2 leads confirmados en Apollo
Yara México,yara.com.mx,,,,,,,Sin 2 leads confirmados en Apollo
John Deere México,deere.com.mx,,,,,,,Sin 2 leads confirmados en Apollo
CNH Industrial / New Holland México,agriculture.newholland.com,,,,,,,Sin 2 leads confirmados en Apollo
Kubota México,kubota.com.mx,,,,,,,Sin 2 leads confirmados en Apollo
Henry Avocado México,henryavocado.com,,,,,,,Sin 2 leads confirmados en Apollo
Aguacatera Cupanda,cupanda.com.mx,,,,,,,Sin 2 leads confirmados en Apollo
Empacadora San Lorenzo,empesa.com.mx,,,,,,,Sin 2 leads confirmados en Apollo
Frutas Finas de Valles de Michoacán,frutasfinasdevallesdemichoacán.com.mx,,,,,,,Dominio con acentos / sin 2 leads confirmados
Empacadora Los Cerritos,empacadoraloscerritos.com.mx,,,,,,,Sin 2 leads confirmados en Apollo
Empacadora Avoperla,avoperla.com,,,,,,,Sin 2 leads confirmados en Apollo
Grupo Avohit,avohit.com,,,,,,,Sin 2 leads confirmados en Apollo
SAR Quality,sarquality.com.mx,,,,,,,Sin 2 leads confirmados en Apollo
Empaque de Frutas de la Comunidad Indígena,empaquedefrutasdelacomunidadindígena.com.mx,,,,,,,Dominio con acentos / sin 2 leads confirmados
Empacadora de Aguacates El Durazno,empacadoradeaguacateseldurazno.com.mx,,,,,,,Sin 2 leads confirmados en Apollo
Frutícola Velo,frutícolavelo.com.mx,,,,,,,Dominio con acentos / sin 2 leads confirmados
AvoKing,avoking.com.mx,,,,,,,Sin 2 leads confirmados en Apollo
Empacadora El Tarasco,eltarasco.com,,,,,,,Sin 2 leads confirmados en Apollo
Grupo Aguacatero Los Reyes,grupoaguacaterolosreyes.com.mx,,,,,,,Sin 2 leads confirmados en Apollo
Frutas Selectas del Pacífico,frutasselectasdelpacífico.com.mx,,,,,,,Dominio con acentos / sin 2 leads confirmados
RCG Berries,rcgberries.com,,,,,,,Sin 2 leads confirmados en Apollo
Los Reyes Berries,losreyesberries.com.mx,,,,,,,Sin 2 leads confirmados en Apollo
Rancho Medio Kilo,ranchomediokilo.com.mx,,,,,,,Sin 2 leads confirmados en Apollo
Agrícola Santa Azul,agrícolasantaazul.com.mx,,,,,,,Dominio con acentos / sin 2 leads confirmados
HortiFruit / Atlantic Blue México,hortifruit.com.mx,,,,,,,Sin 2 leads confirmados en Apollo
Agrícola La Loma Berries,agrícolalalomaberries.com.mx,,,,,,,Dominio con acentos / sin 2 leads confirmados
Growers Union Berries México,growersunionberriesméxico.com.mx,,,,,,,Dominio con acentos / sin 2 leads confirmados
Agrícola El Rosal,agrícolaelrosal.com.mx,,,,,,,Dominio con acentos / sin 2 leads confirmados
Hortalizas Argaman,hortalizasargaman.com.mx,,,,,,,Sin 2 leads confirmados en Apollo
Agrícola Zarattini,agrícolazarattini.com.mx,,,,,,,Dominio con acentos / sin 2 leads confirmados
Agrícola Don Roberto,agrícoladonroberto.com.mx,,,,,,,Dominio con acentos / sin 2 leads confirmados
Agrícola Chaparral,agrícolachaparral.com.mx,,,,,,,Dominio con acentos / sin 2 leads confirmados
Agrícola Los Cerritos,agrícolaloscerritos.com.mx,,,,,,,Dominio con acentos / sin 2 leads confirmados
Hortícola Cimarrón,hortícolacimarrón.com.mx,,,,,,,Dominio con acentos / sin 2 leads confirmados
Grupo Alta,grupoalta.com,,,,,,,Sin 2 leads confirmados en Apollo
Agrícola Industrial La Villita,agrícolaindustriallavillita.com.mx,,,,,,,Dominio con acentos / sin 2 leads confirmados
Triple H Produce México,tripleh.com.mx,,,,,,,Sin 2 leads confirmados en Apollo
Agroexportadora del Noroeste,agroexportadoradelnoroeste.com.mx,,,,,,,Sin 2 leads confirmados en Apollo
Bebo Farms México,bebofarmsméxico.com.mx,,,,,,,Dominio con acentos / sin 2 leads confirmados
Minsa,minsa.com.mx,,,,,,,Sin 2 leads confirmados en Apollo
La Moderna,lamoderna.com.mx,,,,,,,Sin 2 leads confirmados en Apollo
Norson,norson.net,,,,,,,Sin 2 leads confirmados en Apollo
Procesa / Qualtia Alimentos,qualtia.com.mx,,,,,,,Sin 2 leads confirmados en Apollo
Grupo Pinsa,pinsa.com,,,,,,,Sin 2 leads confirmados en Apollo
Regal Springs México,regalsprings.com.mx,,,,,,,Sin 2 leads confirmados en Apollo
Productora de Huevo San Juan,huevosanjuan.com.mx,,,,,,,Sin 2 leads confirmados en Apollo
Agrícola San Isidro,agrícolasanisidro.com.mx,,,,,,,Dominio con acentos / sin 2 leads confirmados
Agrícola Santa Mónica,agrícolasantamónica.com.mx,,,,,,,Dominio con acentos / sin 2 leads confirmados
Grupo Trimex,grupotrimex.com.mx,,,,,,,Sin 2 leads confirmados en Apollo
Grupo Minsa / Maíz Industrializado,minsa.com.mx,,,,,,,Sin 2 leads confirmados en Apollo
Granjas Carroll de México,granjascarroll.com,,,,,,,Sin 2 leads confirmados en Apollo
Grupo Pecuario San Antonio,grupopecuariosanantonio.com.mx,,,,,,,Sin 2 leads confirmados en Apollo
Marindustrias,grupomar.com,,,,,,,Sin 2 leads confirmados en Apollo
Avícola Tehuacán,socorrito.com,,,,,,,Sin 2 leads confirmados en Apollo
Netafim México,netafim.com.mx,,,,,,,Sin 2 leads confirmados en Apollo"""

# Convertir el texto CSV a un DataFrame de Pandas
df = pd.read_csv(io.StringIO(csv_data))

# Limpiar y organizar los datos (usamos na_position='last' para que las filas sin leads no causen error al ordenar)
df = df.sort_values(by=['Empresa solicitada', 'Nombre'], na_position='last').reset_index(drop=True)

# Reorganizar el orden de las columnas de manera lógica con los nuevos campos
column_order = [
    'Empresa solicitada', 'Dominio', 'Empresa en Apollo', 
    'Nombre', 'Apellido oculto', 'Cargo', 
    'Tel directo', 'Email disponible', 'Estatus', 'ID Apollo'
]
df = df[column_order]

# Guardar en archivo Excel
file_path = "Contactos_Nuevos_Actualizado.xlsx"
df.to_excel(file_path, index=False, engine='openpyxl')

# Aplicar formato profesional al archivo Excel con openpyxl
wb = load_workbook(file_path)
ws = wb.active
ws.title = "Contactos"

# Definir estilos
header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
header_font = Font(color="FFFFFF", bold=True)
alignment_center = Alignment(horizontal="center", vertical="center")
alignment_left = Alignment(horizontal="left", vertical="center")

thin_border = Border(left=Side(style='thin', color='D3D3D3'),
                     right=Side(style='thin', color='D3D3D3'),
                     top=Side(style='thin', color='D3D3D3'),
                     bottom=Side(style='thin', color='D3D3D3'))

fill_even = PatternFill(start_color="F9F9F9", end_color="F9F9F9", fill_type="solid")
fill_odd = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

green_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
yellow_fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")

# Dar formato a los encabezados
for col in range(1, ws.max_column + 1):
    cell = ws.cell(row=1, column=col)
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = alignment_center
    cell.border = thin_border

# Aplicar franjas (zebra striping) y formato condicional
for row in range(2, ws.max_row + 1):
    for col in range(1, ws.max_column + 1):
        cell = ws.cell(row=row, column=col)
        cell.border = thin_border
        cell.alignment = alignment_left
        
        if row % 2 == 0:
            cell.fill = fill_even
        else:
            cell.fill = fill_odd
            
        header_val = ws.cell(row=1, column=col).value
        
        # Formato condicional dependiendo del valor de la celda
        if header_val == 'Email disponible':
            val = str(cell.value).lower().strip()
            if val == 'true':
                cell.fill = green_fill
            elif val == 'false':
                cell.fill = red_fill
        elif header_val == 'Tel directo':
            val = str(cell.value).lower().strip()
            if val == 'yes':
                cell.fill = green_fill
            elif val == 'maybe':
                cell.fill = yellow_fill

# Ajustar automáticamente el ancho de las columnas
for col in range(1, ws.max_column + 1):
    max_length = 0
    column_letter = get_column_letter(col)
    for cell in ws[column_letter]:
        try:
            if len(str(cell.value)) > max_length:
                max_length = len(str(cell.value))
        except:
            pass
    adjusted_width = (max_length + 2)
    ws.column_dimensions[column_letter].width = adjusted_width

ws.auto_filter.ref = ws.dimensions
ws.freeze_panes = "A2"

wb.save(file_path)
print(f"File generated: {file_path}")