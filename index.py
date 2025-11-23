from colorama import Fore
from tqdm import tqdm
import pyfiglet
import os
import time
import re
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.support.ui import Select
from selenium.common.exceptions import NoSuchElementException
from openpyxl import Workbook
wb = Workbook() #Cria um novo arquivo Excel vazio na memória. (Um “.xlsx” ainda não salvo.)
ws = wb.active #Pega a primeira planilha desse arquivo (a aba padrão) para você escrever nela.
m = [Fore.GREEN + f"💠 Sejam bem Vindo",Fore.WHITE + f"\n 👤 Qual o seu " + Fore.GREEN + "Nome: " + Fore.WHITE]
m1 = [Fore.YELLOW + f"⚠️  seu nome está correto ? " + Fore.WHITE + "(" + Fore.GREEN + f"s" + Fore.WHITE + "/" + Fore.RED + "n" + Fore.WHITE + ")" + ": "]
m2 = [Fore.RED + f"🟥  Error , Nenhuma Alternativa Conhecida Selecionada , por favor , tente novamente " + Fore.WHITE + "(" + Fore.GREEN + f"s" + Fore.WHITE + "/" + Fore.RED + "n" + Fore.WHITE + ")" + ": "]
m3 = [Fore.WHITE + "⚧ Qual o seu Gênero ? " + Fore.BLUE + "♂️  Masculino " + Fore.WHITE + "ou" + Fore.LIGHTRED_EX + " ♀️  Feminino " + Fore.WHITE + Fore.WHITE + "(" + Fore.BLUE + f"m" + Fore.WHITE + "/" + Fore.LIGHTRED_EX + "f" + Fore.WHITE + "): "]
m4 = [Fore.RED + f"🟥  Error , Nenhuma Alternativa Conhecida Selecionada , por favor , tente novamente " + Fore.WHITE + "(" + Fore.BLUE + f"m" + Fore.WHITE + "/" + Fore.LIGHTRED_EX + "f" + Fore.WHITE + ")" + ": "]
m5 = [Fore.WHITE + f"Novamente seja muito bem vindo ao " + Fore.CYAN + "DataCore" + Fore.WHITE + " para iniciarmos precisarei que diga-me , qual produto tem interesse em pesquisar ? \n" + "lhe apresentando bem " + Fore.YELLOW + "⚡  rapidinho " + Fore.WHITE + "nosso sistema consiste em trazer ao usuário (você 🧑) as variaveis de preços , sites e descrições dos \n produto que você deseja sem a necessidade precisar perder horas e horas do seu tempo procurando, então nosso sistema fornece" + "\n 🟢  Todos os "+Fore.GREEN+"Sites"+Fore.WHITE+"\n 🟢  Todos os "+Fore.GREEN+"Preços"+Fore.WHITE+"\n 🟢  Todos as "+Fore.GREEN+"Descrições"+Fore.WHITE+"\n então para iniciarmos precisamos que você dê um nome a sua pasta \n"+"📂 Nome da "+Fore.GREEN+"Pasta"+Fore.WHITE+": "]
m6 = [Fore.WHITE + f"Novamente seja muito bem vindo ao " + Fore.CYAN + "DataCore" + Fore.WHITE + " para iniciarmos precisarei que diga-me , qual produto tem interesse em pesquisar ? \n" + "lhe apresentando bem " + Fore.YELLOW + "⚡  rapidinho " + Fore.WHITE + "nosso sistema consiste em trazer ao usuário (você 👩) as variaveis de preços , sites e descrições dos \n produto que você deseja sem a necessidade precisar perder horas e horas do seu tempo procurando, então nosso sistema fornece" + "\n 🟢  Todos os "+Fore.GREEN+"Sites"+Fore.WHITE+"\n 🟢  Todos os "+Fore.GREEN+"Preços"+Fore.WHITE+"\n 🟢  Todos as "+Fore.GREEN+"Descrições"+Fore.WHITE+"\n então para iniciarmos precisamos que você dê um nome a sua pasta \n"+"📂 Nome da "+Fore.GREEN+"Pasta"+Fore.WHITE+": "]
m7 = [Fore.RED + f"🟥  Error , o seu nome não pode ser vazio ou nulo !!\n"]
m8 = [Fore.RED + f"🟥  Error , o nome da "+Fore.GREEN+"Pasta"+Fore.RED+" não pode ser vazio ou nulo nem conter caracteres especiais !!\n"]
m9 = [Fore.WHITE + f"Nome da "+Fore.GREEN+"Pasta"+Fore.WHITE+": "]
m10 = [Fore.RED + f"📢 ESSA PASTA JÁ EXISTE \n"]
m11 = ["🌑","🌒","🌓","🌔","🌕","🌖","🌗","🌘"]
m12 = [Fore.GREEN + "🟢  PASTA CRIADA \n" + Fore.WHITE + "⭐ Qual o "+Fore.GREEN+"Produto"+Fore.WHITE+" você tem interesse em saber as informações ? \n"+"Nome do "+Fore.GREEN+"Produto"+Fore.WHITE+": "]
m13 = [Fore.RED + "O Produto necessariamente precisa existir !!! \n"+Fore.WHITE+"vamos tentar mais uma vez \n"+"Nome do "+Fore.GREEN+"Produto"+Fore.WHITE+": "]
print(Fore.CYAN + pyfiglet.figlet_format(f"DataForge"))

for i in m:
    for l in i:
        print(f"{l}",end="",flush=True)
        time.sleep(0.05)
nome = input("")

while not nome.strip():
    for i in m7:
        for l in i:
            print(f"{l}",end="",flush=True)
            time.sleep(0.05)
    for i in m:
        for l in i:
            print(f"{l}",end="",flush=True)
            time.sleep(0.05)
    nome = input("")

for i in m1:
    for l in i:
        print(f"{l}",end="",flush=True)
        time.sleep(0.05)
nome_confirm = input("")

while str(nome_confirm).lower() not in ("s","n"):
    for i in m2:
        for l in i:
            print(f"{l}",end="",flush=True)
            time.sleep(0.05)
    nome_confirm = input("")

while str(nome_confirm).lower() == "n":
    for i in m:
        for l in i:
            print(f"{l}",end="",flush=True)
            time.sleep(0.05)
    nome = input("")
    while not nome.strip():
        for i in m7:
            for l in i:
                print(f"{l}",end="",flush=True)
                time.sleep(0.05)
        for i in m:
            for l in i:
                print(f"{l}",end="",flush=True)
                time.sleep(0.05)
        nome = input("")
    for i in m1:
        for l in i:
            print(f"{l}",end="",flush=True)
            time.sleep(0.05)
    nome_confirm = input("")

for i in m3:
    for l in i:
        print(f"{l}",end="",flush=True)
        time.sleep(0.05)
genero = input("")

while str(genero).lower() not in ("m","f"):
    for i in m4:
        for l in i:
            print(f"{l}",end="",flush=True)
            time.sleep(0.05)
    genero = input("")

if str(genero).lower() == "m":
    for i in m5:
        for l in i:
            print(f"{l}",end="",flush=True)
            time.sleep(0.05)
    pasta = input("")
    while not pasta.strip() or not re.fullmatch(r"[A-Za-zÀ-ÖØ-öø-ÿ ]+", pasta): 
        for i in m8:
            for l in i:
                print(f"{l}",end="",flush=True)
                time.sleep(0.05)
        for i in m9:
            for l in i:
                print(f"{l}",end="",flush=True)
                time.sleep(0.05)
        pasta = input("")
    while os.path.exists(pasta):
        for i in m10:
            for l in i:
                print(f"{l}",end="",flush=True)
                time.sleep(0.05)
        for i in m9:
            for l in i:
                print(f"{l}",end="",flush=True)
                time.sleep(0.05)
        pasta = input("")
    os.makedirs(str(pasta))
    while not os.path.exists(pasta):
        for i in m11:
            print(f"\r\t {i}", end="" ,flush=True)
            time.sleep(0.5)
    for i in m12:
        print(f"\r\t {i}", end="" ,flush=True)
        time.sleep(0.5)
    produto = input("")
    while not produto.strip():
        for i in m13:
            for l in i:
                print(f"{l}",end="",flush=True)
                time.sleep(0.05)
        produto = input("")
    
    driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()))
    driver.minimize_window()
    lista = []
    driver.get("https://www.amazon.com.br/s?k="+str(produto)+"")
    while True:
        try:
            page_1 = driver.find_elements(By.CSS_SELECTOR , "div[data-component-type='s-search-result']")
            break
        except:
            pass
    
    for elem in tqdm(page_1,desc="Processando...",unit="item"):
        titulo = elem.find_element(By.CSS_SELECTOR, "a h2 span").text
        try:
            cifrao = elem.find_element(By.CSS_SELECTOR , "span.a-price-symbol").text
        except:
            cifrao = "R$"
        try:
            real = elem.find_element(By.CSS_SELECTOR , "span.a-price-whole").text 
        except:
            real = "-"
        try:
            decimal = elem.find_element(By.CSS_SELECTOR , "span.a-price-whole").find_element(By.CSS_SELECTOR , "span.a-price-decimal").text
        except:
            decimal = "-"
        try:
            centavos = elem.find_element(By.CSS_SELECTOR , "span.a-price-fraction").text
        except:
            centavos = "-"
        try:
            avaliacao = elem.find_element(By.CSS_SELECTOR, "span.a-size-small.a-color-base").text
        except:
            avaliacao = "----"
        link = elem.find_element(By.CSS_SELECTOR , "a.a-link-normal.s-line-clamp-4.s-link-style.a-text-normal").get_attribute('href')
        valor = f"{cifrao}{real}{decimal},{centavos}"
        if str(valor) == "R$--,-":
            valor = "Não Encontrado !!"
        # print(f" {avaliacao} => {titulo}")
        lista.append({
            'Loja':'Amazon',
            'produto':titulo,
            'preco':valor,
            'avaliacao':avaliacao,
            'link':link
        }) 

    driver.get("https://lista.mercadolivre.com.br/"+str(produto)+"")
    while True:
        try:
            item = driver.find_elements(By.CSS_SELECTOR, "li.ui-search-layout__item")
            break
        except:
            pass
    for i in tqdm(item,desc="Processando...",unit="item"):
        titulo = i.find_element(By.CSS_SELECTOR , "a.poly-component__title").text
        try:
            cifrao = i.find_element(By.CSS_SELECTOR , "span.andes-money-amount__currency-symbol").text
        except:
            cifrao = "R$"
        try:
            real = i.find_element(By.CSS_SELECTOR , "span.andes-money-amount__fraction").text
        except:
            real = "--"
        try: 
            centavos = i.find_element(By.CSS_SELECTOR , "span.andes-money-amount__cents.andes-money-amount__cents--superscript-24").text
        except:
            centavos = "00"
        valor = f"{cifrao}{real},{centavos}"
        if str(valor) == "R$--,00":
            valor = "Não Disponivél"
        link = i.find_element(By.CSS_SELECTOR , "a.poly-component__title").get_attribute('href')
        try:
            avaliacao = i.find_element(By.CSS_SELECTOR , "span.poly-phrase-label").text
        except:
            avaliacao = "--"
        if str(avaliacao) == "--":
            avaliacao = "Não Disponivél"
        lista.append({
            'Loja':'Mercado Livre',
            'produto':titulo,
            'preco':valor,
            'avaliacao':avaliacao,
            'link':link
        })
        
    driver.get("https://www.americanas.com.br/s?q="+str(produto)+"")
    while True:
        try:
            items = driver.find_elements(By.CSS_SELECTOR , "div.ProductCard_productCard__MwY4X")
            break
        except:
            pass
    for i in tqdm(items,desc="Porcessando...",unit="item"):
        titulo = i.find_element(By.CSS_SELECTOR , "h3.ProductCard_productName__mwx7Y").text
        try:
            preco = i.find_element(By.CSS_SELECTOR , "p.ProductCard_productPrice__XFEqu").text
        except:
            preco = "Não Encontrado"
        try:
            avaliacao = i.find_element(By.CSS_SELECTOR , "div.avg-rating").text
        except:
            avaliacao = "Não Encontrado"
        link = i.find_element(By.CSS_SELECTOR , "a[aria-label='Link para acessar detalhes do produto']").get_attribute('href')
        lista.append({
            'Loja':'Americanas',
            'produto':titulo,
            'preco':preco,
            'avaliacao':avaliacao,
            'link':link
        })

    driver.get("https://www.magazineluiza.com.br/busca/"+str(produto)+"/")
    while True:
        try: 
            items = driver.find_elements(By.CSS_SELECTOR , "li.sc-kzkBiZ.kulBHa")
            if len(items) > 0:
                break
        except:
            pass
    for i in tqdm(items,desc="Processando...",unit="item"):
        titulo = i.find_element(By.CSS_SELECTOR , "h2.sc-cGNDeh.ecAzqg").text
        try:
            preco = i.find_element(By.CSS_SELECTOR , "p.sc-dcJsrY.hsCKLu.sc-cXPBUD.kYFKbo").text.replace("ou","")
        except:
            preco = "Não Encontrado"
        try:
            avaliacao = i.find_element(By.CSS_SELECTOR , "span.sc-jlGgGc.fxMRbe").text
        except:
            avaliacao = "Não Encontrado"
        link = i.find_element(By.CSS_SELECTOR , "a.sc-fHjqPf.eXlKzg.sc-fSGIWV.hBglmu.sc-fSGIWV.hBglmu").get_attribute('href')
        lista.append({
            'Loja':'Magazine Luiza',
            'produto':titulo,
            'preco':preco,
            'avaliacao':avaliacao,
            'link':link
        })

    driver.get("https://www.kabum.com.br/busca/"+str(produto)+"")
    while True:
        try:
            items = driver.find_elements(By.CSS_SELECTOR , "a.kVoakD")
            break
        except:
            pass
    for i in tqdm(items,desc="Processando...",unit="item"):
        titulo = i.find_element(By.CSS_SELECTOR , "span.nlmfp").text
        try:
            preco = i.find_element(By.CSS_SELECTOR , "span.sc-57f0fd6e-2.hjJfoh.priceCard").text
        except:
            preco = "Não Encontrado"
        avaliacao = "Não Disponivél"
        link = i.get_attribute('href')
        lista.append({
            'Loja':'Kabum',
            'produto':titulo,
            'preco':preco,
            'avaliacao':avaliacao,
            'link':link
        })

    driver.quit()

    ws.append(["Loja","produto","preço","avaliação","link"])
    
    for i in tqdm(lista,desc="criando seu Relatório...",unit="celula"):
        ws.append([i['Loja'],i['produto'],i['preco'],i['avaliacao'],i['link']])
    
    
    
    menores_precos = []

    for i in lista:
        valor = str(i['preco']).replace("R$","").replace(",","").replace(" ","")
        try:
            menores_precos.append(int(valor))
        except:
            continue
        
    preco_menor = min(menores_precos)

    melhores_avaliacoes = []

    for i in lista:
        try:
            melhores_avaliacoes.append(f"{float(i['avaliacao'])}")
        except:
            continue

    maior_avaliacao = max(melhores_avaliacoes)


    menores_precos = []
    for i in lista:
        if str(i['avaliacao']) == str(maior_avaliacao) or str(i['preco']).replace("R$","").replace(",","").replace(" ","") == str(preco_menor):
            menores_precos.append({
                'loja':i['Loja'],
                'produto':i['produto'],
                'preco':i['preco'],
                'avaliacao':i['avaliacao'],
                'link':i['link']
            })
    
    ultima_linha = ws.max_row # pega o maximo de linhas do arquivo excel
    ws.cell(row=ultima_linha+5 ,column=1,value=f"{str(produto).upper()} MENOR PREÇO E MAIOR AVALIAÇÃO")
    new_ultima_linha = ws.max_row
    for n,i in enumerate(menores_precos):
        ws.append([i['loja'],i['produto'],i['preco'],i['avaliacao'],i['link']])
    
    nome_do_arquivo = f"relatorio-{str(nome).replace('','_')}.xlsx"
    caminho = os.path.join(pasta,nome_do_arquivo)
    wb.save(caminho)
    
elif str(genero).lower() == "f":
    for i in m6:
        for l in i:
            print(f"{l}",end="",flush=True)
            time.sleep(0.05)
    pasta = input("")
    while not pasta.strip() or not re.fullmatch(r"[A-Za-zÀ-ÖØ-öø-ÿ ]+", pasta):
        for i in m8:
            for l in i:
                print(f"{l}",end="",flush=True)
                time.sleep(0.05)
        for i in m9:
            for l in i:
                print(f"{l}",end="",flush=True)
                time.sleep(0.05)
        pasta = input("")
    while not pasta.strip() or not re.fullmatch(r"[A-Za-zÀ-ÖØ-öø-ÿ ]+", pasta): 
        for i in m8:
            for l in i:
                print(f"{l}",end="",flush=True)
                time.sleep(0.05)
        for i in m9:
            for l in i:
                print(f"{l}",end="",flush=True)
                time.sleep(0.05)
        pasta = input("")
    while os.path.exists(pasta):
        for i in m10:
            for l in i:
                print(f"{l}",end="",flush=True)
                time.sleep(0.05)
        for i in m9:
            for l in i:
                print(f"{l}",end="",flush=True)
                time.sleep(0.05)
        pasta = input("")
    os.makedirs(str(pasta))
    while not os.path.exists(pasta):
        for i in m11:
            print(f"\r\t {i}", end="" ,flush=True)
            time.sleep(0.5)
    for i in m12:
        print(f"\r\t {i}", end="" ,flush=True)
        time.sleep(0.5)
    produto = input("")
    while not produto.strip():
        for i in m13:
            for l in i:
                print(f"{l}",end="",flush=True)
                time.sleep(0.05)
        produto = input("")
    
    driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()))
    driver.minimize_window()
    lista = []
    driver.get("https://www.amazon.com.br/s?k="+str(produto)+"")
    while True:
        try:
            page_1 = driver.find_elements(By.CSS_SELECTOR , "div[data-component-type='s-search-result']")
            break
        except:
            pass
    
    for elem in tqdm(page_1,desc="Processando...",unit="item"):
        titulo = elem.find_element(By.CSS_SELECTOR, "a h2 span").text
        try:
            cifrao = elem.find_element(By.CSS_SELECTOR , "span.a-price-symbol").text
        except:
            cifrao = "R$"
        try:
            real = elem.find_element(By.CSS_SELECTOR , "span.a-price-whole").text 
        except:
            real = "-"
        try:
            decimal = elem.find_element(By.CSS_SELECTOR , "span.a-price-whole").find_element(By.CSS_SELECTOR , "span.a-price-decimal").text
        except:
            decimal = "-"
        try:
            centavos = elem.find_element(By.CSS_SELECTOR , "span.a-price-fraction").text
        except:
            centavos = "-"
        try:
            avaliacao = elem.find_element(By.CSS_SELECTOR, "span.a-size-small.a-color-base").text
        except:
            avaliacao = "----"
        link = elem.find_element(By.CSS_SELECTOR , "a.a-link-normal.s-line-clamp-4.s-link-style.a-text-normal").get_attribute('href')
        valor = f"{cifrao}{real}{decimal},{centavos}"
        if str(valor) == "R$--,-":
            valor = "Não Encontrado !!"
        lista.append({
            'Loja':'Amazon',
            'produto':titulo,
            'preco':valor,
            'avaliacao':avaliacao,
            'link':link
        }) 

    driver.get("https://lista.mercadolivre.com.br/"+str(produto)+"")
    while True:
        try:
            item = driver.find_elements(By.CSS_SELECTOR, "li.ui-search-layout__item")
            break
        except:
            pass
    for i in tqdm(item,desc="Processando...",unit="item"):
        titulo = i.find_element(By.CSS_SELECTOR , "a.poly-component__title").text
        try:
            cifrao = i.find_element(By.CSS_SELECTOR , "span.andes-money-amount__currency-symbol").text
        except:
            cifrao = "R$"
        try:
            real = i.find_element(By.CSS_SELECTOR , "span.andes-money-amount__fraction").text
        except:
            real = "--"
        try: 
            centavos = i.find_element(By.CSS_SELECTOR , "span.andes-money-amount__cents.andes-money-amount__cents--superscript-24").text
        except:
            centavos = "00"
        valor = f"{cifrao}{real},{centavos}"
        if str(valor) == "R$--,00":
            valor = "Não Disponivél"
        link = i.find_element(By.CSS_SELECTOR , "a.poly-component__title").get_attribute('href')
        try:
            avaliacao = i.find_element(By.CSS_SELECTOR , "span.poly-phrase-label").text
        except:
            avaliacao = "--"
        if str(avaliacao) == "--":
            avaliacao = "Não Disponivél"
        lista.append({
            'Loja':'Mercado Livre',
            'produto':titulo,
            'preco':valor,
            'avaliacao':avaliacao,
            'link':link
        })
        
    driver.get("https://www.americanas.com.br/s?q="+str(produto)+"")
    while True:
        try:
            items = driver.find_elements(By.CSS_SELECTOR , "div.ProductCard_productCard__MwY4X")
            break
        except:
            pass
    for i in tqdm(items,desc="Porcessando...",unit="item"):
        titulo = i.find_element(By.CSS_SELECTOR , "h3.ProductCard_productName__mwx7Y").text
        try:
            preco = i.find_element(By.CSS_SELECTOR , "p.ProductCard_productPrice__XFEqu").text
        except:
            preco = "Não Encontrado"
        try:
            avaliacao = i.find_element(By.CSS_SELECTOR , "div.avg-rating").text
        except:
            avaliacao = "Não Encontrado"
        link = i.find_element(By.CSS_SELECTOR , "a[aria-label='Link para acessar detalhes do produto']").get_attribute('href')
        lista.append({
            'Loja':'Americanas',
            'produto':titulo,
            'preco':preco,
            'avaliacao':avaliacao,
            'link':link
        })

    driver.get("https://www.magazineluiza.com.br/busca/"+str(produto)+"/")
    while True:
        try: 
            items = driver.find_elements(By.CSS_SELECTOR , "li.sc-kzkBiZ.kulBHa")
            if len(items) > 0:
                break
        except:
            pass
    for i in tqdm(items,desc="Processando...",unit="item"):
        titulo = i.find_element(By.CSS_SELECTOR , "h2.sc-cGNDeh.ecAzqg").text
        try:
            preco = i.find_element(By.CSS_SELECTOR , "p.sc-dcJsrY.hsCKLu.sc-cXPBUD.kYFKbo").text.replace("ou","")
        except:
            preco = "Não Encontrado"
        try:
            avaliacao = i.find_element(By.CSS_SELECTOR , "span.sc-jlGgGc.fxMRbe").text
        except:
            avaliacao = "Não Encontrado"
        link = i.find_element(By.CSS_SELECTOR , "a.sc-fHjqPf.eXlKzg.sc-fSGIWV.hBglmu.sc-fSGIWV.hBglmu").get_attribute('href')
        lista.append({
            'Loja':'Magazine Luiza',
            'produto':titulo,
            'preco':preco,
            'avaliacao':avaliacao,
            'link':link
        })

    driver.get("https://www.kabum.com.br/busca/"+str(produto)+"")
    while True:
        try:
            items = driver.find_elements(By.CSS_SELECTOR , "a.kVoakD")
            break
        except:
            pass
    for i in tqdm(items,desc="Processando...",unit="item"):
        titulo = i.find_element(By.CSS_SELECTOR , "span.nlmfp").text
        try:
            preco = i.find_element(By.CSS_SELECTOR , "span.sc-57f0fd6e-2.hjJfoh.priceCard").text
        except:
            preco = "Não Encontrado"
        avaliacao = "Não Disponivél"
        link = i.get_attribute('href')
        lista.append({
            'Loja':'Kabum',
            'produto':titulo,
            'preco':preco,
            'avaliacao':avaliacao,
            'link':link
        })

    driver.quit()

    ws.append(["Loja","produto","preço","avaliação","link"])
    
    for i in tqdm(lista,desc="criando seu Relatório...",unit="celula"):
        ws.append([i['Loja'],i['produto'],i['preco'],i['avaliacao'],i['link']])
    
    for i in tqdm(lista,desc="criando seu Relatório...",unit="celula"):
        ws.append([i['Loja'],i['produto'],i['preco'],i['avaliacao'],i['link']])
    
    
    
    menores_precos = []

    for i in lista:
        valor = str(i['preco']).replace("R$","").replace(",","").replace(" ","")
        try:
            menores_precos.append(int(valor))
        except:
            continue
        
    preco_menor = min(menores_precos)

    melhores_avaliacoes = []

    for i in lista:
        try:
            melhores_avaliacoes.append(f"{float(i['avaliacao'])}")
        except:
            continue

    maior_avaliacao = max(melhores_avaliacoes)


    menores_precos = []
    for i in lista:
        if str(i['avaliacao']) == str(maior_avaliacao) or str(i['preco']).replace("R$","").replace(",","").replace(" ","") == str(preco_menor):
            menores_precos.append({
                'loja':i['Loja'],
                'produto':i['produto'],
                'preco':i['preco'],
                'avaliacao':i['avaliacao'],
                'link':i['link']
            })
    
    ultima_linha = ws.max_row # pega o maximo de linhas do arquivo excel
    ws.cell(row=ultima_linha+5 ,column=1,value=f"{str(produto).upper()} MENOR PREÇO E MAIOR AVALIAÇÃO")
    new_ultima_linha = ws.max_row
    for n,i in enumerate(menores_precos):
        ws.append([i['loja'],i['produto'],i['preco'],i['avaliacao'],i['link']])
    
    nome_do_arquivo = f"relatorio-{str(nome).replace('','_')}.xlsx"
    caminho = os.path.join(pasta,nome_do_arquivo)
    wb.save(caminho)
