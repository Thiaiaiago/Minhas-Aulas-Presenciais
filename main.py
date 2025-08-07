from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
import time
import pandas as pd
import os

def acessCredentials(path):
    with open(path, "r", encoding='utf-8') as f:
        text = f.read().split('\n')
        user = text[0].split(' ')[-1]
        pwd = text[1].split(' ')[-1]
    return user, pwd

def acessSite(user, pwd): #Futuramente receber path com arquivo de credenciais
    driver = webdriver.Chrome()
    driver.get("https://portal.asav.org.br/EducaMobile/Educacional/EduAluno/EduQuadroHorarioAluno?tp=A")
    driver.find_element(By.ID, "UserName").send_keys(user) #Procura caixa de entrada de usuário e inputa credeciais de usuário
    driver.find_element(By.ID, "Password").send_keys(pwd) #Procura caixa de entrada de senha e inputa credeciais de senha
    driver.find_element(By.CSS_SELECTOR, '[value="Entrar"]').click() #Procura caixa de submissão e clica
    time.sleep(2)
    driver.find_element(By.XPATH, "//a[@href='/EducaMobile/Educacional/EduAluno/EduQuadroHorarioAluno?tp=A']").click()
    time.sleep(1)
    
    return driver
    
    
def getClassOfTheDay(driver, numDay): #Futuramente receber driver e dia da semana e retornar array do dict com as infos das aulas
    classesOfDay = []
    aula = {
        "date": "",
        "name": "",
        "inicialHour": "",
        "finalHour": ""
    }
    
    text = driver.find_element(By.ID, "dvDia_" + str(numDay)).text.split('\n')
    for i, line in enumerate(text):
        if "Turma" in line:
            aula["inicialHour"] = text[i-3]
            aula["finalHour"] = text[i-2]
            aula["name"] = text[i-1]
            aula["date"] = text[i+1].split(' ')[-1]
            classesOfDay.append(aula)   
    
    if text == ['Nenhum registro encontrado.']:
        aula["inicialHour"] = " "
        aula["finalHour"] = " "
        aula["name"] = " "
        aula["date"] = " "
        classesOfDay.append(aula) 
        
    time.sleep(1)
    return classesOfDay

def getDay(driver, numDay): #Retornar nome do dia
    text = driver.find_element(By.ID, "tdDia_" + str(numDay)).text.split('\n')
    driver.find_element(By.ID, "tdDia_" + str(numDay)).click()
    return text[0], getClassOfTheDay(driver, numDay)

with pd.ExcelWriter("aulas.xlsx") as writer:
    file = []
    for i in range(2,8):
        file = getDay(acessSite(acessCredentials("credentials.txt")[0], acessCredentials("credentials.txt")[1]),i)
        pd.DataFrame(file[1]).to_excel(writer, sheet_name=file[0], index=False)
    workbook = writer.book
    worksheet = writer.sheets[file[0]]

    # Ajustar largura das colunas
    worksheet.column_dimensions["A"].width = 10  # date
    worksheet.column_dimensions["B"].width = 40  # name
    worksheet.column_dimensions["C"].width = 15  # inicialHour
    worksheet.column_dimensions["D"].width = 15  # finalHour