import pandas as pd
import sqlite3
from pathlib import Path 
from MonPos import TRANFORM_DIR,TU_DIR,TU_ANS_DIR,Sql_Base_dir,max_comment_prim_date
TU_Name_ans=['УОМТР','УТМ','УТО','УЭКИП','УСП','УВП']

def tu_sbor():
    df_date=pd.read_excel(TU_DIR/'Запросы ТУ.xlsx')
    Date_max=(pd.to_datetime(max_comment_prim_date(df_date.columns),dayfirst=True)).strftime('%d.%m.%Y')
    columns_sample = [
        "Дата отчета",
        "Заказ поставщику.Номер",
        "Объект строительства.Группа",
        "Заказ поставщику.Объект строительства",
        "Обьект для отчета",
        "Контрагент",
        "№ спецификации",
        "Заказ поставщику.Дата Спецификации",
        "Заказ поставщику.Подразделение организации",
        "Заказ поставщику.Ответственный",
        "Наименоване товарного управления",
        "Заказ поставщику.Дата поступления",
        "Заказ поставщику.Срок изготовления (в днях)",
        "Заказ поставщику.Оплата",
        "Заказ поставщику.Прибыло",
        "Сметная стоимость с НДС",
        "Сумма спецификации с НДС",
        "Оплачено в рыночных ценах (с НДС)",
        "Отгружено поставщиком в ценах поставщика с НДС",
        "Поставлено поставщиком в ценах поставщика с НДС",
        "Количество по спец. ЕНСИ",
        "Количество отгружено в ед. изм. ЕНСИ",
        "Заказ поставщику.Условие поставки",
        "Срок Доставки",
        "date_avans",
        "Процент отгрузки по условиям спецификации",
        "Процент отгрузки по есцуз",
        "Расчетная дата отгрузки",
        "Процент авансирования",
        "Планируемая дата отгрузки ТУ",
        "% авансирования",
        "Вина поставщика ДА/НЕТ акт2",
        f'Комментарии ТУ Актуальные на {Date_max}',
        'Комментарии_все']


    missing=[tu for tu in TU_Name_ans
            if not ((TU_ANS_DIR / f'Запросы ТУ {tu}.xlsx').exists())]
    if missing:
        raise RuntimeError(f'Нет ответов от: {", ".join(missing)}.')

    
    
    part=[]
    for tu in TU_Name_ans:  
        df=pd.read_excel(TU_ANS_DIR/f'Запросы ТУ {tu}.xlsx')

        part.append(df)

    

 
    Answer_TU=pd.concat(part,ignore_index=True)
    Answer_TU_bool=Answer_TU[f'Комментарии ТУ Актуальные на {Date_max}'].isin(['',' ']) | Answer_TU[f'Комментарии ТУ Актуальные на {Date_max}'].isna()
    df_empty_coments=Answer_TU[Answer_TU_bool]
    df_empty_coments=df_empty_coments[['Заказ поставщику.Номер',"Наименоване товарного управления"]]
    print("Пустых комментариев: ",Answer_TU_bool.sum())
    print(df_empty_coments)
 
    print('Количество строк: ',len(Answer_TU))
    return Answer_TU[columns_sample]


if __name__ == '__main__':
    df=tu_sbor()
    df.to_excel(TU_ANS_DIR/'Ответы ТУ.xlsx', index=False)