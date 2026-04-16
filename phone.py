import bs4
import requests
import xlsxwriter

main_url = 'https://trade59.ru/'
headers = {'User-Agent':'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/147.0.0.0 Safari/537.36'}
data = [['Наименование', 'Цена', 'Ссылка', 'Картинка']]

def get_soup(url):   
    res = requests.get(url, headers) #запрос на получение данных
    return bs4.BeautifulSoup(res.text, 'html.parser')

categories_page = get_soup(main_url+'catalog.html?cid=7') #весь этот блок - путь к карточке товара
categories = categories_page.findAll('a', class_ ='cat_item_color')
for cat in categories:
    subcategories_page = get_soup(main_url+cat['href'])
    subcategories = subcategories_page.findAll('a', class_ ='cat_item_color')
    for subcat in subcategories:
        iphones_page = get_soup(main_url+subcat['href'])
        iphones = iphones_page.findAll('div', class_ = 'items-list')
        for iphone in iphones:
            title = iphone.find('a')['title'].strip()
            price = iphone.find('div', class_ = 'price').find(text=True).strip()
            url = iphone.find('a')['href'].strip()
            img = iphone.find('div', class_='image')['style'].split('url(')[1].split(')')[0].replace('/tn/', '/source/')
            data.append([title, price, main_url+url, main_url+img])

# Создаем данные для сортировки (без заголовка)
data_for_sorting = data[1:].copy()

# Функция для преобразования цены в число (удаляем пробелы и заменяем запятую)
def parse_price(price_str):
    # Удаляем пробелы, заменяем запятую на точку, оставляем только цифры и точку
    cleaned = price_str.replace(' ', '').replace('р.', '').strip()
    if ',' in cleaned:
        cleaned = cleaned.replace(',', '.')
    return float(cleaned)

# Функция для преобразования цены в число (с обработкой ошибок)
def parse_price(price_str):
    # Если цена не указана или это текст, возвращаем очень большое число (чтобы такие товары были в конце)
    if not price_str or price_str == 'Цена не указана' or 'нет в наличии' in price_str.lower():
        return float('inf')
    
    try:
        # Удаляем пробелы, заменяем запятую на точку, оставляем только цифры и точку
        cleaned = price_str.replace(' ', '').replace('р.', '').replace('₽', '').strip()
        if ',' in cleaned:
            cleaned = cleaned.replace(',', '.')
        # Удаляем всё, кроме цифр и точки
        import re
        cleaned = re.findall(r'[\d.]+', cleaned)
        if cleaned:
            return float(cleaned[0])
        else:
            return float('inf')
    except (ValueError, IndexError):
        return float('inf')

# Создаем данные для сортировки (без заголовка)
data_for_sorting = data[1:].copy()

# Сортируем по цене (по возрастанию)
# Товары с реальной ценой будут в начале, а с текстом "нет в наличии" - в конце
data_for_sorting.sort(key=lambda x: parse_price(x[1]))

# Добавляем заголовок обратно
sorted_data = [data[0]] + data_for_sorting

with xlsxwriter.Workbook('iphones.xlsx') as workbook:
    # Первый лист - оригинальные данные
    worksheet1 = workbook.add_worksheet('Без сортировки')
    
    # Настраиваем ширину колонок для первого листа
    worksheet1.set_column(0, 0, 30)  # Наименование
    worksheet1.set_column(1, 1, 15)  # Цена
    worksheet1.set_column(2, 2, 50)  # Ссылка
    worksheet1.set_column(3, 3, 50)  # Картинка
    
    for row_num, info in enumerate(data):
        worksheet1.write_row(row_num, 0, info)
    
    # Второй лист - отсортированные по цене данные
    worksheet2 = workbook.add_worksheet('Сортировка по цене')
    
    # Настраиваем ширину колонок для второго листа
    worksheet2.set_column(0, 0, 30)  # Наименование
    worksheet2.set_column(1, 1, 15)  # Цена
    worksheet2.set_column(2, 2, 50)  # Ссылка
    worksheet2.set_column(3, 3, 50)  # Картинка
    
    for row_num, info in enumerate(sorted_data):
        worksheet2.write_row(row_num, 0, info)
    
    # Добавляем форматирование для цен
    money_format = workbook.add_format({'num_format': '#,##0.00'})
    for row_num in range(1, len(sorted_data)):
        price_value = parse_price(sorted_data[row_num][1])
        if price_value != float('inf'):
            worksheet2.write_number(row_num, 1, price_value, money_format)