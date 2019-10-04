# # Packages
from bs4 import BeautifulSoup
from openpyxl import load_workbook
from urllib.request import urlopen as uReq
from datetime import datetime
import xlrd
now = datetime.now()

####
#### Processes G1 Globo Economy News
####

# Creates soup from economy website
my_url = 'https://g1.globo.com/economia/'
uClient = uReq(my_url)
page_html = uClient.read()
soup = BeautifulSoup(page_html,'html.parser') #builds soup

# Collects tags for different parts of post
econ_titles_precut = soup.find_all(class_='feed-post-link gui-color-primary gui-color-hover')
econ_summaries_precut = soup.find_all(class_='feed-post-body-resumo')
econ_links_precut = soup.find_all(class_='feed-post-link gui-color-primary gui-color-hover')
econ_datetime_precut = soup.find_all(class_='feed-post-datetime')

# Creates lists for data
econ_titles =[]
econ_summaries = []
econ_links = []
econ_datetime = []
econ_timecollected = []

# fills time collected list
for i in range(len(econ_titles_precut)):
        econ_timecollected.append(now.strftime("%m/%d/%Y %H:%M:%S"))

# Gets text from tags and adds them to respective lists
for index, post in enumerate(econ_titles_precut):
        econ_titles.append(econ_titles_precut[index].get_text())
        econ_summaries.append(econ_summaries_precut[index].get_text())
        econ_links.append(econ_links_precut[index].get('href'))
        econ_datetime.append(econ_datetime_precut[index].get_text())



# Creates and transposes matrix with data
econ_data = [econ_titles, econ_summaries, econ_links, econ_datetime, econ_timecollected]
transposed_econ_data = list(map(list,zip(*econ_data)))

####
#### Processes G1 Globo Politics News
####


# Collects tags for different parts of posts
pol_titles_precut = soup.find_all(class_='feed-post-link gui-color-primary gui-color-hover')
pol_summaries_precut = soup.find_all(class_='feed-post-body-resumo')
pol_links_precut = soup.find_all(class_='feed-post-link gui-color-primary gui-color-hover')
pol_datetime_precut = soup.find_all(class_='feed-post-datetime')

# Creates lists for different parts of data
pol_titles =[]
pol_summaries = []
pol_links = []
pol_datetime = []
pol_timecollected = []
for i in range(len(pol_titles_precut)):
        pol_timecollected.append(now.strftime("%m/%d/%Y %H:%M:%S"))

# Gets text from tags and adds them to respective lists
for index, post in enumerate(pol_titles_precut):
        pol_titles.append(pol_titles_precut[index].get_text())
        pol_summaries.append(pol_summaries_precut[index].get_text())
        pol_links.append(pol_links_precut[index].get('href'))
        pol_datetime.append(pol_datetime_precut[index].get_text())

# Creates and transposes matrix with data

pol_data = [pol_titles, pol_summaries, pol_links, pol_datetime, pol_timecollected]
transposed_pol_data = list(map(list,zip(*pol_data)))

####
#### Write data to excel sheet
####
wb = load_workbook('G:\Global\ECuevas\Brazil\G1_News.xlsx')

econ_sheet = wb.get_sheet_by_name("Economy")
for row in transposed_econ_data:
        econ_sheet.append(row)
#
# for row in econ_sheet.iter_rows():
#     for cell in row:
#         cell.alignment =  cell.alignment.copy(wrapText=True)
#
# # Wraps text in Politics
# politics_sheet = wb.get_sheet_by_name("Politics")
# for index, row in transposed_pol_data:
#         if politics_sheet.cell(column 0 ) contains transposed_pol_data[1,1]:
#             pass
#         else politics_sheet.append(row)
#
# for row in politics_sheet.iter_rows():
#     for cell in row:
#         cell.alignment =  cell.alignment.copy(wrapText=True)

wb.save('G:\Global\ECuevas\Brazil\G1_News.xlsx')
