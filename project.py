from urllib.request import urlopen
url="https://www.w3schools.com/"
file=urlopen(url)


#print(file.read())

#pip install beautifulsoup4
from bs4 import BeautifulSoup

#sp=BeautifulSoup(file)

#print(sp.title)
#print(sp.title.string)
sp=BeautifulSoup(file,"html.parser")
for script in sp(["script","style"]):
    script.extract()

text=sp.get_text()

lines=(line.strip() for line in text.splitlines())
#for line1 in lines:
#    print(line1)

list_word1=[]
for word in lines:
    for word in lines:
        word=word.split()
        list_word1.extend(word)

#print(list_word1)
# using regular expression to remove symbols and numbers
list_word2=[]
import re
pattern=re.compile(r'(?<!\S)[A-Za-z]+(?!\S)')
for word in list_word1:
    matchObject=pattern.match(word)
    if(matchObject):
        list_word2.append(matchObject.group().lower())
print(list_word2)

ignore_list=[] #blank list
#populating ignore list from file ignore.txt
with open('ignore.txt','r') as file2:
    data=file2.readlines()
    for line in data:
        for x in line.split():
            ignore_list.append(x.lower())

list_word2.sort() #sorting the list

Dict_word={} # blank dictionary for storting words and their frequency

for word in list_word2:
    cnt=list_word2.count(word)
    Dict_word[word]=cnt

#print(Dict_word)

for word in ignore_list:
    if word in Dict_word:
        del Dict_word[word]

print('-' * 50)
# print(Dict_word)

#database coding
#starting database connection
import sqlite3
conn=sqlite3.connect('mydb.db')
print("open database successfully")

#creating a new table
conn.execute("drop table if exists word")
conn.execute('''create table if not exists WORD(word text not null,count int not null);''')
print("table created successfully")

#inserting records in table
for word,count in Dict_word.items():
    count=str(count)
    c="insert into word values('"+word+"',"+count+");"
    conn.execute(c)
conn.commit()
print("record created successfully")

cur=conn.execute("select* from word")
for row in cur:
    print(row[0],' : ',row[1])

conn.close()
#find the 10 most frequently used words
A={}
import operator
A=dict(sorted(Dict_word.items(),key=operator.itemgetter(1),reverse=True)[:10])

print(A)

import xlsxwriter
workbook = xlsxwriter.Workbook('word.xlsx')
worksheet = workbook.add_worksheet()
worksheet.set_column('A:A',30)
bold = workbook.add_format({'bold': True})
worksheet.write('A1', 'WORDS', bold)
worksheet.write('B1', 'COUNT', bold)

row = 1
col = 0

#writing the most used words in excel sheet
for word, count in A.items():
    worksheet.write(row, col,    word)
    worksheet.write(row, col + 1, count)
    row += 1

# create a new chart object.
chart = workbook.add_chart({'type': 'bar'})

#setting the axis attributes
chart.set_x_axis({
    'name': 'Frequency',
    'name_font': {'size': 14, 'bold': True},
    'num_font':  {'italic': True },
})

chart.set_y_axis({
    'name': 'Words',
    'name_font': {'size': 14, 'bold': True},
    'num_font':  {'italic': True },
})

# configure the chart. In simplest case we add one or more data series.
chart.add_series({'values': '=Sheet1!$B$2:$B$11',
                  'categories': '=Sheet1!$A$2:$A$11'})

# insert the chart into the worksheet.

worksheet.insert_chart('D2', chart)

workbook.close()




    




































