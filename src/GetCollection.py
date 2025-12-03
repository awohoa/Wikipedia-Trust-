import requests
import json
import xlwt
from xlwt import Workbook
headers={"User-Agent" : "test/0.0"}
s = requests.Session()
s.headers.update({"User-Agent" : "test/0.0"})


amount = 1200
outputFileName = "test2"

# #gets the revision history and sorces count
# params = {"action" : "query", "format" : "json" , "formatversion" : 2, "meta" : "siteinfo", 
#           "generator" : "random" , "grnnamespace" : 0, "grnlimit":amount, 
#           "prop" : "revisions|extracts|contributors|extlinks|info|categories","ellimit" : "max","rvlimit" : "max", "explaintext" :1, "inprop":"url" , "rvdir":"newer",
#           "cllimit":"max"}
params = {"action" : "query", "format" : "json" , "formatversion" : 2, 
          "generator" : "random" , "grnnamespace" : 0,
          "prop" : "revisions|categories|info","rvlimit" : "max", "inprop":"url" , "rvdir":"newer",
          "cllimit":"max"}

catagories = {}
for i in range(amount):
    outp = s.get("https://en.wikipedia.org/w/api.php",params=params).json()
    url = (outp["query"]["pages"][0]["fullurl"]).replace("https://en.wikipedia.org/wiki/","")
    date = outp["query"]["pages"][0]["revisions"][0]["timestamp"].replace("-","").split("T")[0]
    query = f"https://wikimedia.org/api/rest_v1/metrics/pageviews/per-article/en.wikipedia.org/all-access/user/{url}/monthly/{date}/20251201"
    outb = s.get(query).json()
    totalviews = 0
    print("articles " + (str)(i) + "/" + (str)(amount),end="\r")
    if "items" in outb:
        for view in outb["items"]:
            totalviews += view["views"]
        if "categories" in outp["query"]["pages"][0]:
            ratio = totalviews/len(outp["query"]["pages"][0]["revisions"])
            for catagory in outp["query"]["pages"][0]["categories"]:
                if catagory["title"] in catagories:
                    catagories[catagory["title"]][0] +=ratio
                    catagories[catagory["title"]][1] +=1
                else:
                    catagories[catagory["title"]] = [(ratio) , 1]
toRemove = []
for item in catagories:
    if catagories[item][1] ==1:
        toRemove.append(item)
for item in toRemove:
    del catagories[item]
sortedcat = sorted(catagories, key=lambda x: catagories[x][0]/catagories[x][1])

wb = Workbook()


i = 0
sheet1 = wb.add_sheet('Sheet 1')
for catagory in sortedcat:
    sheet1.write(i,0,catagory.replace("Category:",""))
    sheet1.write(i,1,int(catagories[catagory][0]/catagories[catagory][1]))
    i += 1
    print(catagory + " " + (str)(int(catagories[catagory][0]/catagories[catagory][1])))
wb.save(outputFileName+'.xls')

# print("article " + outp["query"]["pages"][0]["title"])
# print("date of first revision " + (str)((outp["query"]["pages"][0]["revisions"][0]["timestamp"])))
# print("amount of revisions " + (str)(len(outp["query"]["pages"][0]["revisions"])))
# print("number of contributors " + (str)(len(outp["query"]["pages"][0]["contributors"])))
# print("number of characters in the text " + (str)(len(outp["query"]["pages"][0]["extract"])))
# if "extlinks" in outp["query"]["pages"][0]:
#     print("amount of sources " + (str)(len(outp["query"]["pages"][0]["extlinks"])))
# else:
#     print("amount of sources 0")

# print(outp["query"]["pages"][0]["extract"])


# url = (outp["query"]["pages"][0]["fullurl"]).replace("https://en.wikipedia.org/wiki/","")
# date = outp["query"]["pages"][0]["revisions"][0]["timestamp"].replace("-","").split("T")[0]
# query = f"https://wikimedia.org/api/rest_v1/metrics/pageviews/per-article/en.wikipedia.org/all-access/user/{url}/monthly/{date}/20251118"
# outb = s.get(query).json()

# totalviews = 0
# for view in outb["items"]:
#     totalviews += view["views"]
# print()
# print("ratio views/revisions " + (str)(totalviews/len(outp["query"]["pages"][0]["revisions"])))