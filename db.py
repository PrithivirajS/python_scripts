import mysql.connector
import smtplib
import csv
import ast
import re
import requests
import json
import time
import requests
from requests.packages.urllib3.exceptions import InsecureRequestWarning
requests.packages.urllib3.disable_warnings(InsecureRequestWarning)
from os.path import basename
from email.mime.application import MIMEApplication
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.utils import COMMASPACE, formatdate
from datetime import datetime
opdb = mysql.connector.connect(host="nandusfeed-prod-rds8-replica2.cmrjrnkixiqn.ap-south-1.rds.amazonaws.com",    # your host, usually localhost
                     user="prithvi",         # your username
                     passwd="ml3oy5bc4@#2auh",  # your password
                     db="test")    # name of the data base
opcur = opdb.cursor()
opcur1= opdb.cursor()
#csv_f= csv.reader(f)
cids = []
sapids = []
cid = []
#op = open("op.txt","w")
opcur.execute("select * from test.tbl_item_item_map order by id desc limit 1000;");
for oms in opcur.fetchall():
    print ("oms")
    cids.append('"'+oms[0]+'"'),
#     sapids.append('"'+oms[2]+'"'),
    cid.append(oms[0]),
cidsString = ",".join(cids)
#sapidsString = ",".join(sapids)
cidString = ",".join(cid)
