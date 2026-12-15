#!/usr/bin/env python3

# Run in py313

"""
Jeremy Goldstein
Minuteman Library Network

Script identifies Needham items that have aged out of the new book shelf and
updates the location for the regular stacks
Logs updated items to a spreadsheet that is emailed to designated staff
"""

# run in py313

from sierra_ils_utils import SierraAPI
import json
import configparser
import psycopg2
import xlsxwriter
import os
import traceback
from datetime import date
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email.mime.text import MIMEText
from email.utils import formatdate
from email import encoders


# function initializes a session using the Sierra API
def init_api():
    config = configparser.ConfigParser()
    config.read("C:\\Scripts\\Creds\\config.ini")
    """
    .ini file contains url/key/secret for the api in the following form
    [api]
    base_url = https://[local domain]/iii/sierra-api/v6
    client_key = [enter Sierra API key]
    client_secret = [enter Sierra API secret]
    """

    base_url = config["api"]["base_url"] + "/"
    # note sierra-ils-utils assumes base_url contains the trailing /, which the file I have been using did not contain so it is appended here
    client_key = config["api"]["client_key"]
    client_secret = config["api"]["client_secret"]

    # launch SierraAPI session
    sierra_api = SierraAPI(base_url, client_key, client_secret)
    sierra_api.request("GET", "info/token")

    return sierra_api


# function takes a sql query as a parameter, connects to a database and returns the results
def run_query(query):
    config = configparser.ConfigParser()
    config.read("C:\\Scripts\\Creds\\config.ini")

    try:
        conn = psycopg2.connect(config["sql"]["connection_string"])
    except psycopg2.Error as e:
        print("Unable to connect to database: " + str(e))

    # Opening a session and querying the database
    cursor = conn.cursor()
    cursor.execute(query)
    # Storing the results in a variable. We'll use it later.
    rows = cursor.fetchall()
    # close database connection
    conn.close()
    # return variable containing query results
    return rows


#convert sql query results into formatted excel file
def excel_writer(query_results,excel_file):

    #Creating the Excel file for staff
    workbook = xlsxwriter.Workbook(excel_file,{'remove_timezone': True})
    worksheet_ad = workbook.add_worksheet('Adult')
    worksheet_j = workbook.add_worksheet('Childrens')
    worksheet_ya = workbook.add_worksheet('YA')

    #Formatting our Excel worksheet
    worksheet_ad.set_landscape()
    worksheet_ad.hide_gridlines(0)
    worksheet_j.set_landscape()
    worksheet_ya.hide_gridlines(0)
    worksheet_j.set_landscape()
    worksheet_ya.hide_gridlines(0)

    # Formatting Cells
    eformat= workbook.add_format({'text_wrap': True, 'valign': 'top', 'align': 'left'})
    eformatlabel= workbook.add_format({'text_wrap': True, 'valign': 'top', 'bold': True})
    dateformat = workbook.add_format({'num_format': 'mm/dd/yyyy', 'align': 'left'})

    # Setting the column widths
    worksheet_ad.set_column(0,0,14.14)
    worksheet_ad.set_column(1,1,15.89)
    worksheet_ad.set_column(2,2,33)
    worksheet_ad.set_column(3,3,35)
    worksheet_ad.set_column(4,4,29)
    worksheet_ad.set_column(5,5,13.78)
    worksheet_ad.set_column(6,6,14)
    worksheet_j.set_column(0,0,14.14)
    worksheet_j.set_column(1,1,15.89)
    worksheet_j.set_column(2,2,33)
    worksheet_j.set_column(3,3,35)
    worksheet_j.set_column(4,4,29)
    worksheet_j.set_column(5,5,13.78)
    worksheet_j.set_column(6,6,14)
    worksheet_ya.set_column(0,0,14.14)
    worksheet_ya.set_column(1,1,15.89)
    worksheet_ya.set_column(2,2,33)
    worksheet_ya.set_column(3,3,35)
    worksheet_ya.set_column(4,4,29)
    worksheet_ya.set_column(5,5,13.78)
    worksheet_ya.set_column(6,6,14)

    # Adding column labels
    worksheet_ad.write(0,0,'Item_Number', eformatlabel)
    worksheet_ad.write(0,1,'Barcode', eformatlabel)
    worksheet_ad.write(0,2,'Call_Number', eformatlabel)
    worksheet_ad.write(0,3,'Title', eformatlabel)
    worksheet_ad.write(0,4,'Author', eformatlabel)
    worksheet_ad.write(0,5,'Created_Date', eformatlabel)
    worksheet_ad.write(0,6,'Status', eformatlabel)
    worksheet_j.write(0,0,'Item_Number', eformatlabel)
    worksheet_j.write(0,1,'Barcode', eformatlabel)
    worksheet_j.write(0,2,'Call_Number', eformatlabel)
    worksheet_j.write(0,3,'Title', eformatlabel)
    worksheet_j.write(0,4,'Author', eformatlabel)
    worksheet_j.write(0,5,'Created_Date', eformatlabel)
    worksheet_j.write(0,6,'Status', eformatlabel)
    worksheet_ya.write(0,0,'Item_Number', eformatlabel)
    worksheet_ya.write(0,1,'Barcode', eformatlabel)
    worksheet_ya.write(0,2,'Call_Number', eformatlabel)
    worksheet_ya.write(0,3,'Title', eformatlabel)
    worksheet_ya.write(0,4,'Author', eformatlabel)
    worksheet_ya.write(0,5,'Created_Date', eformatlabel)
    worksheet_ya.write(0,6,'Status', eformatlabel)

    row_ad = 1
    row_j = 1
    row_ya = 1

    for rownum, row in enumerate(query_results):
      if row[8] == 'neejn':
        worksheet_j.write(row_j,0,row[0], eformat)
        worksheet_j.write(row_j,1,row[1], eformat)
        worksheet_j.write(row_j,2,row[2], eformat)
        worksheet_j.write(row_j,3,row[3], eformat)
        worksheet_j.write(row_j,4,row[4], eformat)
        worksheet_j.write(row_j,5,row[5], dateformat)
        worksheet_j.write(row_j,6,row[6], eformat)
        row_j += 1
      elif row[8] == 'neeyn':
        worksheet_ya.write(row_ya,0,row[0], eformat)
        worksheet_ya.write(row_ya,1,row[1], eformat)
        worksheet_ya.write(row_ya,2,row[2], eformat)
        worksheet_ya.write(row_ya,3,row[3], eformat)
        worksheet_ya.write(row_ya,4,row[4], eformat)
        worksheet_ya.write(row_ya,5,row[5], dateformat)
        worksheet_ya.write(row_ya,6,row[6], eformat)
        row_ya += 1
      else:
        worksheet_ad.write(row_ad,0,row[0], eformat)
        worksheet_ad.write(row_ad,1,row[1], eformat)
        worksheet_ad.write(row_ad,2,row[2], eformat)
        worksheet_ad.write(row_ad,3,row[3], eformat)
        worksheet_ad.write(row_ad,4,row[4], eformat)
        worksheet_ad.write(row_ad,5,row[5], dateformat)
        worksheet_ad.write(row_ad,6,row[6], eformat)
        row_ad += 1

    workbook.close()

    return excel_file

# function takes a file as a parameter and attaches that file to an outgoing email
def send_email(subject, message, attachment):
    # read config file with credentials for email account
    config = configparser.ConfigParser()
    config.read("C:\\Scripts\\Creds\\config.ini")
    # read config file with recipient list for email
    config_recipient = configparser.ConfigParser()
    config_recipient.read("C:\\Scripts\\Creds\\emails.ini")

    # These are variables for the email that will be sent, taken from .ini files referenced above
    emailhost = config["email"]["host"]
    emailuser = config["email"]["user"]
    emailpass = config["email"]["pw"]
    emailport = config["email"]["port"]
    emailfrom = config["email"]["sender"]
    emailto = config_recipient["needham_denewing"]["recipients"].split()
    # plain text of email message
    emailmessage = message

    # Creating the email message
    msg = MIMEMultipart()
    msg["From"] = emailfrom
    if type(emailto) is list:
        msg["To"] = ", ".join(emailto)
    else:
        msg["To"] = emailto
    msg["Date"] = formatdate(localtime=True)
    msg["Subject"] = subject
    msg.attach(MIMEText(emailmessage))
    part = MIMEBase("application", "octet-stream")
    part.set_payload(open(attachment, "rb").read())
    encoders.encode_base64(part)
    part.add_header(
        "Content-Disposition", "attachment; filename=%s" % attachment.rsplit("/", 1)[-1]
    )
    msg.attach(part)

    # Sending the email message
    smtp = smtplib.SMTP(emailhost, emailport)
    smtp.ehlo()
    smtp.starttls()
    smtp.login(emailuser, emailpass)
    smtp.sendmail(emailfrom, emailto, msg.as_string())
    smtp.quit()

# uses items API endpoint to update location code
def mod_item(itemid, location, sierra_api):
    url = ("items/" + itemid)
    item_patch = {"location": location}
    request = sierra_api.request("Put",url, json=item_patch)
    request.raise_for_status()

# function constructs and sends outgoing email given a subject, a recipient and body text in both txt and html forms
def send_email_error(subject, message, recipient):
    # read config file with Sierra login credentials
    config = configparser.ConfigParser()
    config.read("C:\\Scripts\\Creds\\config.ini")

    # These are variables for the email that will be sent.
    # Make sure to use your own library's email server (emailhost)
    emailhost = config["email"]["host"]
    emailuser = config["email"]["user"]
    emailpass = config["email"]["pw"]
    emailport = config["email"]["port"]
    emailfrom = config["email"]["sender"]

    # Creating the email message
    msg = MIMEMultipart()
    emailmessage = message
    msg["From"] = emailfrom
    if type(recipient) is list:
        msg["To"] = ", ".join(recipient)
    else:
        msg["To"] = recipient
    msg["Date"] = formatdate(localtime=True)
    msg["Subject"] = subject
    msg.attach(MIMEText(emailmessage))

    # Sending the email message
    smtp = smtplib.SMTP(emailhost, emailport)
    # for Gmail connection used within Minuteman
    smtp.ehlo()
    smtp.starttls()
    smtp.login(emailuser, emailpass)
    smtp.sendmail(emailfrom, recipient, msg.as_string())
    smtp.quit()


def main():
    # query to identify items that are simultaneously checked out and in transit, retrieve data needed for corrections and logging
    query = """\r
      WITH bib_list AS (
        SELECT 
          l.bib_record_id

        FROM sierra_view.item_record i
        JOIN sierra_view.record_metadata rmi
          ON i.id = rmi.id
        JOIN sierra_view.bib_record_item_record_link l
          ON i.id = l.item_record_id
  
        WHERE i.location_code ~ '^nee[a-z]n'
          AND i.icode1 NOT IN ('160','166')

        GROUP BY 1
        HAVING MIN(DATE_TRUNC('MONTH', rmi.creation_date_gmt)) < (DATE_TRUNC('MONTH',CURRENT_DATE) - INTERVAL '5 months')
      )

      SELECT
        rmi.record_type_code||rmi.record_num||
          COALESCE(
            CAST(
              NULLIF(
                (
                  ( rmi.record_num % 10 ) * 2 +
                  ( rmi.record_num / 10 % 10 ) * 3 +
                  ( rmi.record_num / 100 % 10 ) * 4 +
                  ( rmi.record_num / 1000 % 10 ) * 5 +
                  ( rmi.record_num / 10000 % 10 ) * 6 +
                  ( rmi.record_num / 100000 % 10 ) * 7 +
                  ( rmi.record_num / 1000000 % 10 ) * 8 +
                  ( rmi.record_num / 10000000 ) * 9
                 ) % 11,
               10)
            AS CHAR(1)
          ),
        'x') AS item_number,
        ip.barcode,
        TRIM(REPLACE(ip.call_number,'|a','')) AS call_number,
        bp.best_title AS title,
        bp.best_author AS author,
        rmi.creation_date_gmt::DATE AS created_date,
        CASE
  	      WHEN o.id IS NOT NULL THEN 'CHECKED OUT'
	        ELSE st.name
        END AS item_status,
        rmi.record_num AS item_id,
        i.location_code
  
      FROM bib_list b
      JOIN sierra_view.bib_record_item_record_link l
        ON b.bib_record_id = l.bib_record_id
      JOIN sierra_view.item_record i
        ON l.item_record_id = i.id
      JOIN sierra_view.record_metadata rmi
        ON i.id = rmi.id
      JOIN sierra_view.item_record_property ip
        ON i.id = ip.item_record_id
      JOIN sierra_view.item_status_property_myuser st
        ON i.item_status_code = st.code
      JOIN sierra_view.bib_record_property bp
        ON l.bib_record_id = bp.bib_record_id
      LEFT JOIN sierra_view.checkout o
        ON i.id = o.item_record_id

      WHERE i.location_code ~ '^nee[a-z]n'
        AND i.icode1 NOT IN ('160','166')
    
      ORDER BY i.icode1, bp.best_author_norm, TRIM(REPLACE(ip.call_number,'|a',''))
    """
    item_list = run_query(query)

    # log results to Excel file
    excel_file =  "/Scripts/Needham Denewing/Temp Files/neeDenewing{}.xlsx".format(date.today())
    excel_file = excel_writer(item_list, excel_file)
    
    # initialize Sierra API
    sierra_api = init_api()
    # for each item in the error_query results, check it in again
    for rownum, row in enumerate(item_list):
        #stripping rightmost character from location code sent to function, should be 'n' for new
        mod_item(str(row[7]), str(row[8])[:-1], sierra_api)
    
    # send email
    email_subject = "Needham Denewed Items"
    email_message = """***This is an automated email***


The Needham Denewed Items report has been attached."""
    send_email(email_subject, email_message, excel_file)

    # delete local file
    os.remove(excel_file)


# run main function and send error email to admin of script encounters an error
if __name__ == "__main__":
    try:
        main()
    except Exception:
        # read config file with recipient list for email
        config_recipient = configparser.ConfigParser()
        config_recipient.read("C:\\Scripts\\Creds\\emails.ini")
        emailto = config_recipient["script_error"]["recipients"].split()

        # craft email subject and message containing error message details from traceback
        email_subject = "Needham Denewing script error"
        email_message = (
            "Your script failed with the following error:\n\n" + traceback.format_exc()
        )

        send_email_error(email_subject, email_message, emailto)
        raise
