#!/usr/bin/env python

import os
import re
from urllib.parse import parse_qs, urlparse

import pandas
import requests
from bs4 import BeautifulSoup

base_url = "https://publicaccess.carlisle.gov.uk"


def scrape():
    dfs_ = []
    for page in range(1, 13):
        filename = search_get_html(page)
        with open(filename) as f0:
            soup = BeautifulSoup(f0, "html.parser")
        for searchresult in soup.select("li.searchresult"):
            url = searchresult.select("a.summaryLink")[0].attrs["href"]
            metainfo = searchresult.select("p.metaInfo")[0].get_text()
            m = re.search(r"Ref. No:\n\s*(\d\d\/\d\d\d\d)", metainfo)
            refno = m.group(1)
            url = base_url + url
            parsed_url = urlparse(url)
            keyval = parse_qs(parsed_url.query)["keyVal"][0]

            print(refno)
            print(url)
            print(keyval)

            dfs = []
            for subtab, tablename in {
                "summary": "simpleDetailsTable",
                "details": "applicationDetails",
                # "documents": "Documents",
            }.items():
                filename = summary_get_html(keyval, subtab)
                with open(filename) as f1:
                    soup = BeautifulSoup(f1, "html.parser")
                table = soup.select(f"table#{tablename}")[0]
                filename = "tmp4.html"
                with open(filename, "w") as f:
                    f.write(str(table))
                df = pandas.read_html(filename)
                dfs += df
            df = pandas.concat(dfs, axis=0)
            df = df.reindex()
            df = df.transpose()
            df.columns = df.iloc[0]
            df = df[1:].reset_index(drop=True)
            df = df.loc[:, ~df.columns.duplicated()].copy()
            print(df)
            dfs_ += [df]

            filename = documents_get_html(keyval)
            with open(filename) as f2:
                soup = BeautifulSoup(f2, "html.parser")
            try:
                td = soup.select("table#Documents > tr > td:nth-of-type(5)")[0]
            except IndexError:
                continue
            a = td.select("a")[0]
            url = a.attrs["href"]
            url = base_url + url
            download_pdf(url)
    df = pandas.concat(dfs_)
    df.to_excel("tmp.xlsx")


def download_pdf(url):
    cookies = {
        "JSESSIONID": "uQyeOwSoeKGoX5tkWgLoTQSWqtulkfu4rBnFENO_.carlidoxpadmz",
    }

    headers = {
        "User-Agent": "Mozilla/5.0 (X11; Linux x86_64; rv:152.0) Gecko/20100101 Firefox/152.0",
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        "Accept-Language": "en-GB,en;q=0.9",
        # 'Accept-Encoding': 'gzip, deflate, br, zstd',
        "DNT": "1",
        "Sec-GPC": "1",
        "Connection": "keep-alive",
        # 'Cookie': 'JSESSIONID=uQyeOwSoeKGoX5tkWgLoTQSWqtulkfu4rBnFENO_.carlidoxpadmz',
        "Upgrade-Insecure-Requests": "1",
        "Sec-Fetch-Dest": "document",
        "Sec-Fetch-Mode": "navigate",
        "Sec-Fetch-Site": "none",
        "Priority": "u=0, i",
        # Requests doesn't support trailers
        # 'TE': 'trailers',
    }

    response = requests.get(
        url,
        cookies=cookies,
        headers=headers,
    )

    name = os.path.basename(urlparse(url).path)
    filename = f"pdfs/{name}"
    with open(filename, "wb") as f:
        f.write(response.content)
    return filename


def documents_get_html(keyval):
    cookies = {
        "JSESSIONID": "uQyeOwSoeKGoX5tkWgLoTQSWqtulkfu4rBnFENO_.carlidoxpadmz",
    }

    headers = {
        "User-Agent": "Mozilla/5.0 (X11; Linux x86_64; rv:152.0) Gecko/20100101 Firefox/152.0",
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        "Accept-Language": "en-GB,en;q=0.9",
        # 'Accept-Encoding': 'gzip, deflate, br, zstd',
        "Content-Type": "application/x-www-form-urlencoded",
        "Origin": "https://publicaccess.carlisle.gov.uk",
        "DNT": "1",
        "Sec-GPC": "1",
        "Connection": "keep-alive",
        "Referer": "https://publicaccess.carlisle.gov.uk/online-applications/applicationDetails.do?activeTab=documents&keyVal=_CARLI_DCAPR_89956",
        # 'Cookie': 'JSESSIONID=uQyeOwSoeKGoX5tkWgLoTQSWqtulkfu4rBnFENO_.carlidoxpadmz',
        "Upgrade-Insecure-Requests": "1",
        "Sec-Fetch-Dest": "document",
        "Sec-Fetch-Mode": "navigate",
        "Sec-Fetch-Site": "same-origin",
        "Sec-Fetch-User": "?1",
        "Priority": "u=0, i",
        # Requests doesn't support trailers
        # 'TE': 'trailers',
    }

    params = {
        "activeTab": "documents",
        "keyVal": keyval,
    }

    data = {
        "org.apache.struts.taglib.html.TOKEN": "a3b4be70818ec8f049d0fc94f766c13f",
        "_csrf": "ad58f439-4a58-4be6-a333-f242c6a0a804",
        "resetFilter": "false",
        "reloadDocTypes": "false",
        "filterType": "documentType",
        "documentType": "Application Form",
        "description": "",
    }

    response = requests.post(
        "https://publicaccess.carlisle.gov.uk/online-applications/applicationDetails.do",
        params=params,
        cookies=cookies,
        headers=headers,
        data=data,
    )

    filename = "tmp/tmp2.html"
    with open(filename, "w") as f:
        f.write(response.text)
    return filename


def summary_get_html(keyval, subtab):
    cookies = {
        "JSESSIONID": "uQyeOwSoeKGoX5tkWgLoTQSWqtulkfu4rBnFENO_.carlidoxpadmz",
    }

    headers = {
        "User-Agent": "Mozilla/5.0 (X11; Linux x86_64; rv:152.0) Gecko/20100101 Firefox/152.0",
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        "Accept-Language": "en-GB,en;q=0.9",
        # 'Accept-Encoding': 'gzip, deflate, br, zstd',
        "Referer": "https://publicaccess.carlisle.gov.uk/online-applications/advancedSearchResults.do?action=firstPage",
        "DNT": "1",
        "Sec-GPC": "1",
        "Connection": "keep-alive",
        # 'Cookie': 'JSESSIONID=uQyeOwSoeKGoX5tkWgLoTQSWqtulkfu4rBnFENO_.carlidoxpadmz',
        "Upgrade-Insecure-Requests": "1",
        "Sec-Fetch-Dest": "document",
        "Sec-Fetch-Mode": "navigate",
        "Sec-Fetch-Site": "same-origin",
        "Priority": "u=0, i",
        # Requests doesn't support trailers
        # 'TE': 'trailers',
    }

    params = {
        "keyVal": keyval,
        "activeTab": subtab,
    }

    response = requests.get(
        "https://publicaccess.carlisle.gov.uk/online-applications/applicationDetails.do",
        params=params,
        cookies=cookies,
        headers=headers,
    )

    filename = "tmp/tmp1.html"
    with open(filename, "w") as f:
        f.write(response.text)
    return filename


def search_get_html(page):
    cookies = {
        "JSESSIONID": "uQyeOwSoeKGoX5tkWgLoTQSWqtulkfu4rBnFENO_.carlidoxpadmz",
    }

    headers = {
        "User-Agent": "Mozilla/5.0 (X11; Linux x86_64; rv:152.0) Gecko/20100101 Firefox/152.0",
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        "Accept-Language": "en-GB,en;q=0.9",
        # 'Accept-Encoding': 'gzip, deflate, br, zstd',
        "Referer": "https://publicaccess.carlisle.gov.uk/online-applications/search.do?action=advanced",
        "Content-Type": "application/x-www-form-urlencoded",
        "Origin": "https://publicaccess.carlisle.gov.uk",
        "DNT": "1",
        "Sec-GPC": "1",
        "Connection": "keep-alive",
        # 'Cookie': 'JSESSIONID=uQyeOwSoeKGoX5tkWgLoTQSWqtulkfu4rBnFENO_.carlidoxpadmz',
        "Upgrade-Insecure-Requests": "1",
        "Sec-Fetch-Dest": "document",
        "Sec-Fetch-Mode": "navigate",
        "Sec-Fetch-Site": "same-origin",
        "Priority": "u=0, i",
        # Requests doesn't support trailers
        # 'TE': 'trailers',
    }

    params = {
        "action": "page",
        "searchCriteria.page": str(page),
    }

    data = {
        "_csrf": "ad58f439-4a58-4be6-a333-f242c6a0a804",
        "searchCriteria.reference": "",
        "searchCriteria.planningPortalReference": "",
        "searchCriteria.alternativeReference": "",
        "searchCriteria.description": "",
        "searchCriteria.applicantName": "",
        "searchCriteria.caseType": "FUL",
        "searchCriteria.ward": "",
        "searchCriteria.parish": "",
        "searchCriteria.conservationArea": "",
        "searchCriteria.agent": "Sam Greig",
        "searchCriteria.caseStatus": "",
        "searchCriteria.caseDecision": "",
        "searchCriteria.appealStatus": "",
        "searchCriteria.appealDecision": "",
        "searchCriteria.developmentType": "",
        "caseAddressType": "Application",
        "searchCriteria.address": "",
        "date(applicationReceivedStart)": "",
        "date(applicationReceivedEnd)": "",
        "date(applicationValidatedStart)": "",
        "date(applicationValidatedEnd)": "",
        "date(applicationCommitteeStart)": "",
        "date(applicationCommitteeEnd)": "",
        "date(applicationDecisionStart)": "",
        "date(applicationDecisionEnd)": "",
        "date(appealDecisionStart)": "",
        "date(appealDecisionEnd)": "",
        "searchType": "Application",
    }

    response = requests.post(
        "https://publicaccess.carlisle.gov.uk/online-applications/advancedSearchResults.do",
        params=params,
        cookies=cookies,
        headers=headers,
        data=data,
    )

    filename = "tmp/tmp0.html"
    with open(filename, "w") as f:
        f.write(response.text)
    return filename


if __name__ == "__main__":
    scrape()
