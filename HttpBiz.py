import datetime
import os
import random
import time
import traceback

import requests
import re
import json


# 获取基金的重仓股票
def getshareCertificateList(fundcode):
    headers = {
        'Host': 'fund.10jqka.com.cn',
        'Accept': '*/*',
        'User-Agent': 'IphoneIJiJinSDK/6.77.01',
        'Accept-Language': 'zh-Hans-CN;q=1, zh-Hant-CN;q=0.9',
    }
    params = {
        'fundCode': fundcode,
    }
    idx = 0
    while idx < 10:
        try:
            response = requests.get(
                'https://fund.10jqka.com.cn/hqapi/single_fund/detail/ten_asset_info',
                params=params,
                headers=headers,
                proxies=getProxyIp()
            )
            js = response.json()
            if js['status_msg'] == 'Success':
                return js['data']
            else:
                print('getshareCertificateList', fundcode, response.text)
                # return {}
        except Exception as e:
            print('getshareCertificateList',  traceback.format_exc())
        idx += 1
        time.sleep(1)
    return {}


# 获取基金名称
def searchfundName(fundcode):
    headers = {
        'Host': 'fund.10jqka.com.cn',
        'Accept': '*/*',
        'pageName': 'ifund_details_newfund',
        'userId': '',
        'custId': '-1',
        'source': 'SDK',
        'Accept-Language': 'zh-Hans-CN;q=1, zh-Hant-CN;q=0.9',
        'token': '-1',
        'business': 'ifund',
        'sessionId': '',
        'User-Agent': 'IphoneIJiJinSDK/6.77.01',
    }
    idx = 0
    while idx < 10:
        try:
            response = requests.get(f'https://fund.10jqka.com.cn/hqapi/fund/detail/data/{fundcode}/123',
                                    headers=headers,
                                    # proxies=getProxyIp()
                                    )
            js = response.json()
            if js['status_msg'] == 'Success':
                info = {
                    '名称': js['data']['name'],
                    '涨幅': js['data'].get('rate'),
                    '净值': js['data'].get('net'),
                    '日期': js['data'].get('date'),
                }
                return info
            print('searchfundName', response.text)
        except Exception as e:
            print(e)
        idx += 1
        time.sleep(1)
    return {}


# 获取单只股票详情
def getCurrentInfo(code):
    version = 'v2'
    if code.isdigit():
        type = 'hs'
    elif code.startswith('HK'):
        type = 'hk'
    else:
        type = 'usa'
        version = 'v3'
    headers = {
        'Accept': '*/*',
        'Accept-Language': 'zh-CN,zh;q=0.9,en;q=0.8',
        'Connection': 'keep-alive',
        'If-Modified-Since': 'Sat, 16 Sep 2023 13:03:20 GMT',
        'Referer': 'http://stockpage.10jqka.com.cn/',
        'Sec-Fetch-Dest': 'script',
        'Sec-Fetch-Mode': 'no-cors',
        'Sec-Fetch-Site': 'cross-site',
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/116.0.0.0 Safari/537.36',
        'sec-ch-ua': '"Chromium";v="116", "Not)A;Brand";v="24", "Google Chrome";v="116"',
        'sec-ch-ua-mobile': '?0',
        'sec-ch-ua-platform': '"Windows"',
    }
    if type == 'hk':
        return {
            '涨幅': '',
            '资金主力净流入': '',
            '振幅': '',
            '总手': '',
            '成交额': '',
            '量比': '',
            '委比': '',
            '换手率': '',
            '内盘': '',
            '外盘': '',
        }
    idx = 0
    while idx < 10:
        try:
            response = requests.get(f'https://d.10jqka.com.cn/{version}/realhead/{type}_{code}/last.js',
                                    headers=headers,
                                    timeout=60,
                                    proxies=getProxyIp()
                                    )
            js = json.loads(
                re.findall('quotebridge_' + version + '_realhead_' + type + '_' + code + '_last\((.*?)\)',
                           response.text)[
                    0])
            ddje = getDDJE(code)
            info = {
                '涨幅': '' if js['items'].get('199112') is None or js['items'].get('199112') == '' else js['items'][
                                                                                                          '199112'] + '%',
                '资金主力净流入': '' if ddje is None else ddje,
                '振幅': '' if js['items'].get('526792') is None or js['items'].get('526792') == '' else str(
                    round(float(js['items']['526792']), 2)) + '%',
                '总手': '' if js['items'].get('13') is None or js['items'].get('13') == '' else str(
                    round(float(js['items']['13']) / 1000000, 2)),
                '成交额': '' if js['items'].get('19') is None or js['items'].get('19') == '' or js['items'].get(
                    '19') == '--' else str(
                    round(float(js['items']['19']) / 100000000, 2)),
                '量比': '' if js['items'].get('1771976') is None or js['items'].get('1771976') == '' else str(
                    round(float(js['items']['1771976']), 2)),
                '委比': '' if js['items'].get('461256') is None or js['items'].get('461256') == '' else str(
                    round(float(js['items']['461256']), 2)) + '%',
                '换手率': '' if js['items'].get('1968584') is None or js['items'].get('1968584') == '' else str(
                    round(float(js['items']['1968584']), 2)) + '%',
                '内盘': '' if js['items'].get('527198') is None or js['items'].get('527198') == '' else str(
                    round(float(js['items']['527198']) / 100, 0)),
                '外盘': '' if js['items'].get('14') is None or js['items'].get('14') == '' else str(
                    round(float(js['items']['14']) / 100, 0)),
            }
            return info
        except Exception as e:
            print('getCurrentInfo',  traceback.format_exc())
        idx += 1
        time.sleep(1)
    return {}


# 股票资金主力净流入
def getDDJE(code):
    headers = {
        'Accept': 'application/json, text/javascript, */*; q=0.01',
        'Accept-Language': 'zh-CN,zh;q=0.9,en;q=0.8',
        'Proxy-Connection': 'keep-alive',
        'Referer': f'http://stockpage.10jqka.com.cn/{code}/funds/',
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/116.0.0.0 Safari/537.36',
        'X-Requested-With': 'XMLHttpRequest',
        'hexin-v': os.getenv('TONGHUASHUN_HEXIN_V_REALTIME', 'replace-me'),
    }
    idx = 0
    while idx < 5:
        try:
            response = requests.get(
                f'http://stockpage.10jqka.com.cn/spService/{code}/Funds/lineFunds',
                headers=headers,
                timeout=2,
                proxies=getProxyIp()
            )
            js = response.json()
            ddje = js['diff']['ddje']
            return ddje
        except:
            # traceback.print_exc()
            print(traceback.format_exc())
        idx += 1
        time.sleep(1)
    return ''


# 基金估值
def getguzhi(code):
    headers = {
        'Host': 'fund.10jqka.com.cn',
        'Accept': '*/*',
        'User-Agent': 'IphoneIJiJinSDK/6.77.01',
        'Accept-Language': 'zh-Hans-CN;q=1, zh-Hant-CN;q=0.9',
    }
    params = {
        'module': 'api',
        'controller': 'index',
        'action': 'chartByTradeCode',
        'code': code,
        'start': '0930',
    }
    idx = 0
    while idx < 10:
        try:
            response = requests.get('https://fund.10jqka.com.cn/guzhi/chart/v1',
                                    params=params,
                                    proxies=getProxyIp(),
                                    headers=headers, timeout=5)
            js = response.json()
            if js['message'] == 'success':
                estimate = js['data']['estimate']
                guzhistr = estimate[len(estimate) - 1]
                guzhiArr = guzhistr.split(',')
                rate = str(round(float(guzhiArr[1]), 2))
                price = str(round(float(guzhiArr[2]), 4))
                info = {
                    '估算涨幅': '' if rate == '' else rate + '%',
                    '估算净值': price,
                }
                return info
            elif js['message'] == '没有数据':
                return {}
            # break
        except:
            print('getguzhi', traceback.format_exc())

        idx += 1
        time.sleep(1)
    return {}


# 基金落地涨幅/净值
def getLDJZ(code):
    headers = {
        'Accept': '*/*',
        'Accept-Language': 'zh-CN,zh;q=0.9,en;q=0.8',
        'Connection': 'keep-alive',
        'Referer': f'https://fund.10jqka.com.cn/{code}/historynet.html',
        'Sec-Fetch-Dest': 'empty',
        'Sec-Fetch-Mode': 'cors',
        'Sec-Fetch-Site': 'same-origin',
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/116.0.0.0 Safari/537.36',
        'hexin-v': os.getenv('TONGHUASHUN_HEXIN_V_HISTORY', 'replace-me'),
        'sec-ch-ua': '"Chromium";v="116", "Not)A;Brand";v="24", "Google Chrome";v="116"',
        'sec-ch-ua-mobile': '?0',
        'sec-ch-ua-platform': '"Windows"',
    }
    idx = 0
    while idx < 10:
        try:
            response = requests.get(f'https://fund.10jqka.com.cn/dockercache/fund/historynet/{code}',
                                    headers=headers,
                                    proxies=getProxyIp()
                                    )
            js = response.json()
            data = js['data']
            current_dt = str(datetime.datetime.now().date())
            for item in data:
                if current_dt == item['date']:
                    info = {
                        '涨幅': item.get('rate'),
                        '净值': item.get('net'),
                    }
                    return info
            # break
        except Exception as e:
            print('getLDJZ', traceback.format_exc())
        idx += 1
        time.sleep(1)
    return {}


# 获取深交所本月和上月交易日
def getDateList():
    result = {}
    current_month = datetime.datetime.now().strftime('%Y-%m')
    today = datetime.date.today()
    last_month = today.replace(day=1) - datetime.timedelta(days=1)
    last_month_month = last_month.strftime('%Y-%m')
    month_list = [current_month, last_month_month]
    for month in month_list:
        try:
            res = requests.get(f'https://www.szse.cn/api/report/exchange/onepersistenthour/monthList?month={month}')
            js = res.json()
            data = js['data']
            for item in data:
                result[item['jyrq']] = True if item['jybz'] == '1' else False
        except:
            pass

    return result


date_list = getDateList()


def isBreak():
    nowt = datetime.datetime.now()
    t1 = datetime.datetime.strptime(str(nowt.date()) + '8:00', '%Y-%m-%d%H:%M')
    today = datetime.datetime.now().strftime('%Y-%m-%d')
    yestoday = (datetime.datetime.now() - datetime.timedelta(days=1)).strftime('%Y-%m-%d')
    istoday = date_list[today]
    isyestoday = date_list[yestoday]
    if not istoday and not isyestoday:
        return True
    elif istoday and not isyestoday:
        if nowt < t1:
            return True
    elif not istoday and isyestoday:
        if nowt >= t1:
            return True
    return False


proxy_url = os.getenv('TONGHUASHUN_PROXY_PROVIDER_URL', 'http://proxy-provider.local/get-ip')


def getProxyIp():
    while True:
        try:
            res = requests.get(proxy_url)
            js = res.json()
            if js.get('code') == 0:
                ip = js['data'][0]['ip']
                port = js['data'][0]['port']
                proxyip = 'http://' + ip + ':' + str(port)
                return {
                    'http': proxyip,
                    'https': proxyip,
                }
            else:
                print('代理ip服务异常，请联系ip代理商，返回结果=>', js)
        except:
            traceback.print_exc()
        time.sleep(0.5)


if __name__ == '__main__':
    # print(searchfundName('013080'))

    # print(getshareCertificateList('013080'))
    # print(getCurrentInfo('PDD'))

    # print(getDDJE('HK0700'))
    # print(getguzhi('110022'))

    # ss = '000124'
    # print(ss.isdigit())
    # print(getLDJZ(''))
    # date_list = getDateList()
    today = datetime.datetime.now().strftime('%Y-%m-%d')
    yestoday = (datetime.datetime.now() - datetime.timedelta(days=1)).strftime('%Y-%m-%d')
    print(date_list[today], date_list[yestoday])
