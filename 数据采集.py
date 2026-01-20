import os
import re,json,jsonpath

import openpyxl
from jsonpath_ng import parse
from DrissionPage import Chromium
if not os.path.exists("taobao_data"):
    os.makedirs("taobao_data")

all_data = []
chrome = Chromium()

tab=chrome.latest_tab

tab.get("https://ads.taobao.com/?bc_fl_src=tbsite_ebz6aLWn&channelSrp=tbsy-daohangwk&channelAB=2")

tab.ele("#q").input("笔记本电脑\n")
tab.wait(1)
new=chrome.get_tab(url="sem")
tab.close()

new.listen.start("/h5/mtop.relationrecommend.wirelessrecommend.recommend/2.0/")
new.refresh()    #刷新页面

for _ in range(5):
    new.wait(1)
    new.ele("下一页").click(by_js=True)
page=1
for packet in new.listen.steps(timeout=3):
    data=packet.response.body
    if 'itemsArray' in data:
        result=re.findall("mtopjsonp\d+\((.*)\)",data)[0]
        json_data=json.loads(result)
        jsonpath_expr = parse('$..itemsArray[*]')
        dic_list = [match.value for match in jsonpath_expr.find(json_data)]
        if page != 1:
            dic_list=dic_list[1:]
        page+=1
        for dic in dic_list:
            # try:
            #     print(dic['title'])
            # except:
            #     continue

            title = dic.get('title',0)
            if title==0:
                continue
            title = title.replace('<span class=H>','').replace('</span>','')
            price=dic.get('price')
            price = price.replace('<span class=H>', '').replace('</span>', '')
            nick=dic.get('shopInfo',0)
            nick = nick['title']
            item_data = {
                "商品标题": title,
                "商品价格": price,
                "店铺名称": nick
            }
            all_data.append(item_data)
            print(title,price,nick)


def save_to_excel(data, file_path="taobao_data/淘宝商品数据.xlsx"):
    """存储为Excel格式（最常用的表格格式）"""
    if not data:
        print("无数据可存储到Excel")
        return
    # 创建工作簿和工作表
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "淘宝笔记本商品"

    # 写入表头
    headers = list(data[0].keys())
    ws.append(headers)

    # 写入数据
    for item in data:
        ws.append(list(item.values()))

    wb.save(file_path)
    print(f"Excel文件已保存至：{file_path}")
save_to_excel(all_data)