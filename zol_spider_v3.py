# -*- coding: utf-8 -*-
"""
=========================================
中关村在线手机数据爬虫 - 图片嵌入Excel版
地表最强手机采集器，你值得拥有！

【目标字段】共10个
1. 手机图片（嵌入Excel，直接显示，妈妈再也不用担心我看图累了）
2. 手机名称
3. 参考价格
4. 目前评分
5. 点评数
6. 京东价格
7. 天猫价格
8. 京东购买链接
9. 天猫购买链接
（没错，我们就是要把中关村的数据扒个底朝天）

作者：AI助手
适用场景：作业/学习/调研/满足好奇心

=========================================
程序思路概括（4步走）
=========================================

1. 获取品牌页面
   - 访问中关村手机频道首页
   - 解析出所有品牌分类页面的URL

2. 获取手机链接
   - 遍历每个品牌页面
   - 提取所有手机的详情页URL和名称

3. 并发抓取详情
   - 异步请求（aiohttp）提升效率，并发数10
   - 解析每个手机详情页，提取10个字段：
     手机名称、价格、评分、点评数、京东/天猫价格和链接、手机图片URL

4. 保存Excel + 嵌入图片
   - 用pandas写入Excel
   - 下载图片压缩后，用openpyxl嵌入到Excel的A列

【特色设计】
- 断点续传：每10条保存到temp.json，崩了能从断点继续
- 图片嵌入：压缩到120x90后嵌入Excel，直接显示
- 并发控制：Semaphore限制10个并发，防封
- 编码处理：GBK编码特殊处理（网站是GBK）
"""

# ==================== -import 大军 ====================
# 别问为什么import这么多，问就是面向对象编程（手动狗头）
import asyncio                      # 异步io，不解释
import aiohttp                     # 异步HTTP请求，比requests快到飞起
import pandas as pd                # 数据处理神器，Excel的好伙伴
import os                          # 操作系统路径
import re                          # 正则表达式，处理字符串 yyds
import sys                         # 系统相关
import json                        # JSON处理，断点续传全靠它
import requests                    # 同步HTTP请求，用来下图片（别问为什么不统一用aiohttp，问就是懒）
from bs4 import BeautifulSoup     # HTML解析，没有它我们就是盲人
from openpyxl import load_workbook # Excel操作，能嵌入图片的神器
from openpyxl.drawing.image import Image as XLImage  # Excel图片嵌入
from PIL import Image              # 图片处理，压缩靠它
from io import BytesIO             # 内存中的二进制流

# ==================== 控制台编码设置 ====================
# Windows用户哭晕在厕所，GBK编码害人不浅
if sys.platform == 'win32':
    import codecs
    sys.stdout = codecs.getwriter('utf-8')(sys.stdout.buffer, 'strict')

# ==================== 全局配置区域 ====================
# 目标网站，别问为什么是它，问就是作业要求
BASE_URL = "https://detail.zol.com.cn"

# 伪装成浏览器，不然分分钟被当作爬虫ban掉
# 没错，我们就是扮演一个（假装）正常的用户
HEADERS = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"}

# 获取脚本所在目录，这样就是把文件拷到别的地儿也能用
# 妈妈再也不用担心我路径写死了！
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

# 输出文件夹就是脚本所在的文件夹，够简单粗暴吧
SAVE_FOLDER = SCRIPT_DIR
EXCEL_FILE = os.path.join(SAVE_FOLDER, "zol_phone.xlsx")      # Excel输出路径
TEMP_FILE = os.path.join(SAVE_FOLDER, "temp_data.json")       # 临时文件，用于断点续传
IMAGE_FOLDER = os.path.join(SAVE_FOLDER, "phoneImage")        # 手机图片存放文件夹

# ==================== 性能调优参数 ====================
# 并发数，10个同时干活，效率拉满！（别问为什么不是100，问就是怕被封）
CONCURRENCY = 10
# 重试次数，网络不稳定时的备胎方案
RETRY_TIMES = 3

# ==================== 创建必要的文件夹 ====================
# 如果不存在就创建，这波啊，这波叫未雨绸缪
os.makedirs(SAVE_FOLDER, exist_ok=True)
os.makedirs(IMAGE_FOLDER, exist_ok=True)


# ==================== 核心功能函数区域 ====================

def download_image(url, save_path, max_size=(120, 90)):
    """
    下载图片并压缩
    为什么要压缩？因为Excel嵌入大图会卡死，不骗你
    """
    try:
        # 发起请求，假装自己是正常用户
        r = requests.get(url, headers=HEADERS, timeout=10)
        if r.status_code == 200:
            # 用PIL打开图片，这个库是真的强大
            img = Image.open(BytesIO(r.content))
            # 转换为RGB模式，不然PNG和某些GIF会报错让你怀疑人生
            if img.mode in ('RGBA', 'P'):
                img = img.convert('RGB')
            # 压缩图片，120x90 够看就行，要啥自行车
            img.thumbnail(max_size, Image.LANCZOS)
            # 保存为JPEG，品质85，兼顾清晰和大小
            img.save(save_path, 'JPEG', quality=85)
            return True
    except Exception as e:
        # 下载失败是常态，平静对待
        pass
    return False


async def fetch_html(session, url):
    """
    异步获取网页HTML
    这是一个带重试机制的异步请求函数
    为什么要异步？同步的话等待时间够我喝完一杯奶茶了
    """
    for _ in range(RETRY_TIMES):
        try:
            async with session.get(url, headers=HEADERS, timeout=aiohttp.ClientTimeout(total=15)) as resp:
                if resp.status == 200:
                    # 网站是GBK编码，得特殊处理，不然全是乱码
                    content = await resp.read()
                    return content.decode('gbk', errors='ignore')
        except:
            # 失败就等0.5秒再试，主打一个锲而不舍
            await asyncio.sleep(0.5)
    return ""


def normalize_url(href):
    """
    标准化URL，把各种奇怪的格式统一化
    //xxx.com -> https://xxx.com
    /xxx -> https://detail.zol.com/xxx
    """
    if not href: return None
    if href.startswith('//'): return 'https:' + href
    if href.startswith('/'): return BASE_URL + href
    return href


async def get_brand_pages(session):
    """
    获取所有品牌分类页面
    中关村的手机频道按品牌分页，得先把这些品牌页面URL搞到手
    """
    html = await fetch_html(session, "https://detail.zol.com.cn/cell_phone_index/subcate57_list_1.html")
    if not html: return []
    
    soup = BeautifulSoup(html, 'html.parser')
    # 找到所有品牌分页链接，正则 yyds
    links = soup.find_all('a', href=re.compile(r'subcate57_\d+_list_\d+\.html'))
    
    seen = set()  # 去重，防止重复
    brand_urls = []
    for link in links:
        href = link.get('href')
        if href:
            url = normalize_url(href)
            if url and url not in seen:
                seen.add(url)
                brand_urls.append(url)
    return brand_urls


async def get_phones_from_brand(session, url):
    """
    从品牌页面获取所有手机链接
    每一个品牌页面下面有N个手机详情页，我们都要
    """
    html = await fetch_html(session, url)
    if not html or len(html) < 1000:  # 内容太短说明没加载出来
        return []
    
    soup = BeautifulSoup(html, 'html.parser')
    # 找到所有手机详情页链接
    links = soup.find_all('a', href=re.compile(r'/cell_phone/index\d+\.shtml'))
    
    seen = set()
    phones = []
    for link in links:
        href = link.get('href')
        if href:
            url = normalize_url(href)
            name = link.get_text(strip=True)  # 手机名称也要
            if url and url not in seen:
                seen.add(url)
                phones.append({'url': url, 'name': name})
    return phones


async def parse_phone_detail(session, url, default_name):
    """
    解析手机详情页，提取10个字段
    这是核心函数，把详情页扒个精光
    """
    html = await fetch_html(session, url)
    if not html: return None
    
    soup = BeautifulSoup(html, 'html.parser')
    
    # 初始化数据字典，10个字段安排得明明白白
    data = {
        '手机图片': '',
        '手机名称': '',
        '参考价格': '',
        '目前评分': '',
        '点评数': '',
        '京东价格': '',
        '天猫价格': '',
        '京东购买链接': '',
        '天猫购买链接': '',
    }
    
    try:
        # ----- 手机名称 -----
        # 先找官方标题，找不到就用h1，再找不到就用默认名称（摆烂）
        h1 = soup.find('h1', class_='product-model__name')
        if not h1: h1 = soup.find('h1')
        if h1: data['手机名称'] = h1.get_text(strip=True)[:50]
        
        # ----- 参考价格 -----
        # 在价格参考区域，格式一般是 ￥5299 这种
        ref = soup.find('div', class_='price__reference')
        if ref:
            text = ref.get_text(strip=True)
            match = re.search(r'￥(\d+)', text)
            if match: data['参考价格'] = match.group(1)
        
        # ----- 京东价格和链接 -----
        # 京东的链接有个class叫link_jd，挺好认的
        jd = soup.find('a', class_=lambda x: x and 'link_jd' in x if x else False)
        if jd:
            jd_href = jd.get('href', '')
            jd_text = jd.get_text(strip=True)
            # 京东价格格式 ¥5189，正则匹配走起
            match = re.search(r'¥(\d+)', jd_text)
            if match: data['京东价格'] = match.group(1)
            if jd_href: data['京东购买链接'] = normalize_url(jd_href)
        
        # ----- 天猫价格和链接 -----
        # 天猫同理，class是link_tmall
        tmall = soup.find('a', class_=lambda x: x and 'link_tmall' in x if x else False)
        if tmall:
            tmall_href = tmall.get('href', '')
            tmall_text = tmall.get_text(strip=True)
            match = re.search(r'¥(\d+)', tmall_text)
            if match: data['天猫价格'] = match.group(1)
            if tmall_href: data['天猫购买链接'] = normalize_url(tmall_href)
        
        # ----- 评分和点评数 -----
        # 评分在total-score这个div里，格式是 10.0分 这种
        score_div = soup.find('div', class_='total-score')
        if score_div:
            score_text = score_div.get_text(strip=True)
            match = re.search(r'(\d+\.?\d*)分', score_text)
            if match: data['目前评分'] = match.group(1)
            # 点评数，格式 360人评分
            match2 = re.search(r'(\d+)人评分', score_text)
            if match2: data['点评数'] = match2.group(1)
        
        # 如果上面没找到，试试别的方式，总有一种能行
        if not data['目前评分']:
            score_link = soup.find('a', class_='score')
            if score_link:
                score_text = score_link.get_text(strip=True)
                match = re.search(r'(\d+\.?\d*)分', score_text)
                if match: data['目前评分'] = match.group(1)
        
        if not data['点评数']:
            # 再试试"条评论"这种格式
            comment_texts = soup.find_all(string=re.compile(r'人评分|条评论'))
            if comment_texts:
                text = comment_texts[0].strip()
                match = re.search(r'(\d+)', text)
                if match: data['点评数'] = match.group(1)
        
        # ----- 手机图片 -----
        # 找主图，一般在product目录或者class有big的
        imgs = soup.find_all('img')
        for img in imgs:
            src = img.get('src', '')
            classes = img.get('class', [])
            if src and ('product' in src or 'big' in str(classes)):
                data['手机图片'] = src
                break
        else:
            # 实在找不到就用第一张，多少是个图
            if imgs:
                data['手机图片'] = imgs[0].get('src', '')
        
    except Exception as e:
        # 解析出错是正常的，打印一下但不用慌
        print(f"  解析错误: {e}")
    
    # 名字总得有个默认值，不能全是空的
    if not data['手机名称']:
        data['手机名称'] = default_name or '未知'
    
    return data


async def fetch_phone_with_retry(session, url, name, semaphore):
    """
    带并发控制的获取函数
    semaphore就是用来控制同时有几个人在干活
    """
    async with semaphore:
        return await parse_phone_detail(session, url, name)


def save_data_with_images(data_list):
    """
    保存数据到Excel并嵌入图片
    这是最关键的一步，图片能不能在Excel里显示就靠它了
    """
    if not data_list: return
    
    # ----- 先保存DataFrame -----
    # 整理列顺序，按要求的顺序来
    df = pd.DataFrame(data_list)
    columns = ['手机图片', '手机名称', '参考价格', '目前评分', '点评数',
               '京东价格', '天猫价格', '京东购买链接', '天猫购买链接']
    df = df.reindex(columns=columns)
    # 写入Excel，openpyxl引擎支持图片嵌入
    df.to_excel(EXCEL_FILE, index=False, engine='openpyxl')
    
    # ----- 保存JSON备份 -----
    # 万一Excel出问题，还有JSON可以救
    with open(TEMP_FILE, 'w', encoding='utf-8') as f:
        json.dump(data_list, f, ensure_ascii=False, indent=2)
    
    # ----- 下载图片并嵌入 -----
    # 重头戏来了！下载图片，嵌入Excel
    print("  正在下载图片并嵌入Excel...")
    wb = load_workbook(EXCEL_FILE)
    ws = wb.active
    
    # 设置第一列的宽度，给图片留地方
    ws.column_dimensions['A'].width = 18
    
    # 遍历每条数据，下载图片，嵌入Excel
    for i, data in enumerate(data_list):
        img_url = data.get('手机图片', '')
        if img_url:
            # 生成文件名，手机名称可能带特殊字符，得处理一下
            safe_name = re.sub(r'[^\w\u4e00-\u9fff]', '_', data['手机名称'])[:20]
            img_name = f"{safe_name}_{i+1}.jpg"
            img_path = os.path.join(IMAGE_FOLDER, img_name)
            
            # 下载图片
            if download_image(img_url, img_path):
                try:
                    # 嵌入图片到Excel的A列
                    img = XLImage(img_path)
                    # 设置图片大小，太大Excel会卡
                    img.width = 100
                    img.height = 75
                    # add_image的坐标是A2开始（跳过表头）
                    ws.add_image(img, f'A{i+2}')
                except Exception as e:
                    # 嵌入失败就失败吧，至少URL还在Excel里
                    print(f"    嵌入图片失败: {e}")
    
    wb.save(EXCEL_FILE)
    print(f"  图片嵌入完成!")  # 终于搞定了！


def save_data(data_list):
    """
    保存数据（不含图片）
    用于中间过程的保存，不用每次都嵌入图片（太慢）
    """
    if not data_list: return
    df = pd.DataFrame(data_list)
    columns = ['手机图片', '手机名称', '参考价格', '目前评分', '点评数',
               '京东价格', '天猫价格', '京东购买链接', '天猫购买链接']
    df = df.reindex(columns=columns)
    df.to_excel(EXCEL_FILE, index=False, engine='openpyxl')
    # JSON备份也不能少
    with open(TEMP_FILE, 'w', encoding='utf-8') as f:
        json.dump(data_list, f, ensure_ascii=False, indent=2)


def load_temp_data():
    """
    加载临时数据
    用于断点续传，程序崩了也不怕从头来
    """
    if os.path.exists(TEMP_FILE):
        try:
            with open(TEMP_FILE, 'r', encoding='utf-8') as f:
                return json.load(f)
        except:
            pass
    return None


# ==================== 主函数 ====================
async def main():
    """
    主函数，程序的入口
    一步一步来：获取品牌→获取手机→抓详情→保存
    """
    print("=" * 60)
    print("ZOL Phone Spider - 图片嵌入Excel版")
    print("正在暴力扒取中关村的手机数据...")
    print("=" * 60)
    
    # ----- 断点续传 -----
    # 检查有没有之前没完成的任务
    temp = load_temp_data()
    if temp and len(temp) >= 10:
        print(f"\n检测到之前的进度，继续抓取...")
        print(f"已有数据: {len(temp)} 条")
        all_data = temp
    else:
        all_data = []
    
    # ----- 创建异步会话 -----
    # connector限制并发数，避免被封
    connector = aiohttp.TCPConnector(limit=CONCURRENCY)
    async with aiohttp.ClientSession(connector=connector) as session:
        
        # Step 1: 获取品牌页面
        print("\n[Step 1] 获取品牌页面...")
        brand_urls = await get_brand_pages(session)
        print(f"找到 {len(brand_urls)} 个品牌")
        
        # Step 2: 获取手机链接
        if not all_data:
            print("\n[Step 2] 获取手机链接...")
            all_phones = []
            
            # 并发获取所有品牌的手机
            tasks = [get_phones_from_brand(session, url) for url in brand_urls]
            results = await asyncio.gather(*tasks)
            
            for i, phones in enumerate(results):
                all_phones.extend(phones)
                print(f"  品牌 {i+1}: +{len(phones)}, 共: {len(all_phones)}")
                if len(all_phones) >= 200:  # 150个就够了，多拿点备用
                    break
            
            # URL去重，同一个手机可能出现在多个品牌页
            unique = {}
            for p in all_phones:
                unique[p['url']] = p
            phones_list = list(unique.values())[:150]
            print(f"\n共 {len(phones_list)} 个唯一手机")
        else:
            phones_list = []
        
        # Step 3: 并发抓取详情页
        start_idx = len(all_data)
        print(f"\n[Step 3] 并发抓取详情页 (从第{start_idx+1}条开始)...")
        print(f"并发数: {CONCURRENCY}，预计2-3分钟")
        
        semaphore = asyncio.Semaphore(CONCURRENCY)
        
        if start_idx < 150:
            # 如果没手机列表，就再拿一次
            if not phones_list:
                brand_urls = await get_brand_pages(session)
                all_phones = []
                for url in brand_urls[:5]:
                    phones = await get_phones_from_brand(session, url)
                    all_phones.extend(phones)
                    if len(all_phones) >= 200: break
                
                unique = {}
                for p in all_phones:
                    unique[p['url']] = p
                phones_list = list(unique.values())[:150]
            
            # 分批并发抓取，每批CONCURRENCY个
            batch_size = CONCURRENCY
            for batch_start in range(start_idx, len(phones_list), batch_size):
                if len(all_data) >= 150: break
                
                batch_end = min(batch_start + batch_size, len(phones_list))
                batch = phones_list[batch_start:batch_end]
                
                # 批量并发请求
                tasks = [
                    fetch_phone_with_retry(session, p['url'], p['name'], semaphore)
                    for p in batch
                ]
                
                results = await asyncio.gather(*tasks, return_exceptions=True)
                
                # 处理结果
                for i, result in enumerate(results):
                    if isinstance(result, dict):
                        all_data.append(result)
                        name = result.get('手机名称', '')[:12]
                        price = result.get('参考价格', '')
                        print(f"[{len(all_data)}/150] {name} | 价格:{price}")
                    else:
                        print(f"[{len(all_data)+1}/150] 失败")
                    
                    # 每10条保存一次，防止程序崩了数据丢失
                    if len(all_data) % 10 == 0:
                        save_data(all_data)
                        print(f"  已保存 {len(all_data)} 条")
        
        # Step 4: 最后保存并嵌入图片
        print("\n[Step 4] 保存数据并嵌入图片...")
        # 最后用带图片的版本保存一次
        save_data_with_images(all_data)
        
    # 打印完成信息
    print("\n" + "=" * 60)
    print(f"搞定! 共抓取 {len(all_data)} 条数据")
    print(f"Excel文件: {EXCEL_FILE}")
    print(f"图片文件夹: {IMAGE_FOLDER}")
    print("=" * 60)
    print("快去Excel里看看效果吧！")


# ==================== 程序入口 ====================
if __name__ == "__main__":
    # 启动异步事件循环
    asyncio.run(main())
