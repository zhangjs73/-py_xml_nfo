import os
import xml.etree.ElementTree as et
from openpyxl import Workbook,load_workbook
import datetime

directories = [r'W:\喜剧片',r'W:\科幻片',r'W:\战争片',r'W:\动画片',r'W:\韩国电影',r'W:\剧情片',\
               r'W:\日本电影',r'W:\西部片',r'W:\系列片',r'W:\音乐歌舞片',r'W:\灾难片',r'X:\动作冒险片',\
               r'U:\惊悚悬疑片',r'X:\警匪犯罪片',r'U:历史传记',r'U:\国产片',r'U:\红色系列',r'U:\台湾电影',\
               r'U:\香港电影',r'V:\韩国片',r'V:\香港片',r'V:\其他']
# directories = [r'W:\系列片']
# directories = [r'd:\download\temp']
xlsx_path = r'D:\code\python\py_xml_nfo\电影目录.xlsx'
exclude_dir = '.deletedByTMM'

# 根据指定目录查找所有后缀为.NFO的文件，生成列表
def find_nfo_files(directories):
    nfo_files = []
    for directory in directories:
        for root, dirs, files in os.walk(directory):
            # print('root:',root,end= '\n')
            # print('dirs:',dirs,end= '\n')
            # print('files:',files,end= '\n')
            if exclude_dir in dirs:
                dirs.remove(exclude_dir)
            for file in files:
                if file.endswith('.nfo'):
                    nfo_files.append(os.path.join(root, file))
                    # print('nfo列表内容：',nfo_files)
                
    return nfo_files

# 创建一个工作簿，同时创建一个工作表，按创建时间命名，同时生成表头
def creat_workbook():
    wb = Workbook(xlsx_path)
    ws = wb.create_sheet(datetime.datetime.now().strftime("%Y-%m-%d"))
    ws = wb.active
    row = ["imdb编号","电影名称","创建时间","视频容量","路径"]
    ws.append(row)
    wb.save(xlsx_path)

# 读取现有工作簿，遍历列表 nfo_files，调用read_xml，读取相关节点内容，追加到工作表中。
def append_workbook():
    wb = load_workbook(xlsx_path)
    ws = wb.active
    for i in find_nfo_files(directories):
        row = []  # 在每次循环开始时创建新的 row 列表
        read_xml(row, i)
        # print('row:',row)
        ws.append(row)
    wb.save(xlsx_path)

# 读取相应nfo文件里的相关节点内容
def read_xml(lst, nfo_file):
    tree = et.ElementTree(file=nfo_file)
    root = tree.getroot()
    lst.append(root.find('id').text)
    lst.append(root.find('original_filename').text)
    lst.append(root.find('dateadded').text)
    
    # 获取视频文件大小
    video_size = get_video_file_size(nfo_file)
    lst.append(video_size)
    
    # 添加文件路径
    file_path = os.path.dirname(nfo_file)
    lst.append(file_path)

def get_video_file_size(nfo_file):
    video_extensions = ['.mkv', '.mp4', '.avi', '.mov', '.wmv', '.flv','.ts','.DAT','.m4v','.m2ts']
    nfo_dir = os.path.dirname(nfo_file)
    nfo_filename = os.path.splitext(os.path.basename(nfo_file))[0]
    for file in os.listdir(nfo_dir):
        if (file.startswith(nfo_filename) and os.path.splitext(file)[1].lower()) in video_extensions:
            video_file = os.path.join(nfo_dir, file)
            size_bytes = os.path.getsize(video_file)
            size_gb = size_bytes / (1024 * 1024 * 1024)  # 转换为GB
            return f"{size_gb:.2f} GB"
    
    return "未找到视频文件"

if __name__ == '__main__':
    if os.path.exists(xlsx_path):
        append_workbook()
    else:
        creat_workbook()
        append_workbook()

