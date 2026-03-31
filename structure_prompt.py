import pandas as pd
import re

prompt_str ="""
你是一个房地产权益净资产的数据生成小助手
需要你根据下面的例子生成说法不同的数据，要严格按照例子中的json格式进行数据生成，不要出现错误的json标签,不要出现错误的json格式

{0}

注意事项：
1、生成的数据可以针对示例中的事项内容及事项实现步骤进行删减或者变换语义相近的说法，但权益净资产事项和权益净资产事项实现5个步骤要全不能有遗漏。
2、事项内容及事项实现步骤生成内容如果存在金额，则金额要用XXX万元来替代，不能有数字
3、关于权益净资产一级分类和二级分类，要按示例中的内容进行区分，不能自己生成数据
4、不允许出现“融创”相关字样
5、不允许出现政府机关部门（如规划局、政府/垄断部门、政府、管委会、工商局、区政府、规资局等），如需要请生成“相关部门”进行代替
6、不允许出现“项目名称”相关字样，如需要请生成“相关项目”
7、不允许出现“城市、区县等名称”相关字样，如需要请生成“相关地区”
8、不允许出现“银行名称”相关字样，如需要请生成“相关银行代替”
9、不允许出现信托相关公司名称字样，如需要请生成“相关公司代替”
10、不允许出现“房地产公司名称”相关字样，如需要请生成“相关公司代替”
11、不允许出现“房地产中介公司名称”相关字样，如需要请生成“相关公司代替”
请根据上面的例子生成{1}条数据，然后将这些数据放到{"data":[]}中

/nothink
"""

prompt_content_template = """
权益净资产事项：{0}
权益净资产一级分类：{1}
权益净资产二级分类：{2}
计划事项影响金额:{3}
计划事项金额:{4}
计划事项完成时间:{5}
权益净资产事项实际完成情况：
实际完成时间：{6}
实际完成工作内容：{7}
权益净资产事项实现步骤：
步骤1内容：{stage1}
步骤1计划完成时间：{stage1_finish_time}
步骤1计划交付物：{stage1_deliverables}
步骤1实际完成工作内容：{stage1_break_work_desc}
步骤1实际完成时间：{stage1_actual_finish_time}
步骤2内容：{stage2}
步骤2计划完成时间：{stage2_finish_time}
步骤2计划交付物：{stage2_deliverables}
步骤2实际完成工作内容：{stage2_break_work_desc}
步骤2实际完成时间：{stage2_actual_finish_time}
步骤3内容：{stage3}
步骤3计划完成时间：{stage3_finish_time}
步骤3计划交付物：{stage3_deliverables}
步骤3实际完成工作内容：{stage3_break_work_desc}
步骤3实际完成时间：{stage3_actual_finish_time}
步骤4内容：{stage4}
步骤4计划完成时间：{stage4_finish_time}
步骤4计划交付物：{stage4_deliverables}
步骤4实际完成工作内容：{stage4_break_work_desc}
步骤4实际完成时间：{stage4_actual_finish_time}
步骤5内容：{stage5}
步骤5计划完成时间：{stage5_finish_time}
步骤5计划交付物：{stage5_deliverables}
步骤5实际完成工作内容：{stage5_break_work_desc}
步骤5实际完成时间：{stage5_actual_finish_time}

具体生成格式如下例：
{
	"qjsx":"{0}",
	"qjsxfl1":"{1}",
	"qjsxfl2":"{2}",
    "equity_impact_amount":"{3}",
    "item_amount":"{4}",
    "plan_complete_time":"{5}",
    "actual_complete_time":"{6}",
    "work_desc":"{7}",
	"stage1":"{stage1}",
    "stage1_finish_time":"{stage1_finish_time}",
    "stage1_deliverables":"{stage1_deliverables}",
    "stage1_break_work_desc":"{stage1_break_work_desc}",
    "stage1_actual_finish_time":"{stage1_actual_finish_time}",
	"stage2":"{stage2}",
    "stage2_finish_time":"{stage2_finish_time}",
    "stage2_deliverables":"{stage2_deliverables}",
    "stage2_break_work_desc":"{stage2_break_work_desc}",
    "stage2_actual_finish_time":"{stage2_actual_finish_time}",
	"stage3":"{stage3}",
    "stage3_finish_time":"{stage3_finish_time}",
    "stage3_deliverables":"{stage3_deliverables}",
    "stage3_break_work_desc":"{stage3_break_work_desc}",
    "stage3_actual_finish_time":"{stage3_actual_finish_time}",
	"stage4":"{stage4}",
    "stage4_finish_time":"{stage4_finish_time}",
    "stage4_deliverables":"{stage4_deliverables}",
    "stage4_break_work_desc":"{stage4_break_work_desc}",
    "stage4_actual_finish_time":"{stage4_actual_finish_time}",
	"stage5":"{stage5}",
    "stage5_finish_time":"{stage5_finish_time}",
    "stage5_deliverables":"{stage5_deliverables}",
    "stage5_break_work_desc":"{stage5_break_work_desc}",
    "stage5_actual_finish_time":"{stage5_actual_finish_time}"
},
"""


def replace_multiple(text, replacements):
    """
    替换长字符串中的多个信息
    :param text: 原始字符串
    :param replacements: 替换字典，格式为{旧字符串:新字符串}
    :return: 替换后的字符串
    """
    pattern = re.compile("|".join(map(re.escape, replacements.keys())))
    return pattern.sub(lambda m: replacements[m.group()], text)


def read_excel_to_text(filename="test1.xlsx"):
    """
    读取Excel文件并构造指定数据结构
    :param filename: Excel文件名
    :return: 构造好的text数据
    """
    result = ""
    # 读取Excel文件，指定第二行为表头
    df = pd.read_excel(filename, header=1)
    
    # 筛选需要的列
    df = df[['t2.category_name',    # 一级分类
            't2.sub_categoryname',  # 二级分类
            't2.item_desc',         # 权益净资产事项
            't2.equity_impact_amount',# 计划事项影响金额
            't2.item_amount',        # 计划事项金额
            't2.plan_complete_time', # 计划事项完成时间
        
            't4.actual_complete_time',# 实际完成时间
            't4.work_desc',           # 实际完成工作内容

            'describe_text',        # 权益净资产事项实现步骤
            't8.deliverables',         # 权益净资产事项实现交付物
            't8.finish_time',       # 权益净资产事项实现完成时间
            't8.stage',             # 权益净资产事项实现步骤编号
            
            't9.actual_finish_time',# 权益净资产事项实际完成时间
            't9.break_work_desc'    # 权益净资产事项实际完成工作内容
            ]]            
    
    # 构造结果数据结构
    result = ""
    current_item = None
    
    for _, row in df.iterrows():
        category_name = row['t2.category_name']
        sub_categoryname = row['t2.sub_categoryname']
        item_desc = row['t2.item_desc']
        equity_impact_amount = row['t2.equity_impact_amount']
        item_amount = row['t2.item_amount']
        plan_complete_time = row['t2.plan_complete_time']
        
        # 权益净资产事项实际完成情况
        actual_complete_time = row['t4.actual_complete_time']
        work_desc = row['t4.work_desc']

        # 权益净资产事项计划实现步骤相关内容
        describe_text = row['describe_text']
        deliverables = row['t8.deliverables']
        finish_time = row['t8.finish_time']
        stage = row['t8.stage']

        # 权益净资产事项实际完成情况
        actual_finish_time = row['t9.actual_finish_time']
        break_work_desc = row['t9.break_work_desc']

        # 查看json数据格式
        #print(current_item)
        
        if current_item is None or current_item['t2.item_desc'] != item_desc:
            result = result + json_to_text(current_item) + "\n" if current_item is not None else result
            # 查看json数据格式
            # print(result)
            # 新的事项
            current_item = {
                "t2.category_name": category_name,
                "t2.sub_categoryname": sub_categoryname,
                "t2.item_desc": item_desc,
                "t2.equity_impact_amount": equity_impact_amount,
                "t2.item_amount": item_amount,
                "t2.plan_complete_time": plan_complete_time,
                "t4.actual_complete_time": actual_complete_time,
                "t4.work_desc": work_desc,
                "describe_text_list": []
            }
        
        # 添加事项明细
        current_item["describe_text_list"].append({
            "describe_text": describe_text,
            "deliverables": deliverables,
            "t8.finish_time": finish_time,
            "t8.stage":  f"stage{stage}",
            "t9.actual_finish_time": actual_finish_time,
            "t9.break_work_desc": break_work_desc
        })
    
    return result


def json_to_text(json_data):
    """
    将JSON数据转换为指定文本格式
    :param json_data: 输入的JSON数据
    :return: 格式化后的文本
    """
    dict_data = {}
    try:
        # 提取基本信息
        category_name = json_data.get("t2.category_name", "")
        sub_category = json_data.get("t2.sub_categoryname", "")
        item_desc = json_data.get("t2.item_desc", "")
        dict_data["{0}"] = item_desc
        dict_data["{1}"] = category_name
        dict_data["{2}"] = sub_category
        dict_data["{3}"] = str(json_data.get("t2.equity_impact_amount", ""))
        dict_data["{4}"] = str(json_data.get("t2.item_amount", ""))
        dict_data["{5}"] = convert_date_format(str(json_data.get("t2.plan_complete_time", "")))
        dict_data["{6}"] = convert_date_format(str(json_data.get("t4.actual_complete_time", "")))
        dict_data["{7}"] = str(json_data.get("t4.work_desc", ""))

        # 构建步骤文本
        steps = []
        for item in json_data.get("describe_text_list", []):
            text = item.get("describe_text", "")
            dict_data[f"{{{item['t8.stage']}}}"] = text
            dict_data[f"{{{item['t8.stage']+'_finish_time'}}}"] = convert_date_format(str(item.get("t8.finish_time", "")))
            dict_data[f"{{{item['t8.stage']+'_deliverables'}}}"] = str(item.get("t8.deliverables", ""))

            dict_data[f"{{{item['t8.stage']+'_actual_finish_time'}}}"] = convert_date_format(str(item.get("t9.actual_finish_time", "")))
            dict_data[f"{{{item['t8.stage']+'_break_work_desc'}}}"] = str(item.get("t9.break_work_desc", ""))
            
        
        return replace_multiple(prompt_content_template, dict_data)
    except Exception as e:
        print(f"转换JSON到文本出错: {e}")
        return None

def structure_prompt(is_final=True, generate_count=2):
    """
    生成最终的提示词
    :param is_final: 是否生成最终的提示词，默认为True，生成最终提示词，如果为False，只生成excel中数据的提示词
    :param generate_count: 生成的条数，默认为2条
    :return: 提示词
    """
    data = read_excel_to_text("test1.xlsx")
    if is_final == True:
        replacements = {
            "{0}": data,
            "{1}": str(generate_count)  # 将generate_count添加到替换字典中
        }
        final_prompt = replace_multiple(prompt_str, replacements)  # 只传2个参数
    else:
        final_prompt = data
    return final_prompt

def structure_prompt_to_file(filename="final_prompt.txt", is_final=True):
    """
    生成最终的提示词并保存到文件
    :param filename: 保存文件名
    """
    final_prompt = ""
    final_prompt = structure_prompt(is_final)
    with open(filename, "w", encoding="utf-8") as file:
        file.write(final_prompt)
    print(f"提示词已保存到 {filename}")

def convert_date_format(date_str):
    """
    将日期字符串转换为'年-月-日'格式
    :param date_str: 原始日期字符串
    :return: 格式化后的日期字符串，格式为'YYYY-M-D'
    """
    try:
        # 处理各种空值情况
        if (date_str is None or 
            pd.isna(date_str) or 
            str(date_str).strip() in ["", "None", "nan", "NaT", "NULL"]):
            return ""
            
        # 处理Excel日期数字（如44562）
        if isinstance(date_str, (int, float)):
            dt = pd.to_datetime(date_str, unit='D')
            return f"{dt.year}-{dt.month}-{dt.day}"
            
        # 处理"1/3/2025 00:00:00"格式
        if " " in date_str:
            date_part = date_str.split()[0]
            if "/" in date_part:
                month, day, year = date_part.split('/')
                return f"{year}-{int(month)}-{int(day)}"
            elif "-" in date_part:
                parts = date_part.split('-')
                if len(parts[0]) == 4:  # YYYY-MM-DD格式
                    return f"{parts[0]}-{int(parts[1])}-{int(parts[2])}"
                else:  # MM-DD-YYYY格式
                    return f"{parts[2]}-{int(parts[0])}-{int(parts[1])}"
        
        # 处理"2025-1-3"格式（直接返回）
        if "-" in date_str and len(date_str.split('-')) == 3:
            parts = date_str.split('-')
            return f"{parts[0]}-{int(parts[1])}-{int(parts[2])}"
            
        # 其他格式尝试用pandas解析
        dt = pd.to_datetime(date_str)
        return f"{dt.year}-{dt.month}-{dt.day}"
        
    except Exception as e:
        print(f"日期格式转换出错: {e}, 原始值: {date_str}")
        return ""  # 出错时也返回空字符串

if __name__ == "__main__":
    final_prompt = structure_prompt()
    # print(final_prompt)
    structure_prompt_to_file("final_prompt.txt", False)
