from openai import OpenAI
import os
import json
import pandas as pd
import uuid
from structure_prompt import structure_prompt
import time

rang_int = 3                # 调用大模型生成的数量循环轮次
generate_count = 4          # 每次调用大模型生成数据的数量

prompt_str ="""
你是一个房地产权益净资产的数据生成小助手
需要你根据下面的例子生成说法不同的数据

权益净资产事项：工程、施工、材料类相关合同结算反索赔及审减总目标500万；
权益净资产一级分类：分期成本减少
权益净资产二级分类：动态成本夯实
权益净资产事项实现步骤：
1、持续推进现场走场、反索赔，梳理可结算单位
2、明年年计划压降100万，主要通过景观挡墙、景观、精装相关单位结算办理、非现比例支付不足扣款实现；结合项目情况，排结算计划，接收结算资料。
3、根据结算费用，梳理动态成本，释放100万
4、后年年计划压降138万，主要通过景观挡墙、景观、精装相关单位结算办理、非现比例支付不足扣款实现；结合项目情况，排结算计划，接收结算资料。
5、根据结算费用，梳理动态成本，释放138万

权益净资产事项：#X号地块景观、公区精装、智能化、门窗等配置优化490万；其他存量合同压降70万。
权益净资产一级分类：分期成本减少
权益净资产二级分类：配置调整
权益净资产事项实现步骤：
1、各未签合同已出图纸的梳理，确定图纸版本（包括门窗节能变更后图纸）；已签未完工合同的产值梳理（后续谈存量压降）；
2、景观工程图纸优化完成。
3、精装工程图纸优化完成
4、除门窗、景观、精装优化图纸外，其他未签合同图纸优化出图完成。
5、完成涉及以上优化的所有合同签订；完成已签合同存量压降的补充协议签订。



具体生成格式如下例：
{
	"qjsx":"结算反索赔及审减总目标500万（24年已经完成262万，剩余238万)",
	"qjsxfl1":"分期成本减少",
	"qjsxfl2":"动态成本夯实"
	"step1":"持续推进现场走场、反索赔，梳理可结算单位",
	"step2":"明年年计划压降100万，主要通过景观挡墙、景观、精装相关单位结算办理、非现比例支付不足扣款实现；结合项目情况，排结算计划，接收结算资料。",
	"step3":"根据结算费用，梳理动态成本，释放100万",
	"step4":"后年年计划压降138万，主要通过景观挡墙、景观、精装相关单位结算办理、非现比例支付不足扣款实现；结合项目情况，排结算计划，接收结算资料。",
	"step5":"根据结算费用，梳理动态成本，释放138万"
	
},
{
	"qjsx":"#X号地块景观、公区精装、智能化、门窗等配置优化490万；其他存量合同压降70万",
	"qjsxfl1":"分期成本减少",
	"qjsxfl2":"配置调整",
	"step1":"各未签合同已出图纸的梳理，确定图纸版本（包括门窗节能变更后图纸）；已签未完工合同的产值梳理（后续谈存量压降）；",
	"step2":"景观工程图纸优化完成",
	"step3":"精装工程图纸优化完成",
	"step4":"除门窗、景观、精装优化图纸外，其他未签合同图纸优化出图完成。",
	"step5":"完成涉及以上优化的所有合同签订；完成已签合同存量压降的补充协议签订。"
	
},

注意：
1、生成的数据可以针对示例中的事项内容及是项目实现步骤进行删减或者变换语义相近的说法，但权益净资产事项和权益净资产事项实现5个步骤要全不能有遗漏。
2、生成的金额要用XXX万元来替代，不能有数字
3、关于权益净资产一级分类和二级分类，要按示例中的内容进行区分，不能自己生成数据

请根据上面的例子生成2条数据，然后将这些数据放到{"data":[],}中

/nothink
"""

# 创建客户端实例
client = OpenAI(
    api_key="ollama",
    base_url="http://localhost:11434/v1"  # 本地模型服务地址
)

def call_local_model(prompt, model="qwen3:32b", temperature=0.9):
    """
    调用本地模型并返回结果
    :param prompt: 输入的提示文本
    :param model: 模型名称，默认为"local-model"
    :param temperature: 生成温度，控制随机性
    :return: 模型生成的文本
    """
    try:
        response = client.completions.create(
            model=model,
            prompt=prompt,
            temperature=temperature,
            max_tokens=9216
        )
        return response.choices[0].text.strip()
    except Exception as e:
        print(f"调用本地模型出错: {e}")
        return None

def save_to_excel(data, filename="output.xlsx"):
    """
    将数据保存到Excel文件
    :param data: 包含json数据的字典对象
    :param filename: 保存的文件名
    """
    # 转换数据结构
    rows = []
    for item in data['data']:
        uuid_str = generate_unique_id()# 生成唯一ID
        base_info = {
            'qjsx_id': uuid_str,  
            'qjsx': item['qjsx'],
            'qjsxfl1': item['qjsxfl1'],
            'qjsxfl2': item['qjsxfl2'],
            'equity_impact_amount': item['equity_impact_amount'],
            'item_amount': item['item_amount'],
            'plan_complete_time': item['plan_complete_time'],
            'actual_complete_time': item['actual_complete_time'],
            'work_desc': item['work_desc']
        }
        for step in ['stage1', 'stage2', 'stage3', 'stage4', 'stage5']:
            row = base_info.copy()
            row['步骤内容'] = item[step]
            row['步骤编号'] = step + '#' + uuid_str
            row['步骤计划完成时间'] = item[step + '_finish_time']
            row['步骤交付物'] = item[step + '_deliverables']
            row['步骤完成情况'] = item[step + '_break_work_desc']
            row['步骤实际完成时间'] = item[step + '_actual_finish_time']
            rows.append(row)

    # 创建DataFrame
    df_new = pd.DataFrame(rows)
    df_new = df_new[['qjsx_id','qjsx', 'qjsxfl1', 'qjsxfl2', 
    'equity_impact_amount', 'item_amount', 'plan_complete_time',
    'actual_complete_time', 'work_desc',
    '步骤编号', '步骤内容', '步骤计划完成时间', '步骤交付物', '步骤完成情况', '步骤实际完成时间']]

    # 检查文件是否存在
    if os.path.exists(filename):
        # 读取现有数据
        df_existing = pd.read_excel(filename)
        # 合并数据
        df_combined = pd.concat([df_existing, df_new], ignore_index=True)
        # 写入文件
        df_combined.to_excel(filename, index=False)
        print(f"数据已追加到 {filename}")
    else:
        # 新建文件
        df_new.to_excel(filename, index=False)
        print(f"数据已新建保存到 {filename}")

    print(f"数据已成功写入 {filename}")

def save_to_json(data):
    """
    将模型返回的文本转换为JSON格式
    :param data: 模型返回的文本
    :return: 转换后的JSON数据
    """
    try:
        if not data:
            return {"data": []}
            
        # 去除<think>标记和多余的转义符
        clean_data = data.replace('<think>', '').replace('</think>', '').strip()
        
        # 提取JSON部分
        if '```json' in clean_data:
            json_str = clean_data.split('```json\n')[-1].split('\n```')[0]
        else:
            json_str = clean_data
            
        # 修复常见JSON格式问题
        json_str = json_str.replace(',\n}', '\n}')  # 去除最后一个逗号
        json_str = json_str.replace('\t', '    ')    # 替换制表符为空格
        json_str = json_str.replace('\\"', '"')      # 处理转义引号
        
        # 验证JSON格式
        try:
            json_data = json.loads(json_str)
            return json_data
        except json.JSONDecodeError as e:
            print(f"JSON格式错误: {e}")
            # 尝试修复未闭合的字符串
            if 'Unterminated string' in str(e):
                json_str = json_str[:e.pos] + '"' + json_str[e.pos:]
                try:
                    return json.loads(json_str)
                except:
                    pass
            return {"data": []}
            
    except Exception as e:
        print(f"保存文件出错: {e}")
        return {"data": []}  # 返回空数据结构而不是None

def save_json_to_file(data, filename="output.json"):
    """
    将数据保存到JSON文件
    :param data: 要保存的数据
    :param filename: 保存的文件名
    """
    try:
        # 写入文件
        with open(filename, 'w', encoding='utf-8') as f:
            json.dump(data, f, ensure_ascii=False, indent=4)
            
        print(f"JSON数据已成功保存到 {filename}")
        return True
    except Exception as e:
        print(f"保存JSON文件出错: {e}")
        return False

def generate_unique_id():
    """
    生成全局唯一ID
    :return: 字符串形式的UUID
    """
    return str(uuid.uuid4())

if __name__ == "__main__":  
    #增加执行时长的代码
    start_time = time.time()
    # 删除output.xlsx文件
    if os.path.exists("output.xlsx"):
        os.remove("output.xlsx")
    # 示例用法 - 循环10次
    for i in range(rang_int):
        try:
            print(f"\n=== 第{i+1}次运行 ===")
            test_prompt = structure_prompt(generate_count=generate_count)
            result = call_local_model(test_prompt)
            print("模型返回结果:")
            print(result)
            result_json = save_to_json(result)
            if not result_json or 'data' not in result_json:
                print("警告: 获取到无效的JSON数据，跳过本次循环")
                continue
            print("转换json返回结果:")
            print(result_json)
            # 保存到Excel文件
            save_to_excel(result_json, filename=f"output.xlsx")
        except Exception as e:
            print(f"第{i+1}次运行时出现错误: {e}")
            continue

    end_time = time.time()
    # 计算时长转换为时分秒
    hours, rem = divmod(end_time - start_time, 3600)
    minutes, seconds = divmod(rem, 60)
    print(f"执行时间：{int(hours)}小时{int(minutes)}分钟{int(seconds)}秒")