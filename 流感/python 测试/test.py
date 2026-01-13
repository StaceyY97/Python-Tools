from enum import Enum
from typing import List
class Cols_FA(Enum):
    """病例报告列枚举"""
    PATIENT_NAME = '患者姓名'
    GUARDIAN_NAME = '患儿家长姓名'
    ID_NUMBER = '有效证件号'
    GENDER = '性别'
    BIRTH_DATE = '出生日期'
    AGE = '年龄'
    WORK_PLACE = '患者工作单位'
    TOWN = '乡镇街道'
    PHONE = '联系电话'
    ADDRESS = '现住详细地址'
    POPULATION_CATEGORY = '人群分类'
    CASE_CATEGORY = '病例分类'
    ONSET_DATE = '发病日期'
    DIAGNOSIS_TIME = '诊断时间'
    DISEASE_NAME = '疾病名称'
    REPORT_UNIT = '报告单位'
    REPORT_INPUT_TIME = '报告卡录入时间'
    REMARKS = '备注'
    FINDING = 'Finding'
    
    @classmethod
    def get_all_names(cls) -> List[str]:
        """获取所有列名"""
        return [column.value for column in cls]
    
    @classmethod
    def get_index(cls, column_name: str) -> int:
        """获取列索引"""
        names = cls.get_all_names()
        try:
            return names.index(column_name)+1
        except ValueError:
            return -1

class ParamKey(Enum):
    TYPE_FLU = 'type_flu'
    TYPE_HANDFEET = 'type_handfeet'
    TYPE_DIAR = 'type_diar'
    GROUP_1 = 'group_1'
    GROUP_2 = 'group_2'
    FINDING_TYPES = 'finding_types'
    FINDING_MATCH = 'finding_Match'

class Disease(Enum):
    流行性感冒 = '流行性感冒'
    手足口病 = '手足口病'
    其他感染性腹泻病 = '其他感染性腹泻病'


class Group(Enum):
    学生 = '学生'
    幼托儿童 = '幼托儿童'

class CheckType(Enum):
    ONE_DAY_THREE = '一个班级一天三例及以上'
    THREE_DAY_FIVE = '一个班级三天五例及以上'
    ONE_DAY_TWO = '一个班级一天两例及以上'

class Color(Enum):
    INITIAL = 'FFFFFF'
    ONE_DAY_THREE='FFFF00'
    THREE_DAY_FIVE = 'FFC000'
    ONE_DAY_TWO = 'FF0000'

class ReqSheets(Enum):
    FA = "FA"
    Source = "Source"
    Ledger = "Ledger"
    Database_Ledger = "Database_Ledger"
    Database_Code = "Database_Code"

class FileType(Enum):
    INITIAL = ''
    数据库 = '数据库文件'
    分析 = '分析数据文件'

A = {
    ParamKey.FINDING_TYPES: {
        1: CheckType.ONE_DAY_THREE.value,
        2: CheckType.THREE_DAY_FIVE.value,
        3: CheckType.ONE_DAY_TWO.value,
    }             
}

B = A[ParamKey.FINDING_TYPES]
print(B[1])