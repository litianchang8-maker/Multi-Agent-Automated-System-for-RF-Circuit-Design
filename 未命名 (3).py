import os
import time
import json
import logging
from typing import Dict, List, Any, Optional
from dataclasses import dataclass, asdict
from enum import Enum

# 导入LangChain相关库
from langchain.llms import OpenAI
from langchain.chat_models import ChatOpenAI
from langchain.agents import AgentExecutor, create_openai_tools_agent
from langchain.tools import tool
from langchain_core.prompts import ChatPromptTemplate, MessagesPlaceholder
from langchain_core.messages import SystemMessage, HumanMessage

# 配置日志
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(name)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

# 配置OpenAI API密钥
os.environ["OPENAI_API_KEY"] = "your-api-key-here"
os.environ["OPENAI_BASE_URL"] = "https://api.openai.com/v1"  # 可替换为其他兼容接口

# =============================================================================
# 数据模型定义
# =============================================================================

@dataclass
class RFDesignSpec:
    """射频电路设计规格"""
    project_name: str
    frequency_ghz: float  # 工作频率(GHz)
    output_power_dbm: float  # 输出功率(dBm)
    power_added_efficiency: float  # 目标功率附加效率(%)
    gain_db: float  # 目标增益(dB)
    transistor_model: str  # 晶体管模型名称
    topology: str = "class_F"  # 电路拓扑: class_F, inverse_class_F, class_AB等

@dataclass
class CircuitComponent:
    """电路元件"""
    name: str
    type: str  # resistor, capacitor, inductor, transmission_line
    value: float  # 数值(欧姆, 法拉, 亨利, 长度mm)
    node1: str
    node2: str

@dataclass
class SimulationResult:
    """仿真结果"""
    s11_db: float
    s21_db: float
    output_power_dbm: float
    power_added_efficiency: float
    gain_db: float
    convergence: bool
    iteration: int

# =============================================================================
# CST仿真接口工具
# =============================================================================

class CSTInterface:
    """CST电磁仿真接口"""
    
    def __init__(self):
        self.cst = None
        self.project = None
        self.schematic = None
        
    def connect(self) -> bool:
        """连接到CST应用程序"""
        try:
            import win32com.client
            self.cst = win32com.client.Dispatch("CSTStudio.Application")
            logger.info("成功连接到CST Studio")
            return True
        except Exception as e:
            logger.error(f"连接CST失败: {e}")
            return False
    
    def create_project(self, project_name: str) -> bool:
        """创建新的CST项目"""
        try:
            self.project = self.cst.NewProject()
            self.project.SaveAs(f"{project_name}.cst")
            self.schematic = self.project.Schematic
            logger.info(f"创建项目: {project_name}")
            return True
        except Exception as e:
            logger.error(f"创建项目失败: {e}")
            return False
    
    def add_component(self, component: CircuitComponent) -> bool:
        """向原理图添加元件"""
        try:
            if component.type == "transistor":
                self.schematic.AddComponent("Transistors", component.name, component.value)
            elif component.type == "capacitor":
                self.schematic.AddComponent("Capacitors", component.name, component.value)
            elif component.type == "inductor":
                self.schematic.AddComponent("Inductors", component.name, component.value)
            elif component.type == "resistor":
                self.schematic.AddComponent("Resistors", component.name, component.value)
            elif component.type == "transmission_line":
                self.schematic.AddComponent("Transmission Lines", component.name, component.value)
            
            # 连接节点
            self.schematic.Connect(component.node1, component.node2)
            logger.info(f"添加元件: {component.name} = {component.value}")
            return True
        except Exception as e:
            logger.error(f"添加元件失败: {e}")
            return False
    
    def run_simulation(self) -> SimulationResult:
        """运行仿真并返回结果"""
        try:
            self.schematic.RunSimulation()
            
            # 提取仿真结果
            s11 = self.schematic.GetResult("S11(dB)")
            s21 = self.schematic.GetResult("S21(dB)")
            output_power = self.schematic.GetResult("OutputPower(dBm)")
            pae = self.schematic.GetResult("PowerAddedEfficiency(%)")
            gain = self.schematic.GetResult("Gain(dB)")
            
            result = SimulationResult(
                s11_db=s11,
                s21_db=s21,
                output_power_dbm=output_power,
                power_added_efficiency=pae,
                gain_db=gain,
                convergence=True,
                iteration=1
            )
            
            logger.info(f"仿真完成: PAE={pae:.1f}%, Pout={output_power:.1f}dBm")
            return result
        except Exception as e:
            logger.error(f"仿真失败: {e}")
            return SimulationResult(0, 0, 0, 0, 0, False, 0)
    
    def close(self):
        """关闭CST连接"""
        if self.cst:
            self.cst.Quit()
            logger.info("关闭CST连接")

# =============================================================================
# 工具定义
# =============================================================================

@tool
def parse_design_requirements(requirements: str) -> Dict[str, Any]:
    """
    解析用户输入的射频电路设计需求，提取关键技术指标
    
    Args:
        requirements: 用户输入的自然语言设计需求
        
    Returns:
        解析后的设计规格字典
    """
    llm = ChatOpenAI(model="gpt-4", temperature=0)
    
    prompt = f"""
    请解析以下射频电路设计需求，提取关键技术指标并以JSON格式输出：
    
    设计需求：{requirements}
    
    请提取以下字段：
    - project_name: 项目名称
    - frequency_ghz: 工作频率(GHz)，浮点数
    - output_power_dbm: 输出功率(dBm)，浮点数
    - power_added_efficiency: 目标功率附加效率(%)，浮点数
    - gain_db: 目标增益(dB)，浮点数
    - transistor_model: 晶体管模型名称
    - topology: 电路拓扑(class_F, inverse_class_F, class_AB等)
    
    如果某个字段未明确说明，请给出合理的默认值。
    """
    
    response = llm.invoke(prompt)
    try:
        return json.loads(response.content)
    except:
        return {
            "project_name": "RF_Amplifier_Design",
            "frequency_ghz": 2.4,
            "output_power_dbm": 40,
            "power_added_efficiency": 60,
            "gain_db": 15,
            "transistor_model": "CGH40010F",
            "topology": "class_F"
        }

@tool
def generate_initial_circuit(spec_json: str) -> List[Dict[str, Any]]:
    """
    根据设计规格生成初始电路原理图
    
    Args:
        spec_json: JSON格式的设计规格
        
    Returns:
        电路元件列表
    """
    spec = RFDesignSpec(**json.loads(spec_json))
    llm = ChatOpenAI(model="gpt-4", temperature=0.2)
    
    prompt = f"""
    请根据以下射频功率放大器设计规格，生成初始电路原理图的元件列表：
    
    设计规格：
    - 工作频率：{spec.frequency_ghz} GHz
    - 输出功率：{spec.output_power_dbm} dBm
    - 目标PAE：{spec.power_added_efficiency} %
    - 目标增益：{spec.gain_db} dB
    - 晶体管：{spec.transistor_model}
    - 电路拓扑：{spec.topology}
    
    请生成包含以下部分的元件列表：
    1. 输入匹配网络
    2. 栅极偏置电路
    3. 晶体管
    4. 漏极偏置电路
    5. 输出匹配网络(包含谐波控制网络)
    
    每个元件包含：name, type, value, node1, node2
    
    请以JSON数组格式输出。
    """
    
    response = llm.invoke(prompt)
    try:
        return json.loads(response.content)
    except:
        # 返回默认的F类功放电路
        return [
            {"name": "C1", "type": "capacitor", "value": 10e-12, "node1": "IN", "node2": "GATE"},
            {"name": "L1", "type": "inductor", "value": 1e-9, "node1": "GATE", "node2": "VGG"},
            {"name": "R1", "type": "resistor", "value": 100, "node1": "VGG", "node2": "GND"},
            {"name": "Q1", "type": "transistor", "value": spec.transistor_model, "node1": "GATE", "node2": "DRAIN"},
            {"name": "L2", "type": "inductor", "value": 2e-9, "node1": "DRAIN", "node2": "VDD"},
            {"name": "C2", "type": "capacitor", "value": 100e-12, "node1": "VDD", "node2": "GND"},
            {"name": "TL1", "type": "transmission_line", "value": 15.2, "node1": "DRAIN", "node2": "OUT"},
            {"name": "C3", "type": "capacitor", "value": 22e-12, "node1": "OUT", "node2": "LOAD"}
        ]

@tool
def optimize_circuit_parameters(components_json: str, result_json: str, spec_json: str) -> List[Dict[str, Any]]:
    """
    根据仿真结果优化电路参数
    
    Args:
        components_json: JSON格式的当前电路元件列表
        result_json: JSON格式的仿真结果
        spec_json: JSON格式的设计规格
        
    Returns:
        优化后的电路元件列表
    """
    components = json.loads(components_json)
    result = SimulationResult(**json.loads(result_json))
    spec = RFDesignSpec(**json.loads(spec_json))
    
    llm = ChatOpenAI(model="gpt-4", temperature=0.2)
    
    prompt = f"""
    请根据以下仿真结果和设计规格，优化射频功率放大器的电路参数：
    
    设计规格：
    - 目标输出功率：{spec.output_power_dbm} dBm
    - 目标PAE：{spec.power_added_efficiency} %
    - 目标增益：{spec.gain_db} dB
    
    当前仿真结果：
    - 实际输出功率：{result.output_power_dbm} dBm
    - 实际PAE：{result.power_added_efficiency} %
    - 实际增益：{result.gain_db} dB
    - S11：{result.s11_db} dB
    - S21：{result.s21_db} dB
    
    当前电路元件：
    {json.dumps(components, indent=2)}
    
    请分析性能差距的原因，并调整元件参数以接近设计目标。
    重点优化匹配网络和偏置电路的参数。
    
    请以JSON数组格式输出优化后的元件列表。
    """
    
    response = llm.invoke(prompt)
    try:
        return json.loads(response.content)
    except:
        # 简单的参数调整逻辑
        for comp in components:
            if comp["type"] == "transmission_line":
                comp["value"] *= 0.95  # 微调传输线长度
            elif comp["type"] == "capacitor" and "matching" in comp["name"].lower():
                comp["value"] *= 1.05  # 微调匹配电容
        
        return components

@tool
def generate_technical_report(spec_json: str, results_history: str, final_components: str) -> str:
    """
    生成完整的技术设计报告
    
    Args:
        spec_json: JSON格式的设计规格
        results_history: JSON格式的仿真结果历史
        final_components: JSON格式的最终电路元件列表
        
    Returns:
        技术报告内容
    """
    spec = RFDesignSpec(**json.loads(spec_json))
    results = [SimulationResult(**r) for r in json.loads(results_history)]
    components = json.loads(final_components)
    
    llm = ChatOpenAI(model="gpt-4", temperature=0.3)
    
    prompt = f"""
    请生成一份专业的射频功率放大器设计技术报告，包含以下内容：
    
    1. 项目概述
    2. 设计规格
    3. 电路拓扑选择
    4. 设计过程与迭代优化
    5. 最终电路原理图
    6. 仿真结果分析
    7. 结论与展望
    
    设计规格：
    {json.dumps(asdict(spec), indent=2)}
    
    仿真结果历史：
    {json.dumps([asdict(r) for r in results], indent=2)}
    
    最终电路元件：
    {json.dumps(components, indent=2)}
    
    请使用专业的技术语言，确保报告内容准确、完整、逻辑清晰。
    """
    
    response = llm.invoke(prompt)
    return response.content

# =============================================================================
# Agent定义
# =============================================================================

class AgentType(Enum):
    REQUIREMENT_PARSER = "requirement_parser"
    CIRCUIT_GENERATOR = "circuit_generator"
    SIMULATION_OPTIMIZER = "simulation_optimizer"
    REPORT_GENERATOR = "report_generator"

class RFDesignMultiAgentSystem:
    """射频电路设计多Agent系统"""
    
    def __init__(self):
        self.llm = ChatOpenAI(model="gpt-4", temperature=0)
        self.cst_interface = CSTInterface()
        self.design_spec: Optional[RFDesignSpec] = None
        self.current_components: List[CircuitComponent] = []
        self.results_history: List[SimulationResult] = []
        self.max_iterations = 10
        
    def create_agent(self, agent_type: AgentType) -> AgentExecutor:
        """创建指定类型的Agent"""
        
        if agent_type == AgentType.REQUIREMENT_PARSER:
            tools = [parse_design_requirements]
            system_prompt = """
            你是一个专业的射频电路设计需求解析专家。
            你的任务是准确理解用户的设计需求，提取关键技术指标，
            并将其转换为标准化的设计规格。
            请确保所有参数都有合理的取值，对于未明确说明的参数，
            请根据行业标准和常见实践给出默认值。
            """
            
        elif agent_type == AgentType.CIRCUIT_GENERATOR:
            tools = [generate_initial_circuit]
            system_prompt = """
            你是一个资深的射频电路设计工程师。
            你的任务是根据设计规格生成高质量的初始电路原理图。
            请考虑电路拓扑的合理性、元件参数的准确性以及可实现性。
            特别关注匹配网络和偏置电路的设计，确保电路能够稳定工作。
            """
            
        elif agent_type == AgentType.SIMULATION_OPTIMIZER:
            tools = [optimize_circuit_parameters]
            system_prompt = """
            你是一个射频电路仿真优化专家。
            你的任务是根据仿真结果分析电路性能，并调整元件参数以达到设计目标。
            请使用系统的方法进行参数优化，避免盲目调整。
            重点关注输出功率、效率和增益这三个关键指标。
            """
            
        elif agent_type == AgentType.REPORT_GENERATOR:
            tools = [generate_technical_report]
            system_prompt = """
            你是一个技术文档写作专家。
            你的任务是生成专业、完整、清晰的射频电路设计技术报告。
            请确保报告内容准确、逻辑严谨、格式规范。
            包含所有必要的设计信息和仿真结果分析。
            """
        
        prompt = ChatPromptTemplate.from_messages([
            SystemMessage(content=system_prompt),
            MessagesPlaceholder(variable_name="chat_history", optional=True),
            HumanMessage(content="{input}"),
            MessagesPlaceholder(variable_name="agent_scratchpad"),
        ])
        
        agent = create_openai_tools_agent(self.llm, tools, prompt)
        return AgentExecutor(agent=agent, tools=tools, verbose=True)
    
    def run_design_flow(self, user_requirements: str) -> str:
        """运行完整的设计流程"""
        
        logger.info("开始射频电路自动化设计流程")
        
        # 步骤1: 解析设计需求
        logger.info("步骤1: 解析设计需求")
        parser_agent = self.create_agent(AgentType.REQUIREMENT_PARSER)
        parser_result = parser_agent.invoke({"input": user_requirements})
        spec_dict = json.loads(parser_result["output"])
        self.design_spec = RFDesignSpec(**spec_dict)
        logger.info(f"设计规格解析完成: {self.design_spec}")
        
        # 步骤2: 生成初始电路
        logger.info("步骤2: 生成初始电路")
        generator_agent = self.create_agent(AgentType.CIRCUIT_GENERATOR)
        generator_result = generator_agent.invoke({
            "input": f"请根据以下设计规格生成初始电路: {json.dumps(asdict(self.design_spec))}"
        })
        components_dict = json.loads(generator_result["output"])
        self.current_components = [CircuitComponent(**c) for c in components_dict]
        logger.info(f"初始电路生成完成，共{len(self.current_components)}个元件")
        
        # 步骤3: 连接CST并运行仿真优化
        logger.info("步骤3: 连接CST并运行仿真优化")
        if not self.cst_interface.connect():
            return "无法连接到CST Studio，请确保CST已安装并运行"
        
        if not self.cst_interface.create_project(self.design_spec.project_name):
            self.cst_interface.close()
            return "创建CST项目失败"
        
        # 添加初始元件
        for comp in self.current_components:
            self.cst_interface.add_component(comp)
        
        # 迭代优化
        optimizer_agent = self.create_agent(AgentType.SIMULATION_OPTIMIZER)
        
        for iteration in range(self.max_iterations):
            logger.info(f"迭代 {iteration+1}/{self.max_iterations}")
            
            # 运行仿真
            result = self.cst_interface.run_simulation()
            result.iteration = iteration + 1
            self.results_history.append(result)
            
            # 检查是否达到设计目标
            if (result.power_added_efficiency >= self.design_spec.power_added_efficiency and
                result.output_power_dbm >= self.design_spec.output_power_dbm and
                result.gain_db >= self.design_spec.gain_db):
                logger.info("设计目标已达成，停止优化")
                break
            
            # 优化电路参数
            optimizer_result = optimizer_agent.invoke({
                "input": f"""
                请根据以下信息优化电路参数：
                设计规格: {json.dumps(asdict(self.design_spec))}
                当前仿真结果: {json.dumps(asdict(result))}
                当前电路元件: {json.dumps([asdict(c) for c in self.current_components])}
                """
            })
            
            optimized_components_dict = json.loads(optimizer_result["output"])
            self.current_components = [CircuitComponent(**c) for c in optimized_components_dict]
            
            # 更新CST中的元件参数
            # (实际实现中需要更复杂的更新逻辑)
        
        # 步骤4: 生成技术报告
        logger.info("步骤4: 生成技术报告")
        report_agent = self.create_agent(AgentType.REPORT_GENERATOR)
        report_result = report_agent.invoke({
            "input": f"""
            请生成技术报告：
            设计规格: {json.dumps(asdict(self.design_spec))}
            仿真结果历史: {json.dumps([asdict(r) for r in self.results_history])}
            最终电路元件: {json.dumps([asdict(c) for c in self.current_components])}
            """
        })
        
        # 关闭CST连接
        self.cst_interface.close()
        
        logger.info("射频电路自动化设计流程完成")
        return report_result["output"]

# =============================================================================
# 主程序入口
# =============================================================================

if __name__ == "__main__":
    # 创建多Agent系统实例
    rf_design_system = RFDesignMultiAgentSystem()
    
    # 用户设计需求示例
    user_requirements = """
    设计一个工作在2.4GHz频段的F类功率放大器，
    使用GaN晶体管CGH40010F，
    输出功率不低于40dBm，
    功率附加效率不低于60%，
    增益不低于15dB。
    项目名称：2.4GHz_10W_ClassF_PA
    """
    
    # 运行设计流程
    report = rf_design_system.run_design_flow(user_requirements)
    
    # 保存报告
    with open("rf_design_report.md", "w", encoding="utf-8") as f:
        f.write(report)
    
    print("设计完成！技术报告已保存为 rf_design_report.md")
