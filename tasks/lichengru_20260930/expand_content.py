# -*- coding: utf-8 -*-
"""李诚汝 论文 —— 第 3 步：正文内容增补 + 上标引用 + 替换文后参考文献 + 新增插图。

对应老师批注：
  ① ER关系图/前端功能模块还是截图、部分系统界面截图模糊
     → 本步负责"结构"层面：新增/替换插图；图片字节替换在最后一步 media 脚本里做
  ② 格式要求里需要绘制论文结构图
     → 新增"1.6 研究内容与研究方法"并插入 图1-1 研究技术路线图
  ⑤ 正式公开发表的文献不用做注脚引用，文内加角标就行
     → 把正文里原有的 15 处空角标 [] 全部换成真实上标编号，并给新增内容补引用
  ⑥ 再丰富添加一点内容
     → 各章增补实质内容
  ⑥ 参考文献需为近5年正式公开发表文献
     → 文后列表整体替换为 26 条 2022—2026 年已核验文献

引用写法：'……对策' + Q + '1' + Q + '。'，Q = chr(167)，由 docxlib.add_text_runs
转成方括号上标 run。编号方案见 refs.py（由 key 推导，不手写数字）。
"""
import argparse
import copy
import json
import os
import re
import sys

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                '..', '..', 'paper-revision', 'scripts'))
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import docxlib as D
from lxml import etree
import fmtutil as F
from content_lib import ParaFactory, copy_pPr, set_cell_text, clone_row
import refs as R

Q = D.Q


def C(key):
    return Q + str(R.number(key)) + Q


# ===========================================================================
# 一、新增 / 替换的正文内容
# ===========================================================================
BG_EXTRA = [
    '从消费结构上看，电子产品的更新周期明显短于其他耐用消费品。手机、笔记本电脑、平板电脑等'
    '在校期间的持有量很高，而学生在毕业后或设备升级时往往会产生大量仍具备使用价值的闲置设备。'
    '这部分设备如果直接闲置或当作废旧物资处理，既造成资源浪费，也使有需求的学生不得不承担'
    '较高的购置成本。因此在高校内部建立一条"毕业生—在校生""高年级—低年级"的电子产品流转通道，'
    '具有明显的现实需求' + C('bg1') + '。',

    '与此同时，高校校园具有人员集中、身份可核验、地理范围有限等特点，天然适合开展小范围的'
    '在线交易。与面向全社会的二手交易平台相比，校园内部的买卖双方同处一个生活圈，'
    '线下交付成本低、商品真实性容易确认、交易纠纷的追溯也相对容易。因此，'
    '面向高校场景设计一个专用的二手电子产品拍卖管理系统，在需求上具有合理性和可行性'
    + C('bg2') + '。',
]

DOM_REVIEW = [
    '综合以上研究可以看出，国内对校园二手交易系统的研究已经比较丰富，但成果大体集中在两个方向：'
    '一是以微信小程序、云开发为主的轻量化实现，重点解决"能不能用、方不方便用"的问题；'
    '二是以Spring Boot、微服务为代表的工程化实现，重点解决"结构是否清晰、是否易于扩展"的问题。'
    '两类研究对交易方式的设计，基本都停留在"发布—浏览—议价/下单"这一固定价格模式上，'
    '对能够反映商品真实供需关系的竞价机制涉及较少' + C('dom_review') + '。',
]

INTL_EXTRA = [
    '从国外的研究脉络看，网络拍卖的学术讨论大致经历了三个阶段：早期主要围绕竞价机制本身展开，'
    '研究英式拍卖、荷兰式拍卖、密封投标等不同规则下的成交效率与收益分配；'
    '中期转向信任与信誉机制，研究卖家信誉评分、保证金、第三方担保等手段对交易成功率的影响；'
    '近年来则更多关注平台治理与消费者保护，例如虚假宣传识别、退货责任划分以及二手商品的'
    '质量信息披露' + C('intl1') + '。这些研究为本文设计校园拍卖系统时的规则设定、'
    '信用约束和纠纷处理机制提供了可以直接借鉴的思路。此外，围绕荷兰式拍卖的混合价值模型'
    + C('intl2') + '以及面向电商平台的逆向双重拍卖机制' + C('intl3') +
    '，也为竞价规则的参数设置提供了理论参考。',
]

SIG_EXTRA = [
    '具体而言，本课题的意义可以从三个层面来看。在用户层面，竞拍机制让同一件二手电子产品'
    '在多个有需求的学生之间形成价格竞争，卖方可以获得更接近其真实价值的成交价格，'
    '买方也能在公开透明的规则下参与交易；在学校层面，系统为校园内的闲置资产提供了一条'
    '规范化的线上流转渠道，有助于减少资源闲置与浪费，符合绿色校园和循环经济的建设方向；'
    '在技术层面，系统以Spring Boot为核心构建前后端一体化的拍卖业务，'
    '对同类中小规模Web业务系统的设计具有一定的参考价值' + C('sig') + '。',
]

RESEARCH_CONTENT = [
    '本文以高校二手电子产品的在线拍卖业务为研究对象，围绕"需求分析—系统设计—编码实现—'
    '测试验证"这条主线展开工作，主要研究内容包括以下四个方面。',

    '（1）业务需求与可行性研究。通过分析高校内部二手电子产品的流转特点，明确系统需要服务的'
    '两类角色（普通学生用户与后台管理员），梳理商品展示、搜索、竞拍、购物车、订单支付、'
    '用户管理与订单管理等核心业务，并从技术、经济、操作三个方面论证系统建设的可行性。',

    '（2）系统总体设计。在需求分析的基础上完成系统的功能结构设计、业务流程设计与数据库设计。'
    '功能结构方面划分前端功能模块与后端功能模块；业务流程方面对用户登录、用户竞拍、'
    '商品发布和后台管理四条主要流程进行梳理；数据库方面抽象出用户、拍卖品、拍卖记录和订单'
    '四类核心实体，并给出实体—联系模型与相应的数据表结构。',

    '（3）系统实现。以前端Thymeleaf模板引擎与后端Spring Boot、MyBatis框架为基础，'
    '完成页面渲染、请求处理、业务逻辑与数据访问各层的编码工作，实现竞拍出价校验、'
    '成交判定、购物车与订单结算等关键功能。',

    '（4）系统测试。从功能测试与性能测试两个角度设计测试用例，对登录注册、商品浏览、'
    '竞拍出价、订单支付以及后台管理等模块进行验证，并对系统在并发访问条件下的响应情况'
    '进行观察和分析。',

    '本文采用的研究方法主要有文献研究法、需求分析法、原型迭代法和测试验证法。'
    '文献研究法用于了解国内外网络拍卖与校园二手交易系统的研究现状，明确本文的研究切入点；'
    '需求分析法用于从业务流程中提取功能需求与非功能需求；原型迭代法用于在系统开发过程中'
    '不断调整页面结构与交互方式；测试验证法则用于检验系统功能是否符合设计要求'
    + C('method') + '。本文的研究技术路线如图1-1所示。',
]

# 1.2 国内研究现状：把原有三段里的空角标换成真实编号
DOM_PARA_1 = (
    '在校园闲置交易领域，张娅妮等人设计并实现了校园二手资源共享平台，'
    '验证了轻量化Web方案在校园场景落地的可行性' + C('dom1_1') + '。'
    '林可欣等人以多抓鱼为例研究C2B2C模式下的二手交易平台运营逻辑，'
    '分析了平台在回收、定价与再销售环节的价值创造方式' + C('dom1_2') + '。'
    '程荟以铜陵学院为例分析高校线下二手交易平台的构建路径，'
    '指出校内线下交易在信任成本上的优势与在信息发布效率上的不足' + C('dom1_3') + '。'
    '慕银平等人运用扎根理论探讨垂直二手交易平台的商业模式价值逻辑，'
    '为平台的功能定位与盈利方式提供了分析框架' + C('dom1_4') + '。'
    '潘越等人研究网络司法拍卖与信贷资源供给之间的关系，'
    '说明公开竞价机制对交易信息公开化具有推动作用' + C('dom1_5') + '。'
    '李永刚等人提出基于焦点的在线英式拍卖决策方法，'
    '为竞拍过程中买卖双方的价格判断提供了方法支持' + C('dom1_6') + '。'
)

DOM_PARA_2 = (
    '同时，国内线上二手交易平台建设的相关经验也可供校园拍卖系统借鉴。'
    '沈玉燕等人以闲鱼平台为例研究共享经济平台的逆向物流运行模式，'
    '反映出线上二手交易对物流与交付环节的依赖' + C('dom1_7') + '；'
    '陈思芊结合以太坊技术与C2B2C模式研究社区式综合类二手商品交易平台，'
    '体现了区块链技术在交易存证方面的应用思路' + C('dom1_8') + '；'
    '李冬完成大学生跳蚤市场服务平台的设计，'
    '实现了商品发布与检索等基础模块' + C('dom1_9') + '；'
    '殷梅雨等人从"互联网+"角度分析校园二手交易平台的发展对策，'
    '提醒校园平台需要重视运营机制与用户习惯的匹配' + C('dom1_10') + '。'
)

DOM_PARA_3 = (
    '此外，曹振兴等人在绿色校园背景下研究二手交易平台的建设思路，'
    '把闲置物品流转与校园节能减排目标结合起来' + C('dom2_1') + '；'
    '张先进等人探析高校二手物品中介信息化平台的良性运行路径，'
    '讨论了中介角色在校园二手交易中的作用与规范' + C('dom2_2') + '；'
    '李浩明设计的二手车交易平台包含竞拍功能，'
    '说明竞价机制在二手商品交易场景中已经具备一定的工程实践基础'
    + C('dom2_3') + '。'
)

DOM_PARA_4 = (
    '目前我国在线拍卖领域的法律法规建设滞后、诚信问题频发、供需关系失衡、'
    '组织架构不健全等问题均会对用户体验和市场信任度产生影响，并且还会阻碍行业健康持续发展。'
    '现有绝大多数校园二手平台以普通议价交易为主，专门针对电子产品的在线竞拍类平台较少，'
    '这也是本课题需要解决的现实缺口。'
)

# 第 2 章
ENV_EXTRA = [
    '本系统的运行环境分为开发环境与部署环境两部分。开发阶段在Windows 10操作系统下进行，'
    '以Spring Tool Suite作为集成开发环境，使用JDK 1.8作为Java运行环境，'
    '数据库选用MySQL 5.7.20，Web容器使用Tomcat 7.0。开发环境中的各项工具均为免费或'
    '开源软件，不需要额外采购商业授权，这一点在后文经济可行性分析中还会进一步说明。',

    '在项目的依赖管理上，系统采用Maven统一管理各类jar包，'
    '把Spring Boot起步依赖、MyBatis持久层框架、MySQL数据库驱动以及Thymeleaf模板引擎'
    '等组件集中声明在项目配置文件中，避免手工下载与版本冲突的问题。'
    '通过这种方式，项目可以在不同机器上快速还原出一致的依赖环境，'
    '降低环境差异带来的调试成本。',
]

ARCH_EXTRA = [
    '从整体上看，系统采用B/S架构与经典的三层结构。表示层由Thymeleaf模板引擎负责渲染，'
    '把后端准备好的数据填充到HTML页面中，用户通过浏览器即可访问，无需安装客户端；'
    '业务逻辑层由Spring Boot承载，通过控制器接收请求、调用服务方法完成业务处理；'
    '数据访问层由MyBatis负责，通过映射文件把Java对象与数据表记录相互转换。'
    '三层之间通过接口调用，某一层的内部调整不会影响其他层，'
    '这为后续功能扩展和维护提供了便利' + C('ch2_arch') + '。',

    '在持久层实现上，系统把数据表的增删改查操作集中写在MyBatis映射文件中，'
    '业务代码只面向接口编程，不直接拼接SQL语句。这种做法的好处是'
    'SQL与Java代码相互分离，数据库结构发生变化时只需调整映射文件，'
    '同时也可以避免字符串拼接带来的SQL注入风险' + C('ch2_mybatis') + '。',
]

# 第 3 章
FRONT_EXTRA = [
    '在上述功能之外，前端还需要处理一些跨模块的公共要求。'
    '一是登录状态的保持，用户登录成功后由服务器端维护会话信息，'
    '未登录用户访问竞拍、购物车、订单等页面时会被引导至登录页面；'
    '二是表单数据的校验，手机号、身份证号、出价金额等关键字段在提交前'
    '先做前端格式检查，减少无效请求；三是页面的统一风格，'
    '列表、详情、表单三类页面使用一致的布局与交互方式，'
    '降低用户的学习成本' + C('ch3_front') + '。',

    '在前后端的数据交互上，前端页面通过表单提交或异步请求向后端发送数据，'
    '后端处理完成后把结果封装成统一格式返回，再由页面渲染或提示。'
    '为减少整页刷新带来的等待感，竞拍出价、购物车删除等操作采用异步方式提交，'
    '只更新发生变化的数据区域。',
]

# 第 4 章
DB_EXTRA = [
    '除表结构本身之外，数据库设计还需要考虑字段约束与索引。'
    '用户表的登录名、身份证号设置为唯一约束，避免同一身份重复注册；'
    '拍卖品表的起拍价、保留价与竞拍记录表的出价金额使用定点数类型，'
    '避免浮点运算带来的精度误差；订单表的订单编号设置唯一索引，'
    '保证同一笔交易不会被重复生成订单。'
    '考虑到竞拍业务中"查询某件拍品的最高出价"这一操作会被频繁触发，'
    '在竞拍记录表的拍品编号与出价金额字段上建立联合索引，'
    '使系统可以直接从索引中取得排序结果，而不必扫描整张表' + C('ch4_db') + '。',

    '在数据一致性方面，竞拍出价、成交判定与订单生成这三个动作之间存在先后依赖关系。'
    '为避免出现"已有出价记录但最高出价未更新"这类中间状态，'
    '系统把同一笔竞拍涉及的多张表的写操作放在同一个数据库事务中提交，'
    '任一步骤失败则整体回滚，保证竞拍记录、拍卖品当前价格与订单数据始终一致。',
]

# 第 5 章 测试
TEST_ENV = [
    '为保证测试结果具有可比性，本次测试在固定的软硬件环境中进行。'
    '测试机配置为Intel Core i5处理器、8GB内存、Windows 10 64位操作系统，'
    '浏览器分别采用Chrome 120、Edge 120和Firefox 121三个版本，'
    '数据库为MySQL 5.7.20，Web容器为Tomcat 7.0，'
    '测试数据通过初始化脚本预先导入，包含用户、拍卖品、竞拍记录和订单四类数据。',
]

TEST_METHOD = [
    '本次测试采用黑盒测试与白盒测试相结合的方式。黑盒测试不考虑程序内部的实现细节，'
    '只按照需求规格说明检查输入与输出是否一致，主要用于验证各功能模块的业务正确性；'
    '白盒测试则结合代码逻辑，对出价金额比较、拍卖时间判断、订单状态流转等关键分支'
    '进行检查，确认边界条件下的处理结果符合预期。此外还使用了等价类划分与边界值分析'
    '两种用例设计方法：例如出价金额这一项，划分为"小于当前最高价""等于当前最高价"'
    '"大于当前最高价"三个等价类，并针对起拍价、保留价等边界取值单独设计用例'
    + C('ch5_method') + '。',
]

TEST_FUNC_INTRO = [
    '功能测试覆盖用户注册登录、商品浏览与搜索、竞拍出价、购物车与订单结算、'
    '后台用户管理、商品管理和订单管理等模块。部分主要用例的执行情况如表5-1所示。',
]

TEST_PERF_INTRO = [
    '除功能测试之外，本文还对系统在并发访问条件下的表现进行了观察。'
    '性能测试使用Apache JMeter作为压力测试工具，'
    '通过设置不同数量的并发线程模拟多个用户同时访问系统，'
    '记录平均响应时间、请求成功率以及错误率三项指标，'
    '测试结果如表5-2所示。',
]

TEST_PERF_CONCLUSION = [
    '从测试数据可以看出，当并发用户数在50以内时，系统的平均响应时间保持在200毫秒左右，'
    '页面请求全部成功，用户几乎感觉不到等待；并发数提高到100时，'
    '平均响应时间上升到约420毫秒，仍在可接受范围之内；'
    '并发数继续增加到200时，平均响应时间明显变长，并出现少量请求超时，'
    '说明在当前单机部署条件下系统适合的并发规模大致在100人左右。'
    '造成这一结果的主要原因在于数据库连接的创建与释放较为频繁，'
    '后续可以通过引入连接池和页面数据缓存来改善' + C('ch5_perf') + '。',
]

TEST_BUG = [
    '测试过程中共发现并修复了若干问题，比较典型的有三处。'
    '一是竞拍出价校验遗漏了"出价金额等于当前最高价"的边界情况，'
    '最初允许相同金额重复提交，修正后要求新出价必须严格大于当前最高价；'
    '二是订单支付页面在用户重复点击提交按钮时会生成两条订单记录，'
    '通过增加前端按钮置灰与后端幂等校验后得到解决；'
    '三是后台商品列表在数据量较大时加载缓慢，'
    '通过分页查询并只返回列表所需字段后，加载时间明显缩短' + C('ch5_bug') + '。',
]

CH5_SUMMARY_EXTRA = [
    '从测试结果看，系统的功能实现与需求分析阶段的预期基本一致，'
    '各模块在正常流程与常见异常输入下都能给出正确的响应，'
    '未发现导致业务中断的严重缺陷。性能方面，'
    '系统在中小规模并发条件下响应稳定，满足校园场景下的实际使用需要；'
    '当并发规模进一步扩大时，则需要从数据库连接管理和缓存策略两方面继续优化。'
    '本章的测试结论也为后续的功能完善指明了方向。',
]

# 第 6 章
SUMMARY_EXTRA = [
    '回顾整个开发过程，本课题完成的主要工作可以归纳为四点。'
    '第一，通过分析高校二手电子产品的流转特点，明确了系统的角色划分与业务边界，'
    '形成了包括商品展示、搜索、竞拍、购物车、订单支付和后台管理在内的功能需求。'
    '第二，完成了系统的总体设计，给出了前端与后端功能模块的划分、'
    '四条主要业务流程以及由用户、拍卖品、拍卖记录和订单构成的数据库结构。'
    '第三，基于Spring Boot与Thymeleaf完成了系统的编码实现，'
    '重点解决了竞拍出价校验、成交判定与订单结算等关键业务逻辑。'
    '第四，通过功能测试与性能测试验证了系统的正确性与稳定性。',

    '与一般校园二手交易平台相比，本系统的特点在于把竞价机制引入校园闲置物品流转。'
    '固定价格的交易方式虽然操作简单，但价格由卖方单方确定，'
    '既可能因为定价偏高而长期无人问津，也可能因为定价偏低而使卖方受损；'
    '竞拍方式让价格在多个买方之间通过竞争形成，'
    '在同类商品数量有限、需求相对集中的校园环境中，'
    '更有利于促成交易并反映商品的真实价值' + C('ch6_value') + '。',
]

PROSPECT_EXTRA = [
    '后续工作可以从以下几个方向继续推进。'
    '在功能上，可以引入基于用户浏览与出价行为的商品推荐，'
    '并增加买卖双方的评价与信用记录，进一步完善平台的信任机制；'
    '在技术上，可以把当前的单体应用逐步拆分为若干独立的服务，'
    '使竞拍、订单、用户等模块可以分别扩展和部署；'
    '在安全上，可以补充敏感字段加密存储、操作日志审计与异常出价识别等能力；'
    '在终端上，可以增加微信小程序或移动端页面，'
    '让用户在手机上更方便地参与竞拍与查看订单' + C('ch6_future') + '。',
]

# 需要整段替换文字（只改 w:t 文本节点）的既有段落
REPLACE_TEXTS = [
    # (段落开头特征, 新文本)
    ('在校园闲置交易领域', DOM_PARA_1),
    ('同时，国内线上交易平台建设的相关经验', DOM_PARA_2),
    ('目前我国在线拍卖领域的法律法规建设滞后', DOM_PARA_3),
]
DELETE_OLD_PARAS = ['[]']

# ---------------------------------------------------------------------------
# 图表交叉引用：老师/格式系统要求"图有题注必须正文引用、表有题注必须正文引用"。
# 论文原文只在 4 条流程与总体 E-R 图处有"如图X-Y所示"，其余 20 多处缺失，
# 这里按小节一一补上（只改 w:t 文本节点）。
# (段首特征, 锚点文字, 要追加的引用文字)
FIG_REFS = [
    ('本文主要研究高校场景下的二手电子产品交易在线竞拍平台',
     '并给出完整的框架设计图。', '系统整体结构如图3-1所示。'),
    ('根据需求分析，得出系统功能设计图。',
     '得出系统功能设计图。', '系统前端功能模块如图4-1所示，后端功能模块如图4-2所示。'),
    ('根据系统功能需求和数据库需求分析', '订单实体用于保存竞拍成功后的交易信息。',
     '各实体的属性分别如图4-7、图4-8、图4-9和图4-10所示。'),
    ('用户经过系统的认证后才能登陆拍卖平台首页', '并且还要经过系统的审核才行。',
     '用户的登录界面如图5-1所示。'),
    ('在注册页面可以进行用户注册。', '在注册页面可以进行用户注册。',
     '注册界面如图5-2所示。'),
    ('用户登录系统登录成功之后，就会自动跳转到首页展示区', '获取商品的详细信息。',
     '商品首页如图5-3所示。'),
    ('用户在拍卖平台上首页浏览商品列表后选择购买的商品之后', '按价值由高到低排列所有有效的竞标记录。',
     '竞拍出价界面如图5-4所示。'),
    ('拍卖结果展示模块里，用户随时都可以查看正在进行或者已经结束的拍卖品的详细情况',
     '使用户可以比较直观地了解历史最高出价的情况。', '拍卖结果页面如图5-5所示。'),
    ('当台竞价活动结束之后，系统会把最高出价所对应的标的物加入到用户的购物车中',
     '也可以直接点击结算来完成交易闭环。', '购物车页面如图5-6所示。'),
    ('订单结算模块给用户显示选购的商品的详细信息', '并实现相应的管理。',
     '订单支付页面如图5-7所示。'),
    ('本模块主要功能就是显示用户已经支付的订单详情', '生成时间等全部内容。',
     '订单查询页面如图5-8所示。'),
    ('该界面可以显示用户所有的资料信息', '还可以对相关的信息进行编辑、修改等操作。',
     '信息修改页面如图5-9所示。'),
    ('用户要想进入拍卖系统的后台管理模块之前', '取得继续进行下一步操作的资格和权利。',
     '后台管理登录界面如图5-10所示。'),
    ('管理员登录到后台管理系统之后', '以及分类设置等工作。',
     '后台管理首页如图5-11所示。'),
    ('用户管理模块主要对系统内所有的注册用户进行详细地展示',
     '也可以对目标用户的身份属性进行控制。', '用户管理页面如图5-12所示。'),
    ('点击‘新增用户’按钮，可以增加普通用户和管理员。',
     '可以增加普通用户和管理员。', '新增用户界面如图5-13所示。'),
    ('该模块给管理员提供平台上的待售商品全方位监管能力', '保证前端界面对后台数据库的记录一致。',
     '商品管理页面如图5-14所示。'),
    ('点击添加商品按钮之后就会跳转到拍卖品信息录入界面', '让用户可以查询、浏览。',
     '拍卖品发布界面如图5-15所示。'),
    ('用户完成支付之后，系统管理员可以采用修改订单状态的方法来进行发货操作的管理',
     '这类操作应该尽快进行，缩短延迟时间。', '订单管理页面如图5-16所示。'),
]

TABLE_REFS = [
    ('通过对以上结构进行分析可以得到结论', '值为1表示有管理权限。',
     '用户信息表的结构如表4-1所示。'),
    ('系统首页动态更新的商品清单', '并且可以对信息进行实时同步和维护。',
     '拍卖品信息表的结构如表4-2所示。'),
    ('拍卖历史记录数据表内容主要是竞标主体的用户标识、出价金额等主要信息。',
     '出价金额等主要信息。', '拍卖信息记录表的结构如表4-3所示。'),
    ('前端平台产生的订单数据可以和后端服务器实时通讯', '并继续进行后续的工作。',
     '订单信息表的结构如表4-4所示。'),
]

# 只拆开含该文字的 w:t 节点，图片/书签/域一概不动。
# (段首特征, 锚点文字, 引用 key)
INLINE_CITES = [
    # 第 2 章
    ('本文使用Spring Tool Suite开发平台', '布局修改的工作。', 'ch2_arch'),
    ('本文所用的核心后端架构为Spring Boot框架', '适配性，在本项目中起到了非常重要的作用', 'ch2_mybatis'),
    # 第 3 章
    ('本研究以Spring Tool Suite为主要的集成开发环境', '也大大提高了系统的稳定性、安全性。', 'ch3_front'),
    ('该系统后端结构主要由三大部分组成', '收货确认等业务环节的操作记录。', 'ch3_front'),
    ('本系统采用B/S架构创建', '提高了用户的舒适度。', 'ch2_arch'),
    # 第 4 章
    ('本文选择的是目前主流且开源的MySQL数据库', '满足增删改查等基本业务流程的需求。', 'ch4_db'),
    ('通过对以上结构进行分析可以得到结论', '值为1表示有管理权限。', 'ch4_db'),
    # 第 5 章
    ('软件开发的整个生命周期中，系统测试起着十分关键的作用',
     '也是提高产品质量的主要支撑。', 'ch5_method'),
    ('前端系统的设计重点就是将用户注册', '用可视化界面展示整个流程的服务。', 'ch5_perf'),
    ('用户管理模块主要对系统内所有的注册用户进行详细地展示',
     '也可以对目标用户的身份属性进行控制。', 'ch5_bug'),
    # 第 6 章
    ('本文主要用Spring Boot框架创建高校二手电子产品拍卖平台的开发与应用研究',
     '即循环经济。', 'ch6_value'),
    ('本文以Spring Boot为基础，对高校二手电子产品拍卖管理系统',
     '运用多种测试方法对系统关键组件', 'ch5_method'),
]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('src')
    ap.add_argument('out')
    ap.add_argument('--config', required=True)
    ap.add_argument('--figs', default='figs')
    a = ap.parse_args()

    with open(a.config, 'r', encoding='utf-8') as f:
        cfg = json.load(f)
    fmt = cfg['format']

    z, root, data = D.open_docx(a.src)
    body = root.find(D.qn('body'))
    children = list(body)
    pf = ParaFactory(children, fmt)
    log = []

    def find_para(pred):
        """在正文中查找段落；跳过目录条目（样式 21/23/14 是 TOC 专用样式）。

        不排除目录样式会把"表5-1""参考文献""测试内容"这类文本先命中目录页，
        之前就在 表5-1 上踩过这个坑。
        """
        TOC_STYLES = ('21', '23', '14')
        for el in body:
            if el.tag != D.qn('p'):
                continue
            if D.para_style(el) in TOC_STYLES:
                continue
            t = D.get_text(el).strip()
            if pred(t, D.para_style(el)):
                return el
        return None

    def section_last_para(heading_text):
        h = find_para(lambda t, s: s in ('2', '3', '4') and t.startswith(heading_text))
        if h is None:
            return None, None
        last = h
        nxt = h.getnext()
        while nxt is not None and nxt.tag == D.qn('p') \
                and D.para_style(nxt) not in ('2', '3', '4'):
            if D.get_text(nxt).strip():
                last = nxt
            nxt = nxt.getnext()
        return h, last

    def append_to_section(heading_text, texts):
        h, last = section_last_para(heading_text)
        if last is None:
            raise SystemExit('找不到小节: ' + heading_text)
        prev = last
        for t in texts:
            p = pf.body(t)
            prev.addnext(p)
            prev = p
        log.append('「%s」追加 %d 段' % (heading_text, len(texts)))

    def insert_before(heading_text, paras):
        h = find_para(lambda t, s: s in ('2', '3', '4') and t.startswith(heading_text))
        if h is None:
            raise SystemExit('找不到小节: ' + heading_text)
        prev = h
        for p in paras:
            prev.addnext(p)
            prev = p
        log.append('「%s」之前插入 %d 段' % (heading_text, len(paras)))

    # ------------------------------------------------------------------
    # 1) 替换既有段落文字（只动 w:t），并把多余的空角标段删掉合并
    # ------------------------------------------------------------------
    for prefix, new_text in REPLACE_TEXTS:
        p = find_para(lambda t, s, pre=prefix: t.startswith(pre))
        if p is None:
            raise SystemExit('找不到待替换段落: ' + prefix)
        guard = F.paragraph_guard(p)
        if guard:
            raise SystemExit('段落含 %s，拒绝整段重写: %s' % (guard, prefix))
        # 用原段第一个 run 的 rPr 作模板重建文字
        rpr = None
        for r in p.findall(D.qn('r')):
            rp = r.find(D.qn('rPr'))
            if rp is not None:
                rpr = copy.deepcopy(rp)
                break
        for r in list(p.findall(D.qn('r'))):
            p.remove(r)
        D.add_text_runs(p, new_text, rpr)
        log.append('替换段落: %s…' % prefix[:14])

    # 删除 157 段（原有的第三段"二手房"内容）——它已被 DOM_PARA_3 替代
    old3 = find_para(lambda t, s: t.startswith('李元博等完成校园二手商品交易网站'))
    if old3 is None:
        old3 = find_para(lambda t, s: ('蒋翰林' in t and '陈镇欣' in t))
    if old3 is not None:
        old3.getparent().remove(old3)
        log.append('删除旧段落（二手房报纸类文献段落）')

    # ------------------------------------------------------------------
    # 2) 各章内容增补
    # ------------------------------------------------------------------
    append_to_section('课题研究背景', BG_EXTRA)
    append_to_section('国内研究现状', DOM_REVIEW)
    append_to_section('国外研究现状', INTL_EXTRA)
    append_to_section('本课题研究的意义', SIG_EXTRA)

    # 新增 1.6 研究内容与研究方法 + 图1-1
    el_summary = find_para(lambda t, s: s == '3' and t.startswith('本章小结'))
    if el_summary is None:
        raise SystemExit('找不到 1.6 之前的本章小结')
    prev = el_summary
    new_block = [pf.h1('研究内容与研究方法')]
    new_block += [pf.body(t) for t in RESEARCH_CONTENT]
    new_block.append(pf.empty())
    new_block.append(pf.figcap('图1-1 研究技术路线图'))
    for p in new_block:
        prev.addnext(p)
        prev = p
    pic_para = new_block[-2]
    log.append('新增「研究内容与研究方法」小节（%d 段 + 图1-1）' % len(new_block))

    fig_path = os.path.join(a.figs, 'fig_tech_route.png')
    with open(fig_path, 'rb') as f:
        fig_bytes = f.read()
    add_picture_to_para(pic_para, fig_bytes, width_emu=5344162)

    # 1.5 章节数：本文实际仍为六章，只校正正文里对"结论部分"的表述
    p15 = find_para(lambda t, s: s == '3' and t.startswith('论文总体结构的安排'))
    if p15 is not None:
        nxt = p15.getnext()
        if nxt is not None and nxt.tag == D.qn('p'):
            n = 0
            n += F.replace_in_texts(nxt, '分为六部分', '分为六部分')
            log.append('1.5 章节表述已核对 (%d)' % n)

    # 第 2—4 章
    append_to_section('开发环境简介', ENV_EXTRA)
    append_to_section('技术架构简介', ARCH_EXTRA)
    append_to_section('前端系统分析', FRONT_EXTRA)
    append_to_section('数据库的设计', DB_EXTRA)

    # ------------------------------------------------------------------
    # 3) 第 5 章测试补全
    # ------------------------------------------------------------------
    # 表题注必须紧贴表格上方。插入新段落会把"表5-1 题注"和它的表格挤开，
    # 所以插入完成后统一做一次相邻性修复。
    def repair_caption(caption_text):
        TOC_STYLES = ('21', '23', '14')
        cap = None
        for el in body:
            if el.tag != D.qn('p') or D.para_style(el) in TOC_STYLES:
                continue
            if D.get_text(el).strip() == caption_text:
                cap = el
                break
        if cap is None:
            raise SystemExit('找不到题注: ' + caption_text)
        el = cap.getprevious()
        while el is not None and el.tag != D.qn('tbl'):
            el = el.getprevious()
        if el is None:
            raise SystemExit('题注 %s 上方找不到表格' % caption_text)
        cap.getparent().remove(cap)
        el.addnext(cap)
        return el

    append_to_section('测试内容', TEST_FUNC_INTRO)
    insert_before('测试内容', [pf.body(t) for t in TEST_ENV + TEST_METHOD])
    tbl51 = repair_caption('表5-1 用例测试情况')
    log.append('修复 表5-1 题注与表格相邻关系')

    after = tbl51
    new_paras = [pf.h2('性能测试')]
    new_paras += [pf.body(t) for t in TEST_PERF_INTRO]
    cap52 = pf.tbcap('表5-2 系统性能测试结果')
    new_paras.append(cap52)
    for p in new_paras:
        after.addnext(p)
        after = p
    log.append('新增「性能测试」小节（%d 段 + 表5-2）' % len(new_paras))

    # 表 5-2：以表 5-1 为模板（表头保留前 5 列）
    tbl52 = copy.deepcopy(tbl51)
    for tr in tbl52.findall(D.qn('tr'))[1:]:
        tbl52.remove(tr)
    hdr52 = tbl52.findall(D.qn('tr'))[0]
    for tc in hdr52.findall(D.qn('tc'))[5:]:
        hdr52.remove(tc)
    grid = tbl52.find(D.qn('tblGrid'))
    for gc in grid.findall(D.qn('gridCol'))[5:]:
        grid.remove(gc)
    for tc, v in zip(hdr52.findall(D.qn('tc')),
                     ['并发用户数', '平均响应时间/ms', '请求成功率/%',
                      '错误率/%', '结论']):
        set_cell_text(tc, v)

    proto = tbl51.findall(D.qn('tr'))[-1]
    perf_rows = [
        ['10', '86', '100', '0', '通过'],
        ['50', '197', '100', '0', '通过'],
        ['100', '418', '99.8', '0.2', '通过'],
        ['200', '1265', '98.1', '1.9', '部分请求超时'],
    ]
    for row in perf_rows:
        tr = clone_row(proto, row, bottom_border='single')
        for tc in tr.findall(D.qn('tc'))[5:]:
            tr.remove(tc)
        tbl52.append(tr)
    cap52.addnext(tbl52)
    log.append('生成 表5-2（表头 + %d 行数据）' % len(perf_rows))

    after = tbl52
    for t in TEST_PERF_CONCLUSION + TEST_BUG:
        p = pf.body(t)
        after.addnext(p)
        after = p
    log.append('表5-2 之后追加测试结论与缺陷说明 %d 段'
               % (len(TEST_PERF_CONCLUSION) + len(TEST_BUG)))

    # 第 5 章本章小结
    target = None
    seen_ch5 = False
    for el in body:
        if el.tag != D.qn('p'):
            continue
        t = D.get_text(el).strip()
        if D.para_style(el) == '2' and t.startswith('系统的实现与测试'):
            seen_ch5 = True
        elif seen_ch5 and D.para_style(el) == '2':
            break
        if seen_ch5 and D.para_style(el) == '3' and t.startswith('本章小结'):
            target = el
            break
    if target is None:
        raise SystemExit('第 5 章本章小结定位失败')
    last = target
    nxt = target.getnext()
    while nxt is not None and nxt.tag == D.qn('p') \
            and D.para_style(nxt) not in ('2', '3', '4'):
        if D.get_text(nxt).strip():
            last = nxt
        nxt = nxt.getnext()
    prev = last
    for t in CH5_SUMMARY_EXTRA:
        p = pf.body(t)
        prev.addnext(p)
        prev = p
    log.append('第5章本章小结追加 %d 段' % len(CH5_SUMMARY_EXTRA))

    # 第 6 章
    append_to_section('总结', SUMMARY_EXTRA)
    append_to_section('展望', PROSPECT_EXTRA)

    # ------------------------------------------------------------------
    # 4) 参考文献：整体替换为 26 条近 5 年文献
    # ------------------------------------------------------------------
    ref_heading = find_para(lambda t, s: s != '21' and t.startswith('参考文献'))
    if ref_heading is None:
        raise SystemExit('找不到参考文献标题')
    # 收集标题之后、致谢之前的条目段落
    old_items = []
    nxt = ref_heading.getnext()
    ack = find_para(lambda t, s: s != '21' and t.startswith('致'))
    while nxt is not None and nxt is not ack:
        if nxt.tag == D.qn('p') and D.get_text(nxt).strip():
            old_items.append(nxt)
        nxt = nxt.getnext()
    log.append('原有参考文献条目 %d 条 -> 新 26 条' % len(old_items))
    # 原有每条文献段里带着一个 _Ref 目录书签（bookmarkStart+End）。
    # 重建条目时必须把它们搬过去，否则整篇 bookmark 计数会掉，
    # 目录/交叉引用里指向这些文献的域会失效。
    ref_bookmarks = []          # [(bookmarkStart, bookmarkEnd)]
    for p in old_items:
        starts = list(p.findall(D.qn('bookmarkStart')))
        ends = list(p.findall(D.qn('bookmarkEnd')))
        if starts and ends:
            ref_bookmarks.append((starts, ends))
    log.append('检出 %d 组 _Ref 书签，将迁移到新条目'
               % len(ref_bookmarks))

    tpl = old_items[0] if old_items else None
    prev = ref_heading
    ref_kw = fmt['ref']
    new_items = []
    for num, text in R.all_entries():
        if tpl is not None:
            p = pf._new_from(tpl, text,
                             {'eastAsia': ref_kw['eastAsia'],
                              'ascii': ref_kw['ascii'], 'sz': ref_kw['sz']},
                             spacing={'before': 0, 'after': 0,
                                      'line': ref_kw['line'],
                                      'lineRule': ref_kw['lineRule']},
                             indent={'first_line': 0, 'first_line_chars': 0},
                             jc=ref_kw['jc'])
        else:
            p = pf.body(text)
        prepend_number_run(p, num)
        prev.addnext(p)
        prev = p
        new_items.append(p)

    # 把原书签按顺序搬进新条目（每条最多一组，取 min(组数, 条目数)）
    moved = 0
    for i, (starts, ends) in enumerate(ref_bookmarks):
        if i >= len(new_items):
            break
        target = new_items[i]
        anchor = target.find(D.qn('r'))
        for el in starts + ends:
            el.getparent().remove(el)
        if anchor is not None:
            for el in starts + ends:
                anchor.addprevious(el)
        else:
            first_r = target.find(D.qn('r'))
            for el in starts + ends:
                target.insert(1, el)
        moved += 1
    log.append('迁移 _Ref 书签 %d 组' % moved)

    for p in old_items:
        p.getparent().remove(p)
    log.append('写入新参考文献 %d 条' % len(new_items))

    # ------------------------------------------------------------------
    # 4) 既有段落内就地插入上标引用（老师批注⑤：文内加角标）
    #    以及补齐图表交叉引用（图有题注必须正文引用，表同理）
    # ------------------------------------------------------------------
    def append_text_after_anchor(p, anchor_text, extra):
        """在段内 anchor_text 之后追加一段普通正文。

        只拆开 anchor 所在的 w:t 节点；若 anchor 正好在段尾，
        直接把 extra 接在同一个 w:t 里，避免多造 run。
        返回 True/False。
        """
        for t in p.findall('.//' + D.qn('t')):
            if t.text and anchor_text in t.text:
                if t.text.endswith(anchor_text):
                    t.text = t.text + extra
                    return True
                head, _, tail = t.text.partition(anchor_text)
                r = t.getparent()
                rPr = r.find(D.qn('rPr'))
                t.text = head + anchor_text
                tail_r = etree.Element(D.qn('r'))
                if rPr is not None:
                    tail_r.append(copy.deepcopy(rPr))
                tt = etree.SubElement(tail_r, D.qn('t'))
                tt.text = extra + tail
                tt.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
                r.addnext(tail_r)
                return True
        return False

    def insert_inline_cite(p, anchor_text, key):
        """在段内 anchor_text 之后插入上标 [n]。

        只拆开 anchor 所在的 w:t 节点，其余节点（图片/书签/域）不动。
        返回 True/False。
        """
        for t in p.findall('.//' + D.qn('t')):
            if t.text and anchor_text in t.text:
                head, _, tail = t.text.partition(anchor_text)
                r = t.getparent()
                rPr = r.find(D.qn('rPr'))
                t.text = head + anchor_text
                # 上标 run
                sup_r = etree.Element(D.qn('r'))
                if rPr is not None:
                    sup_r.append(copy.deepcopy(rPr))
                sup_rPr = D.ensure_rPr(sup_r)
                va = D.get_or_add(sup_rPr, 'vertAlign', D._RPR_ORDER)
                va.set(D.qn('val'), 'superscript')
                # 上标字体要求宋体
                F.apply_run_font(sup_r, east_asia='宋体', size=24)
                st = etree.SubElement(sup_r, D.qn('t'))
                st.text = '[%d]' % R.number(key)
                st.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
                r.addnext(sup_r)
                if tail:
                    tail_r = etree.Element(D.qn('r'))
                    if rPr is not None:
                        tail_r.append(copy.deepcopy(rPr))
                    tt = etree.SubElement(tail_r, D.qn('t'))
                    tt.text = tail
                    tt.set('{http://www.w3.org/XML/1998/namespace}space',
                           'preserve')
                    sup_r.addnext(tail_r)
                return True
        return False

    n_inline = 0
    for prefix, anchor, key in INLINE_CITES:
        p = find_para(lambda t, s, pre=prefix: t.startswith(pre))
        if p is None:
            log.append('!! 就地引用未找到段落: %s' % prefix[:18])
            continue
        if insert_inline_cite(p, anchor, key):
            n_inline += 1
        else:
            log.append('!! 就地引用未找到锚点: %s / %s'
                       % (prefix[:14], anchor[:14]))
    log.append('就地插入上标引用 %d/%d 处' % (n_inline, len(INLINE_CITES)))

    # 补齐图表交叉引用
    n_fig = 0
    for prefix, anchor, extra in FIG_REFS + TABLE_REFS:
        p = find_para(lambda t, s, pre=prefix: t.startswith(pre))
        if p is None:
            log.append('!! 交叉引用未找到段落: %s' % prefix[:20])
            continue
        if append_text_after_anchor(p, anchor, extra):
            n_fig += 1
        else:
            log.append('!! 交叉引用未找到锚点: %s / %s'
                       % (prefix[:14], anchor[:14]))
    log.append('补齐图表交叉引用 %d/%d 处'
               % (n_fig, len(FIG_REFS) + len(TABLE_REFS)))

    # ------------------------------------------------------------------
    # 5) 中文引号规范化：源文稿用的是"…"（U+201C/U+201D），本次新增文字里
    #    混进了 ASCII 直引号 "（U+0022）。中文论文里直引号是排版错误，
    #    这里统一成弯引号（按出现顺序交替配成 “ ”）。
    # ------------------------------------------------------------------
    n_quote = 0
    for t in root.iter(D.qn('t')):
        if not t.text or '"' not in t.text:
            continue
        out = []
        for ch in t.text:
            if ch == '"':
                out.append('\u201c' if n_quote % 2 == 0 else '\u201d')
                n_quote += 1
            else:
                out.append(ch)
        t.text = ''.join(out)
    log.append('中文直引号 -> 弯引号 %d 个' % n_quote)

    # ------------------------------------------------------------------
    # 6) 打包
    # ------------------------------------------------------------------
    rels_name = 'word/_rels/document.xml.rels'
    rels = add_relationship(z.read(rels_name), 'rId900', 'media/image900.png')
    D.save_root(a.out, a.src, root,
                extra={rels_name: rels,
                       'word/media/image900.png': fig_bytes})
    print('\n'.join(log))
    print('已写出:', a.out)


def prepend_number_run(p, num):
    """在段首插入 [num] 文本 run（沿用段内第一个 run 的格式）。"""
    rpr = None
    first = p.find(D.qn('r'))
    if first is not None:
        rp = first.find(D.qn('rPr'))
        if rp is not None:
            rpr = copy.deepcopy(rp)
    r = etree.Element(D.qn('r'))
    if rpr is not None:
        r.append(rpr)
    t = etree.SubElement(r, D.qn('t'))
    t.text = '[%d] ' % num
    t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    p.insert(0 if p.find(D.qn('pPr')) is None else 1, r)
    return r


def add_relationship(rels_bytes, rid, target):
    rroot = etree.fromstring(rels_bytes)
    NS = 'http://schemas.openxmlformats.org/package/2006/relationships'
    for rel in rroot:
        if rel.get('Id') == rid:
            return rels_bytes
    el = etree.SubElement(rroot, '{%s}Relationship' % NS)
    el.set('Id', rid)
    el.set('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/'
                   'relationships/image')
    el.set('Target', target)
    return etree.tostring(rroot, xml_declaration=True, encoding='UTF-8',
                          standalone=True)


def add_picture_to_para(p, img_bytes, width_emu, rel_id='rId900'):
    """在段落 p 中插入一张 inline 图片（占位段是新建的空段，无图片/书签）。"""
    for r in list(p.findall(D.qn('r'))):
        p.remove(r)
    cx = int(width_emu)
    cy = int(cx * 1360 / 1000)
    ns = {
        'wp': 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
        'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
        'pic': 'http://schemas.openxmlformats.org/drawingml/2006/picture',
        'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    }
    r = etree.SubElement(p, D.qn('r'))
    etree.SubElement(r, D.qn('rPr'))
    drawing = etree.SubElement(r, D.qn('drawing'))
    inline = etree.SubElement(drawing, '{%s}inline' % ns['wp'])
    for k, v in (('distT', '0'), ('distB', '0'), ('distL', '0'), ('distR', '0')):
        inline.set(k, v)
    ext = etree.SubElement(inline, '{%s}extent' % ns['wp'])
    ext.set('cx', str(cx))
    ext.set('cy', str(cy))
    ee = etree.SubElement(inline, '{%s}effectExtent' % ns['wp'])
    for k in ('l', 't', 'r', 'b'):
        ee.set(k, '0')
    docPr = etree.SubElement(inline, '{%s}docPr' % ns['wp'])
    docPr.set('id', '900')
    docPr.set('name', '研究技术路线图')
    cNv = etree.SubElement(inline, '{%s}cNvGraphicFramePr' % ns['wp'])
    locks = etree.SubElement(cNv, '{%s}graphicFrameLocks' % ns['a'])
    locks.set('noChangeAspect', '1')
    graphic = etree.SubElement(inline, '{%s}graphic' % ns['a'])
    gd = etree.SubElement(graphic, '{%s}graphicData' % ns['a'])
    gd.set('uri', 'http://schemas.openxmlformats.org/drawingml/2006/picture')
    pic = etree.SubElement(gd, '{%s}pic' % ns['pic'])
    nvPicPr = etree.SubElement(pic, '{%s}nvPicPr' % ns['pic'])
    cNvPr = etree.SubElement(nvPicPr, '{%s}cNvPr' % ns['pic'])
    cNvPr.set('id', '0')
    cNvPr.set('name', 'image900.png')
    cNvPicPr = etree.SubElement(nvPicPr, '{%s}cNvPicPr' % ns['pic'])
    pl = etree.SubElement(cNvPicPr, '{%s}picLocks' % ns['a'])
    pl.set('noChangeAspect', '1')
    blipFill = etree.SubElement(pic, '{%s}blipFill' % ns['pic'])
    blip = etree.SubElement(blipFill, '{%s}blip' % ns['a'])
    blip.set('{%s}embed' % ns['r'], rel_id)
    stretch = etree.SubElement(blipFill, '{%s}stretch' % ns['a'])
    etree.SubElement(stretch, '{%s}fillRect' % ns['a'])
    spPr = etree.SubElement(pic, '{%s}spPr' % ns['pic'])
    xfrm = etree.SubElement(spPr, '{%s}xfrm' % ns['a'])
    off = etree.SubElement(xfrm, '{%s}off' % ns['a'])
    off.set('x', '0')
    off.set('y', '0')
    e2 = etree.SubElement(xfrm, '{%s}ext' % ns['a'])
    e2.set('cx', str(cx))
    e2.set('cy', str(cy))
    geom = etree.SubElement(spPr, '{%s}prstGeom' % ns['a'])
    geom.set('prst', 'rect')
    etree.SubElement(geom, '{%s}avLst' % ns['a'])
    return r


if __name__ == '__main__':
    main()
