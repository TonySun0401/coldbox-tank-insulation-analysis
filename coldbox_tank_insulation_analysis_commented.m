function coldbox_tank_insulation_analysis_commented(inputFile) % 定义程序入口函数，inputFile 为可选 Excel 路径。
% COLDBOX_TANK_INSULATION_ANALYSIS_COMMENTED
% 冷箱及液氧、液氮、液氩储槽外表面温度场、热流密度与异常漏热点分析程序。
% 本文件为复核修订后的完全注释版，适用于 MATLAB R2020a 及以上版本。
%
% -------------------------------------------------------------------------
% 一、使用方法
% -------------------------------------------------------------------------
% 1. 将本程序和 coldbox_tank_insulation_input.xlsx 放在同一文件夹中。
% 2. 在 Excel 中替换 Parameters、ColdBox_Points、Tank_Points 工作表的数据。
% 3. 在 MATLAB 命令行中运行：
%       coldbox_tank_insulation_analysis_commented
% 4. 也可以显式指定 Excel 文件：
%       coldbox_tank_insulation_analysis_commented('D:\data\coldbox_tank_insulation_input.xlsx')
%
% -------------------------------------------------------------------------
% 二、计算边界
% -------------------------------------------------------------------------
% 1. 程序重构的是设备“外表面”温度场，不是设备内部流体温度场。
% 2. 冷箱只计算 North、South、East、West、Top，不包含底面。
% 3. 储槽只计算 Shell 和 Roof，不包含罐底、基础及不可见支撑热桥。
% 4. 因此输出的漏热量是“纳入测量表面的漏热量”，不能直接等同于整台设备总漏热。
% 5. 储槽蒸发量是假设纳入表面的漏热全部用于液体汽化所得的理论等效值；
%    它不是存在进出液、增压、放空、BOG 回收或再液化时的实际放散量。
%
% -------------------------------------------------------------------------
% 三、两种热流密度计算方法
% -------------------------------------------------------------------------
% 1. 外表面换热法：
%       q_surface = h*(T_ambient-T_surface)
%                 + epsilon*sigma*(T_surrounding,K^4-T_surface,K^4)
% 2. 等效导热法：
%       平壁：q_conduction = k_app*(T_surface-T_cold)/delta
%       圆柱筒体外表面：
%             q_conduction = k_app*(T_surface-T_cold)
%                          /[R_out*ln(R_out/R_in)]
% 3. 两种结果分别保留，绝不进行算术平均。
% 4. PrimaryMethod 只决定主漏热量和主热流云图采用哪一种结果。
% 5. 异常冷斑统一使用“外表面换热法热流＋低温阈值”识别，因为固定 k/delta
%    的等效导热公式会使较冷外壁得到较低 q_conduction，不适合直接作为冷斑筛查量。
%
% -------------------------------------------------------------------------
% 四、主要修订点
% -------------------------------------------------------------------------
% 1. 储槽筒体插值先把角度换算为实际圆周弧长，避免“度”和“米”混用。
% 2. 罐顶异常判据在完整二维网格上执行，使 3×3 邻域过滤真正生效。
% 3. 圆形罐顶积分按理论圆面积归一化，减少方格掩膜带来的面积离散误差。
% 4. 无异常表面不再写入 Anomaly_Summary，避免产生误导性检查建议。
% 5. 增加参数范围、测点边界、重复点、共线点和方法名称等输入校验。
% 6. 冷箱各面二维云图使用统一色标，保证不同表面之间能够直接比较。

clc; % 清空命令行窗口，便于查看本次运行的提示、警告和结果。
close all; % 关闭之前遗留的图窗，避免旧图与本次生成的图混在一起。

baseDir = fileparts(mfilename('fullpath')); % 取得当前 m 文件所在文件夹的绝对路径。

if nargin < 1 % 判断调用函数时是否完全没有提供 inputFile 参数。
    inputFile = locateInputFile(baseDir); % 未提供路径时，在程序目录中自动寻找标准输入文件。
elseif isempty(inputFile) % 判断调用者是否显式传入了空数组、空字符或空字符串。
    inputFile = locateInputFile(baseDir); % 输入为空时仍按默认规则自动寻找 Excel 文件。
else % 进入调用者已经提供输入路径的分支。
    inputText = string(inputFile); % 将字符向量或字符串统一转换成 MATLAB string 类型。
    if ~isscalar(inputText) || ismissing(inputText) || strlength(strtrim(inputText)) == 0 % 检查路径是否为单个非空文本。
        error('inputFile 必须是单个非空 Excel 文件路径。'); % 路径不是单个有效文本时立即停止运行。
    end % 结束输入路径文本合法性判断。
    inputFile = char(strtrim(inputText)); % 去掉路径两端空格并转换为 readtable 可直接使用的字符向量。
end % 结束输入路径的默认定位或显式读取分支。

if ~isfile(inputFile) % 检查指定路径是否确实对应一个现有文件。
    error('找不到输入文件：%s', inputFile); % 文件不存在时给出包含实际路径的明确报错。
end % 结束输入文件存在性检查。

inputInfo = dir(inputFile); % 读取输入文件信息，以获得统一的文件名和文件夹路径。
inputFile = fullfile(inputInfo(1).folder, inputInfo(1).name); % 将相对路径规范化为可追溯的完整路径。
inputDir = inputInfo(1).folder; % 记录输入文件所在目录，后续结果将输出到该目录旁边。
outDir = fullfile(inputDir, 'analysis_results'); % 定义本次 Excel 和 PNG 结果的统一输出目录。

if ~exist(outDir, 'dir') % 判断结果目录是否尚未创建。
    mkdir(outDir); % 创建结果目录；原始输入 Excel 不会被覆盖。
end % 结束结果目录存在性判断。

fprintf('\n============================================================\n'); % 打印运行信息的上边框。
fprintf(' 冷箱及低温储槽绝热性能分析（复核修订版）\n'); % 打印程序名称和版本说明。
fprintf(' 输入文件：%s\n', inputFile); % 打印实际使用的 Excel 完整路径。
fprintf(' 结果目录：%s\n', outDir); % 打印结果文件将要保存的位置。
fprintf(' 计算边界：冷箱不含底面；储槽不含罐底和基础。\n'); % 明确提醒输出不是整台设备全边界总漏热。
fprintf('============================================================\n'); % 打印运行信息的下边框。

try % 开始捕获 Excel 文件、工作表或格式错误，以便给出更容易理解的提示。
    P = readtable(inputFile, 'Sheet', 'Parameters', 'PreserveVariableNames', true); % 读取设备参数并保留原始表头；此写法兼容 MATLAB R2020a。
    CB = readtable(inputFile, 'Sheet', 'ColdBox_Points', 'PreserveVariableNames', true); % 读取冷箱测点并保留原始表头；避免新版专用选项破坏 R2020a 兼容性。
    TK = readtable(inputFile, 'Sheet', 'Tank_Points', 'PreserveVariableNames', true); % 读取储槽测点并保留原始表头；Note 列可有可无。
catch ME % 捕获 readtable 抛出的原始异常对象。
    error('读取输入 Excel 失败。请检查文件是否被占用、工作表名称是否正确。原始信息：%s', ME.message); % 将常见原因和原始报错合并输出。
end % 结束 Excel 读取异常捕获。

parameterColumns = {'Object','DisplayName','Type','Width_m','Depth_m','Height_m','Diameter_m', ... % 定义 Parameters 工作表第一部分必需列。
    'AmbientTemp_C','SurroundingTemp_C','ColdSideTemp_C','Emissivity','ConvCoeff_W_m2K', ... % 定义温度、发射率和对流系数等必需列。
    'ApparentK_W_mK','InsulationThickness_m','TempDropThreshold_C','FluxFactorThreshold', ... % 定义绝热参数和异常阈值等必需列。
    'LatentHeat_kJ_kg','ProductPrice_CNY_t','OperatingDays_y','PrimaryMethod'}; % 定义蒸发折算、价值折算和主方法等必需列。
coldBoxColumns = {'Object','Surface','U_m','V_m','Temp_C'}; % 定义 ColdBox_Points 必需列；Note 为可选列，不参与计算。
tankColumns = {'Object','Zone','Theta_deg','Coord_m','Temp_C'}; % 定义 Tank_Points 必需列；Note 为可选列，不参与计算。

validateColumns(P, parameterColumns, 'Parameters'); % 检查设备参数表是否缺少任何必需列。
validateColumns(CB, coldBoxColumns, 'ColdBox_Points'); % 检查冷箱测点表是否缺少任何必需列。
validateColumns(TK, tankColumns, 'Tank_Points'); % 检查储槽测点表是否缺少任何必需列。

parameterNumericColumns = {'Width_m','Depth_m','Height_m','Diameter_m','AmbientTemp_C', ... % 列出 Parameters 中必须转换为 double 的前一组数值列。
    'SurroundingTemp_C','ColdSideTemp_C','Emissivity','ConvCoeff_W_m2K','ApparentK_W_mK', ... % 列出温度和传热参数数值列。
    'InsulationThickness_m','TempDropThreshold_C','FluxFactorThreshold','LatentHeat_kJ_kg', ... % 列出绝热、阈值和潜热数值列。
    'ProductPrice_CNY_t','OperatingDays_y'}; % 列出产品价格和年运行天数数值列。

P = normalizeNumericColumns(P, parameterNumericColumns, 'Parameters'); % 将设备参数数值列统一转成 double，避免 Excel 文本数字导致运算报错。
CB = normalizeNumericColumns(CB, {'U_m','V_m','Temp_C'}, 'ColdBox_Points'); % 将冷箱坐标和温度统一转成 double。
TK = normalizeNumericColumns(TK, {'Theta_deg','Coord_m','Temp_C'}, 'Tank_Points'); % 将储槽角度、坐标和温度统一转成 double。

validateObjectCatalog(P); % 检查设备编码是否为空或重复，并确保设备类型和方法名称可识别。
warnUnmatchedPointObjects(P, CB, TK); % 提醒用户测点表中是否存在 Parameters 未定义的设备编码。

summaryRows = {}; % 建立空 cell，用于逐台设备累积总漏热和等效蒸发汇总结果。
anomalyRows = {}; % 建立空 cell，用于只累积真正检测到异常的表面或区域。
surfaceRows = {}; % 建立空 cell，用于逐表面累积温度、漏热和异常面积结果。

for i = 1:height(P) % 按 Parameters 的每一行依次分析一台冷箱或储槽。
    p = P(i, :); % 取出当前设备的一整行参数，便于传递给后续局部函数。
    validateParameterRow(p, i); % 对当前设备的尺寸、温度、绝热参数和阈值做范围检查。
    obj = strtrim(string(p.Object(1))); % 读取当前设备唯一编码，例如 ColdBox 或 LOX_Tank。
    displayName = strtrim(string(p.DisplayName(1))); % 读取图表和结果表中使用的显示名称。
    objType = upper(strtrim(string(p.Type(1)))); % 读取并统一设备类型大小写，合法值为 BOX 或 TANK。
    fprintf('\n正在分析：%s (%s)\n', char(displayName), char(obj)); % 在命令行打印当前处理进度。

    if objType == "BOX" % 判断当前参数行是否代表冷箱。
        objectMask = strcmpi(strtrim(string(CB.Object)), obj); % 在冷箱测点表中寻找同一设备编码的全部行。
        pts = CB(objectMask, :); % 提取属于当前冷箱的测温点子表。
        if isempty(pts) % 判断当前冷箱是否完全没有测温点。
            warning('%s 没有冷箱测温点，已跳过。', char(displayName)); % 无测点时提醒用户并跳过该设备。
            continue; % 直接进入 Parameters 的下一行。
        end % 结束冷箱测点是否为空的判断。
        [objSummary, objAnomaly, objSurface] = analyzeColdBox(p, pts, outDir); % 执行冷箱五个可测外表面的完整分析。
    elseif objType == "TANK" % 判断当前参数行是否代表低温储槽。
        objectMask = strcmpi(strtrim(string(TK.Object)), obj); % 在储槽测点表中寻找同一设备编码的全部行。
        pts = TK(objectMask, :); % 提取属于当前储槽的筒体和罐顶测温点。
        if isempty(pts) % 判断当前储槽是否完全没有测温点。
            warning('%s 没有储槽测温点，已跳过。', char(displayName)); % 无测点时提醒用户并跳过该设备。
            continue; % 直接进入 Parameters 的下一行。
        end % 结束储槽测点是否为空的判断。
        [objSummary, objAnomaly, objSurface] = analyzeTank(p, pts, outDir); % 执行储槽筒体和罐顶的完整分析。
    else % 进入理论上不应出现的未知设备类型分支。
        error('对象 %s 的 Type=%s 无法识别。', char(obj), char(objType)); % 用明确报错阻止未知类型被静默忽略。
    end % 结束 BOX/TANK 类型分支。

    summaryRows = [summaryRows; objSummary]; %#ok<AGROW> % 把当前设备的一行总结果追加到汇总 cell。
    anomalyRows = [anomalyRows; objAnomaly]; %#ok<AGROW> % 把当前设备实际存在的异常行追加到异常汇总 cell。
    surfaceRows = [surfaceRows; objSurface]; %#ok<AGROW> % 把当前设备各表面结果追加到表面结果 cell。
end % 结束对 Parameters 全部设备的循环分析。

if isempty(summaryRows) % 判断是否由于无测点或输入错误而没有产生任何有效设备结果。
    error('没有可输出的有效设备结果，请检查 Parameters 与测点表中的 Object 是否一致。'); % 无有效结果时停止，避免生成看似正常的空文件。
end % 结束有效结果存在性检查。

summaryNames = {'Object','DisplayName','Type','PrimaryMethod','SurfaceArea_m2', ... % 定义设备汇总表的身份、方法和纳入面积列。
    'HeatLoss_Surface_kW','HeatLoss_Conduction_kW','PrimaryHeatLoss_kW', ... % 定义两种漏热量和主漏热量列。
    'AnomalyArea_m2','AnomalyArea_pct','AnomalyHeat_kW', ... % 定义异常面积、占比和异常区主方法漏热量列。
    'Evaporation_t_day','AnnualProductLoss_t','AnnualValueLoss_CNY'}; % 定义储槽理论等效蒸发和价值折算列。
surfaceNames = {'Object','DisplayName','SurfaceZone','Area_m2','MeanTemp_C','MinTemp_C','MaxTemp_C', ... % 定义表面结果中的设备、区域、面积和温度统计列。
    'HeatLoss_Surface_kW','HeatLoss_Conduction_kW','PrimaryHeatLoss_kW', ... % 定义每个表面的两种漏热量和主漏热量列。
    'AnomalyArea_m2','AnomalyArea_pct','AnomalyHeat_kW','FluxThreshold_W_m2','TempThreshold_C'}; % 定义异常面积、异常漏热和两个异常阈值列。
anomalyNames = {'Object','DisplayName','SurfaceZone','PeakCoordinate1','PeakCoordinate2', ... % 定义异常设备、区域及代表性异常位置坐标列。
    'Coordinate1Meaning','Coordinate2Meaning','MinTemp_C','MaxFlux_W_m2', ... % 定义坐标物理含义、异常区最低温度和最大外表面热流列。
    'AnomalyArea_m2','AnomalyHeat_kW','SuggestedCheck'}; % 定义异常规模和现场复核建议列。

Summary = rowsToTable(summaryRows, summaryNames); % 将设备汇总 cell 转换成带固定列名的 table。
SurfaceResults = rowsToTable(surfaceRows, surfaceNames); % 将表面结果 cell 转换成带固定列名的 table。
AnomalySummary = rowsToTable(anomalyRows, anomalyNames); % 将真实异常 cell 转换成带固定列名的 table。

resultFile = fullfile(outDir, 'insulation_analysis_results.xlsx'); % 定义最终结果工作簿的完整路径。

if isfile(resultFile) % 判断上一次运行生成的同名结果表是否仍然存在。
    try % 捕获结果表被 Excel 占用时的删除失败。
        delete(resultFile); % 删除旧结果表，避免旧工作表或旧行残留到本次结果中。
    catch ME % 捕获 delete 抛出的异常对象。
        error('无法覆盖旧结果文件，请先关闭 Excel 中的 %s。原始信息：%s', resultFile, ME.message); % 给出关闭占用文件的明确处理办法。
    end % 结束旧结果文件删除异常捕获。
end % 结束旧结果文件存在性判断。

writetable(Summary, resultFile, 'Sheet', 'Summary'); % 把每台设备的总体结果写入 Summary 工作表。
writetable(SurfaceResults, resultFile, 'Sheet', 'Surface_Results'); % 把逐表面结果写入 Surface_Results 工作表。
writetable(AnomalySummary, resultFile, 'Sheet', 'Anomaly_Summary'); % 把真实异常区域写入 Anomaly_Summary 工作表。

makeCombinedSummaryFigure(Summary, outDir); % 生成冷箱和各储槽的漏热、异常面积及价值损失汇总图。

fprintf('\n分析完成。\n'); % 提示全部设备计算和文件输出已经结束。
fprintf('结果目录：%s\n', outDir); % 再次打印 PNG 和 Excel 所在目录，便于用户查找。
fprintf('结果表：%s\n\n', resultFile); % 打印最终结果工作簿的完整路径。
disp(Summary); % 在命令行显示设备汇总表，便于运行后立即检查主要结果。
end % 结束主函数 coldbox_tank_insulation_analysis_commented。

%% 冷箱分析
function [summaryRow, anomalyRows, surfaceRows] = analyzeColdBox(p, pts, outDir) % 定义单台冷箱分析函数。
% ANALYZECOLDBOX 计算一个冷箱北、南、东、西和顶部五个可测外表面。

obj = strtrim(string(p.Object(1))); % 读取冷箱唯一编码，用于筛选、表格和输出文件名。
name = strtrim(string(p.DisplayName(1))); % 读取冷箱显示名称，用于图标题和结果表。
W = p.Width_m(1); % 读取冷箱宽度，单位为 m。
D = p.Depth_m(1); % 读取冷箱深度，单位为 m。
H = p.Height_m(1); % 读取冷箱高度，单位为 m。
surfaces = ["North","South","East","West","Top"]; % 定义程序支持的五个冷箱外表面；不含底面。
method = normalizePrimaryMethod(p.PrimaryMethod(1)); % 把主方法规范为 Surface 或 Conduction。

warnUnknownLabels(pts.Surface, surfaces, sprintf('%s 的 Surface', char(name))); % 提醒用户是否存在拼写错误而被忽略的面名。

maps = struct(); % 建立结构体，用于保存各面网格、温度、主热流和异常掩膜。
totalArea = 0; % 初始化纳入计算的冷箱外表面总面积，单位为 m²。
totalQsurf = 0; % 初始化外表面换热法总漏热量，单位为 W。
totalQcond = 0; % 初始化等效导热法总漏热量，单位为 W。
totalPrimary = 0; % 初始化主方法总漏热量，单位为 W。
totalAnomArea = 0; % 初始化异常区域总面积，单位为 m²。
totalAnomQ = 0; % 初始化异常区域主方法漏热量，单位为 W。
anomalyRows = {}; % 初始化当前冷箱实际异常区域的输出行。
surfaceRows = {}; % 初始化当前冷箱各表面的输出行。

for s = 1:numel(surfaces) % 按定义顺序逐面处理 North、South、East、West 和 Top。
    face = surfaces(s); % 取得本次循环正在处理的表面名称。
    faceMask = strcmpi(strtrim(string(pts.Surface)), face); % 在当前冷箱测点中筛选对应表面。
    fpts = pts(faceMask, :); % 取得当前表面的全部离散测温点。

    if isempty(fpts) % 判断当前表面是否缺少全部测点。
        warning('%s 缺少 %s 面数据，该面不计入面积和漏热量。', char(name), char(face)); % 明确说明缺面会缩小计算边界。
        continue; % 跳过当前表面并继续分析下一面。
    end % 结束当前表面测点存在性判断。

    [L1, L2] = coldBoxFaceSize(face, W, D, H); % 根据面名取得局部 U、V 两个方向的实际长度。
    context = sprintf('%s-%s面', char(name), char(face)); % 组合当前表面的中文错误提示上下文。
    [u, v, T] = interpolateRectangle(fpts.U_m, fpts.V_m, fpts.Temp_C, L1, L2, 100, 120, context); % 将离散温度点插值到规则矩形网格。
    [qSurf, qCond, qPrimary, method] = calculateFlux(T, p, "Flat", NaN); % 计算外表面换热、平壁等效导热和主方法热流密度。
    [mask, qThr, tThr] = detectAnomaly(T, qSurf, p, false); % 用外表面热流和低温阈值识别非周期矩形表面的异常区。

    area = L1 * L2; % 计算当前矩形表面的理论面积，单位为 m²。
    Qs = integrateRect(u, v, qSurf); % 对外表面换热法热流密度积分，得到当前面漏热量 W。
    Qc = integrateRect(u, v, qCond); % 对等效导热法热流密度积分，得到当前面漏热量 W。
    Qp = integrateRect(u, v, qPrimary); % 对主方法热流密度积分，得到当前面主漏热量 W。
    anomArea = integrateRect(u, v, double(mask)); % 对 0/1 异常掩膜积分，得到异常面积 m²。
    anomQ = integrateRect(u, v, qPrimary .* double(mask)); % 只对异常区域的主方法热流密度积分，得到异常漏热量 W。

    maps.(char(face)) = struct('u', u, 'v', v, 'T', T, 'q', qPrimary, 'qSurface', qSurf, ... % 保存当前面坐标、温度、主热流和外表面热流。
        'mask', mask, 'L1', L1, 'L2', L2, 'qThreshold', qThr, ... % 保存异常掩膜、面尺寸和热流阈值。
        'tempThreshold', tThr, 'method', method); % 保存温度阈值和主方法名称。

    totalArea = totalArea + area; % 把当前面面积累加到冷箱纳入计算的总面积。
    totalQsurf = totalQsurf + Qs; % 把当前面外表面换热法漏热量累加到总量。
    totalQcond = totalQcond + Qc; % 把当前面等效导热法漏热量累加到总量。
    totalPrimary = totalPrimary + Qp; % 把当前面主方法漏热量累加到总量。
    totalAnomArea = totalAnomArea + anomArea; % 把当前面异常面积累加到总异常面积。
    totalAnomQ = totalAnomQ + anomQ; % 把当前面异常区主漏热量累加到总异常漏热。

    if any(mask(:)) % 只有当前表面真实存在异常网格时才生成异常汇总行。
        [peak1, peak2, minT, maxQ] = peakLocationRect(u, v, T, qSurf, mask); % 定位异常区最大外表面热流点，并统计异常区最低温度。
        suggestion = coldBoxSuggestion(face, peak2, H); % 根据异常面和高度给出初步现场复核方向。
        anomalyRows(end + 1, :) = {char(obj), char(name), char(face), peak1, peak2, ... %#ok<AGROW> % 写入设备、面名和代表性异常坐标。
            'U_m', 'V_m', minT, maxQ, anomArea, anomQ / 1000, char(suggestion)}; % 写入坐标含义、异常规模及检查建议。
    end % 结束当前面是否存在异常的判断。

    meanTemp = mean(T(:), 'omitnan'); % 计算当前面插值温度场的面积网格平均值，单位为 °C。
    minTemp = min(T(:), [], 'omitnan'); % 计算当前面插值温度场的最低温度，单位为 °C。
    maxTemp = max(T(:), [], 'omitnan'); % 计算当前面插值温度场的最高温度，单位为 °C。
    anomalyPct = 100 * anomArea / area; % 计算当前面异常面积占该面理论面积的百分比。
    surfaceRows(end + 1, :) = {char(obj), char(name), char(face), area, meanTemp, minTemp, maxTemp, ... %#ok<AGROW> % 写入当前面的身份、面积和温度统计。
        Qs / 1000, Qc / 1000, Qp / 1000, anomArea, anomalyPct, anomQ / 1000, qThr, tThr}; % 写入 kW 漏热量、异常规模及阈值。
end % 结束冷箱五个可测外表面的循环。

if totalArea <= 0 % 判断是否所有支持表面都因缺少数据而被跳过。
    error('%s 没有可计算的 North/South/East/West/Top 表面。', char(name)); % 阻止输出面积为零的无效冷箱结果。
end % 结束冷箱有效计算面积判断。

plotColdBoxAtlas(maps, name, 'T', fullfile(outDir, [safeName(obj) '_01_temperature_atlas.png'])); % 输出五面统一色标的二维温度云图。
plotColdBoxAtlas(maps, name, 'q', fullfile(outDir, [safeName(obj) '_02_heatflux_atlas.png'])); % 输出五面统一色标的二维主方法热流云图。
plotColdBoxAtlas(maps, name, 'mask', fullfile(outDir, [safeName(obj) '_03_anomaly_atlas.png'])); % 输出五面二维异常区域图。
plotColdBox3D(maps, name, W, D, H, 'T', fullfile(outDir, [safeName(obj) '_04_temperature_3D.png'])); % 输出冷箱三维外表面温度云图。
plotColdBox3D(maps, name, W, D, H, 'q', fullfile(outDir, [safeName(obj) '_05_heatflux_3D.png'])); % 输出冷箱三维外表面主方法热流云图。

anomPct = 100 * totalAnomArea / totalArea; % 计算异常面积占本程序纳入冷箱外表面面积的百分比。
summaryRow = {char(obj), char(name), 'BOX', char(method), totalArea, totalQsurf / 1000, ... % 写入冷箱身份、方法、面积和外表面法漏热量。
    totalQcond / 1000, totalPrimary / 1000, totalAnomArea, anomPct, totalAnomQ / 1000, ... % 写入导热法、主方法和异常结果。
    NaN, NaN, NaN}; % 冷箱不做液体蒸发和产品价值折算，因此后三列写 NaN。
end % 结束 analyzeColdBox 函数。

%% 储槽分析
function [summaryRow, anomalyRows, surfaceRows] = analyzeTank(p, pts, outDir) % 定义单台低温储槽分析函数。
% ANALYZETANK 计算一台低温储槽筒体和罐顶两个可测外表面。
% 筒体使用圆周弧长 s 与高度 z 插值，并按 dA=R*dtheta*dz 积分。
% 罐顶使用极坐标测点转 x-y 平面，并按圆形平顶面积积分。

obj = strtrim(string(p.Object(1))); % 读取储槽唯一编码，用于结果表和输出文件名。
name = strtrim(string(p.DisplayName(1))); % 读取储槽显示名称，用于图标题和提示信息。
D = p.Diameter_m(1); % 读取储槽保温外表面直径，单位为 m。
H = p.Height_m(1); % 读取储槽筒体计算高度，单位为 m。
R = D / 2; % 由外径计算储槽保温外表面半径，单位为 m。
zones = ["Shell","Roof"]; % 定义程序支持的储槽区域；不包含罐底和基础。
method = normalizePrimaryMethod(p.PrimaryMethod(1)); % 把主方法规范为 Surface 或 Conduction。

warnUnknownLabels(pts.Zone, zones, sprintf('%s 的 Zone', char(name))); % 提醒用户是否存在拼写错误而被忽略的区域名。

maps = struct(); % 建立结构体，用于保存筒体和罐顶的网格、温度、热流及异常掩膜。
totalArea = 0; % 初始化纳入计算的储槽外表面总面积，单位为 m²。
totalQsurf = 0; % 初始化外表面换热法总漏热量，单位为 W。
totalQcond = 0; % 初始化等效导热法总漏热量，单位为 W。
totalPrimary = 0; % 初始化主方法总漏热量，单位为 W。
totalAnomArea = 0; % 初始化异常区域总面积，单位为 m²。
totalAnomQ = 0; % 初始化异常区域主方法漏热量，单位为 W。
anomalyRows = {}; % 初始化当前储槽实际异常区域的输出行。
surfaceRows = {}; % 初始化当前储槽筒体和罐顶的输出行。

for zidx = 1:numel(zones) % 依次分析筒体 Shell 和罐顶 Roof。
    zone = zones(zidx); % 取得本次循环正在处理的储槽区域名称。
    zoneMask = strcmpi(strtrim(string(pts.Zone)), zone); % 在当前储槽测点中筛选对应区域。
    zpts = pts(zoneMask, :); % 取得当前区域的全部离散测温点。

    if isempty(zpts) % 判断当前区域是否缺少全部测点。
        warning('%s 缺少 %s 数据，该区域不计入面积和漏热量。', char(name), char(zone)); % 明确说明缺区会缩小计算边界。
        continue; % 跳过当前区域并继续分析下一区域。
    end % 结束当前区域测点存在性判断。

    context = sprintf('%s-%s', char(name), char(zone)); % 组合当前储槽区域的错误提示上下文。

    if zone == "Shell" % 判断当前区域是否为圆柱筒体。
        [theta, z, T] = interpolateCylinderShell(zpts.Theta_deg, zpts.Coord_m, zpts.Temp_C, R, H, 181, 120, context); % 用圆周弧长和高度重构筒体温度场。
        [qSurf, qCond, qPrimary, method] = calculateFlux(T, p, "CylinderShell", R); % 计算筒体外表面换热、圆柱导热和主方法热流密度。
        [mask, qThr, tThr] = detectAnomaly(T, qSurf, p, true); % 用周期列邻域过滤识别跨越 0°/360° 接缝的筒体异常区。
        area = pi * D * H; % 按 A=pi*D*H 计算筒体理论外表面积，单位为 m²。
        Qs = integrateCylinderShell(theta, z, qSurf, R); % 对筒体外表面换热法热流密度积分，得到漏热量 W。
        Qc = integrateCylinderShell(theta, z, qCond, R); % 对筒体圆柱导热法热流密度积分，得到漏热量 W。
        Qp = integrateCylinderShell(theta, z, qPrimary, R); % 对筒体主方法热流密度积分，得到主漏热量 W。
        anomArea = integrateCylinderShell(theta, z, double(mask), R); % 对筒体异常掩膜积分，得到异常面积 m²。
        anomQ = integrateCylinderShell(theta, z, qPrimary .* double(mask), R); % 对筒体异常区域主热流积分，得到异常漏热量 W。
        maps.Shell = struct('theta', theta, 'z', z, 'T', T, 'q', qPrimary, ... % 保存筒体角度、高度、温度和主方法热流场。
            'qSurface', qSurf, 'mask', mask, 'qThreshold', qThr, ... % 保存筒体外表面热流、异常掩膜和热流阈值。
            'tempThreshold', tThr, 'method', method); % 保存筒体温度阈值和主方法名称。
        coordinate1Meaning = 'Theta_deg'; % 定义筒体异常位置第一坐标为周向角度。
        coordinate2Meaning = 'Height_m'; % 定义筒体异常位置第二坐标为距底部高度。
    else % 进入圆形平罐顶 Roof 的处理分支。
        [x, y, T, valid] = interpolateTankRoof(zpts.Theta_deg, zpts.Coord_m, zpts.Temp_C, R, 141, context); % 将极坐标测点转换并插值到圆形 x-y 网格。
        [qSurf, qCond, qPrimary, method] = calculateFlux(T, p, "Flat", NaN); % 计算罐顶外表面换热、平壁导热和主方法热流密度。
        qSurf(~valid) = NaN; % 将圆形罐顶外部的外表面热流设为 NaN，使其不参与判断和统计。
        qCond(~valid) = NaN; % 将圆形罐顶外部的等效导热热流设为 NaN。
        qPrimary(~valid) = NaN; % 将圆形罐顶外部的主方法热流设为 NaN。
        [mask, qThr, tThr] = detectAnomaly(T, qSurf, p, false); % 在完整二维罐顶网格上执行阈值判断和 3×3 空间去噪。
        mask(~valid) = false; % 再次强制圆形有效区域外的异常标志为 false。
        area = pi * R ^ 2; % 按 A=pi*R² 计算平罐顶理论面积；拱顶需另用实际展开面积修正。
        Qs = integrateTankRoof(x, y, qSurf, valid, area); % 对罐顶外表面换热热流积分并按理论圆面积归一化。
        Qc = integrateTankRoof(x, y, qCond, valid, area); % 对罐顶等效导热热流积分并按理论圆面积归一化。
        Qp = integrateTankRoof(x, y, qPrimary, valid, area); % 对罐顶主方法热流积分并按理论圆面积归一化。
        anomArea = integrateTankRoof(x, y, double(mask), valid, area); % 对罐顶异常掩膜积分并按理论圆面积归一化。
        anomQ = integrateTankRoof(x, y, qPrimary .* double(mask), valid, area); % 对罐顶异常区域主热流积分并按理论圆面积归一化。
        maps.Roof = struct('x', x, 'y', y, 'T', T, 'q', qPrimary, ... % 保存罐顶 x-y 坐标、温度和主方法热流场。
            'qSurface', qSurf, 'mask', mask, 'valid', valid, ... % 保存罐顶外表面热流、异常掩膜和圆形有效区域。
            'qThreshold', qThr, 'tempThreshold', tThr, 'method', method); % 保存罐顶异常阈值和主方法名称。
        coordinate1Meaning = 'X_m'; % 定义罐顶异常位置第一坐标为相对中心的 x 坐标。
        coordinate2Meaning = 'Y_m'; % 定义罐顶异常位置第二坐标为相对中心的 y 坐标。
    end % 结束筒体与罐顶的分支计算。

    totalArea = totalArea + area; % 把当前区域面积累加到储槽纳入计算的总面积。
    totalQsurf = totalQsurf + Qs; % 把当前区域外表面换热法漏热量累加到总量。
    totalQcond = totalQcond + Qc; % 把当前区域等效导热法漏热量累加到总量。
    totalPrimary = totalPrimary + Qp; % 把当前区域主方法漏热量累加到总量。
    totalAnomArea = totalAnomArea + anomArea; % 把当前区域异常面积累加到总异常面积。
    totalAnomQ = totalAnomQ + anomQ; % 把当前区域异常主漏热量累加到总异常漏热。

    if any(mask(:)) % 只有当前区域真实存在异常网格时才生成异常汇总行。
        if zone == "Shell" % 判断当前异常是否位于筒体展开图。
            [peak1, peak2, minT, maxQ] = peakLocationRect(theta, z, T, qSurf, mask); % 定位筒体异常区最大外表面热流点。
        else % 进入罐顶异常位置定位分支。
            [peak1, peak2, minT, maxQ] = peakLocationRoof(x, y, T, qSurf, mask); % 定位罐顶异常区最大外表面热流点。
        end % 结束筒体或罐顶异常位置定位分支。
        suggestion = tankSuggestion(zone, peak2, H); % 根据区域和高度给出初步现场复核方向。
        anomalyRows(end + 1, :) = {char(obj), char(name), char(zone), peak1, peak2, ... %#ok<AGROW> % 写入设备、区域和代表性异常坐标。
            coordinate1Meaning, coordinate2Meaning, minT, maxQ, anomArea, ... % 写入坐标含义、异常区最低温度、最大外表面热流和面积。
            anomQ / 1000, char(suggestion)}; % 把异常漏热转换为 kW 并写入检查建议。
    end % 结束当前区域是否存在异常的判断。

    meanTemp = mean(T(:), 'omitnan'); % 计算当前区域插值温度场的平均值，单位为 °C。
    minTemp = min(T(:), [], 'omitnan'); % 计算当前区域插值温度场的最低温度，单位为 °C。
    maxTemp = max(T(:), [], 'omitnan'); % 计算当前区域插值温度场的最高温度，单位为 °C。
    anomalyPct = 100 * anomArea / area; % 计算当前区域异常面积占该区域理论面积的百分比。
    surfaceRows(end + 1, :) = {char(obj), char(name), char(zone), area, meanTemp, minTemp, maxTemp, ... %#ok<AGROW> % 写入当前区域的身份、面积和温度统计。
        Qs / 1000, Qc / 1000, Qp / 1000, anomArea, anomalyPct, anomQ / 1000, qThr, tThr}; % 写入 kW 漏热量、异常规模及阈值。
end % 结束储槽筒体和罐顶的循环。

if totalArea <= 0 % 判断是否筒体和罐顶都因缺少数据而未参与计算。
    error('%s 没有可计算的 Shell 或 Roof 区域。', char(name)); % 阻止输出面积为零的无效储槽结果。
end % 结束储槽有效计算面积判断。

plotTankOverview(maps, name, fullfile(outDir, [safeName(obj) '_01_overview.png'])); % 输出筒体和罐顶的二维温度、主热流和异常六联图。
plotTank3D(maps, name, D, H, 'T', fullfile(outDir, [safeName(obj) '_02_temperature_3D.png'])); % 输出储槽三维外表面温度云图。
plotTank3D(maps, name, D, H, 'q', fullfile(outDir, [safeName(obj) '_03_heatflux_3D.png'])); % 输出储槽三维外表面主方法热流云图。

latent = p.LatentHeat_kJ_kg(1); % 读取液体汽化潜热，单位为 kJ/kg。
days = p.OperatingDays_y(1); % 读取年运行天数，单位为 day/year。
price = p.ProductPrice_CNY_t(1); % 读取产品价格，单位为 CNY/t。
evap_t_day = totalPrimary / (latent * 1000) * 86400 / 1000; % 用 Q/Lv 把 W 换算为理论等效蒸发量 t/day。
annualLoss_t = evap_t_day * days; % 计算按给定年运行天数折算的理论等效年蒸发量 t/year。
annualValue = annualLoss_t * price; % 计算按给定产品价格折算的理论等效年价值 CNY/year。
anomPct = 100 * totalAnomArea / totalArea; % 计算异常面积占本程序纳入储槽外表面面积的百分比。

summaryRow = {char(obj), char(name), 'TANK', char(method), totalArea, totalQsurf / 1000, ... % 写入储槽身份、方法、纳入面积和外表面法漏热量。
    totalQcond / 1000, totalPrimary / 1000, totalAnomArea, anomPct, totalAnomQ / 1000, ... % 写入导热法、主方法和异常结果。
    evap_t_day, annualLoss_t, annualValue}; % 写入仅基于 Shell+Roof 的理论等效蒸发和价值折算。
end % 结束 analyzeTank 函数。

%% 空间插值函数
function [uGrid, vGrid, T] = interpolateRectangle(u, v, temp, L1, L2, nu, nv, context) % 定义矩形表面散点插值函数。
% INTERPOLATERECTANGLE 将矩形表面的离散温度点插值到规则网格。

[u, v, temp] = cleanPoints(u, v, temp, context); % 转换数值、删除无效点并合并完全重复坐标。
u = validateAndClampRange(u, 0, L1, sprintf('%s 的 U_m', context)); % 检查 U 坐标是否位于当前表面实际长度内。
v = validateAndClampRange(v, 0, L2, sprintf('%s 的 V_m', context)); % 检查 V 坐标是否位于当前表面实际长度内。
validateScatteredGeometry(u, v, temp, context); % 检查有效点数是否足够且是否存在共线退化。

F = scatteredInterpolant(u, v, temp, 'natural', 'nearest'); % 创建自然邻域插值器，并用最近邻填充凸包外区域。
uGrid = linspace(0, L1, nu); % 在局部 U 方向生成从 0 到 L1 的规则坐标向量。
vGrid = linspace(0, L2, nv); % 在局部 V 方向生成从 0 到 L2 的规则坐标向量。
[U, V] = meshgrid(uGrid, vGrid); % 把一维坐标展开为二维规则网格矩阵。
T = F(U, V); % 在二维规则网格上计算插值后的外表面温度，单位为 °C。
end % 结束 interpolateRectangle 函数。

function [thetaGrid, zGrid, T] = interpolateCylinderShell(theta, z, temp, R, H, nt, nz, context) % 定义圆柱筒体周期插值函数。
% INTERPOLATECYLINDERSHELL 重构储槽筒体的周向角度-高度温度场。
% 插值坐标使用实际圆周弧长 s=R*theta_rad，而不是直接使用角度数值。

[theta, z, temp] = cleanRawPoints(theta, z, temp, context); % 转换数值并删除 NaN/Inf，但暂不合并 0° 和 360°。
theta = mod(theta, 360); % 把任意正负角度统一映射到 [0,360) 范围。
[theta, z, temp] = deduplicateXY(theta, z, temp); % 合并模运算后重合的 0°/360° 等重复测点并取平均温度。
z = validateAndClampRange(z, 0, H, sprintf('%s 的 Coord_m/Height_m', context)); % 检查筒体高度坐标是否位于 0 到 H。

if numel(unique(theta)) < 2 % 判断周向是否至少存在两个不同角度。
    error('%s 至少需要两个不同的 Theta_deg 才能重构筒体周向温度场。', context); % 周向信息不足时停止计算。
end % 结束筒体不同角度数量检查。

if numel(unique(z)) < 2 % 判断高度方向是否至少存在两个不同位置。
    error('%s 至少需要两个不同高度的测点才可以重构筒体温度场。', context); % 高度信息不足时停止计算。
end % 结束筒体不同高度数量检查。

s = R .* deg2rad(theta); % 把周向角度转换为外表面实际弧长坐标，单位为 m。
circumference = 2 * pi * R; % 计算储槽外表面一周的周长，单位为 m。
sExtended = [s - circumference; s; s + circumference]; % 将测点向左右各复制一周以实现周期插值。
zExtended = [z; z; z]; % 为三组周向周期测点复制对应的高度坐标。
tempExtended = [temp; temp; temp]; % 为三组周向周期测点复制对应的温度。
validateScatteredGeometry(sExtended, zExtended, tempExtended, context); % 检查周期扩展后的插值点是否仍为有效二维分布。

F = scatteredInterpolant(sExtended, zExtended, tempExtended, 'natural', 'nearest'); % 建立弧长-高度自然邻域插值器。
sGrid = linspace(0, circumference, nt); % 生成包含首尾接缝的一周规则弧长坐标。
zGrid = linspace(0, H, nz); % 生成从罐底到筒体顶部的规则高度坐标。
[S, Z] = meshgrid(sGrid, zGrid); % 把弧长和高度展开成二维插值网格。
T = F(S, Z); % 在弧长-高度网格上计算筒体外表面温度场。
T(:, end) = T(:, 1); % 强制 360° 最后一列等于 0° 第一列，保证周向闭合。
thetaGrid = rad2deg(sGrid ./ R); % 把输出弧长坐标重新转换为便于读图的 0° 到 360° 角度。
end % 结束 interpolateCylinderShell 函数。

function [xGrid, yGrid, T, valid] = interpolateTankRoof(theta, r, temp, R, n, context) % 定义圆形罐顶插值函数。
% INTERPOLATETANKROOF 将罐顶极坐标测点转换为圆形 x-y 温度场。

[theta, r, temp] = cleanRawPoints(theta, r, temp, context); % 转换数值并删除角度、半径或温度中的 NaN/Inf。
r = validateAndClampRange(r, 0, R, sprintf('%s 的 Coord_m/Radius_m', context)); % 检查径向距离是否位于罐顶中心到外缘之间。
theta = mod(theta, 360); % 把任意正负极角统一映射到 [0,360) 范围。
x = r .* cosd(theta); % 用 x=r*cos(theta) 把极坐标转换为直角坐标 x，单位为 m。
y = r .* sind(theta); % 用 y=r*sin(theta) 把极坐标转换为直角坐标 y，单位为 m。
[x, y, temp] = deduplicateXY(x, y, temp); % 合并中心点等转换后重合的坐标并取多次测温平均值。
validateScatteredGeometry(x, y, temp, context); % 检查罐顶有效点是否足够且不共线。

F = scatteredInterpolant(x, y, temp, 'natural', 'nearest'); % 建立罐顶 x-y 自然邻域插值器，并对凸包外使用最近邻。
axisGrid = linspace(-R, R, n); % 在 -R 到 R 范围生成正方形规则坐标向量。
[xGrid, yGrid] = meshgrid(axisGrid, axisGrid); % 把一维坐标展开为覆盖整个罐顶的正方形网格。
valid = (xGrid .^ 2 + yGrid .^ 2) <= R ^ 2; % 建立圆形罐顶有效区域掩膜。
T = F(xGrid, yGrid); % 在整个正方形网格上计算插值温度。
T(~valid) = NaN; % 将圆形罐顶外部网格设为 NaN，使其不参与计算和绘图。
end % 结束 interpolateTankRoof 函数。

%% 热流密度、异常识别与面积积分
function [qSurf, qCond, qPrimary, method] = calculateFlux(T, p, geometry, outerRadius) % 定义两种热流密度计算及主方法选择函数。
% CALCULATEFLUX 根据外表面温度场计算外表面换热法和等效导热法热流密度。
% 本程序统一规定“环境传入低温设备”为热流正方向，单位均为 W/m²。

sigma = 5.670374419e-8; % 定义 Stefan-Boltzmann 常数，单位为 W/(m²·K^4)。
Tamb = p.AmbientTemp_C(1); % 读取环境空气温度，单位为 °C。
Tsur = p.SurroundingTemp_C(1); % 读取等效辐射环境温度，单位为 °C。
Tcold = p.ColdSideTemp_C(1); % 读取绝热层冷侧等效温度，单位为 °C。
h = p.ConvCoeff_W_m2K(1); % 读取外表面对流换热系数，单位为 W/(m²·K)。
emissivity = p.Emissivity(1); % 读取外护板有效发射率，无量纲且应位于 0 到 1。
kApp = p.ApparentK_W_mK(1); % 读取整体绝热结构表观导热系数，单位为 W/(m·K)。
delta = p.InsulationThickness_m(1); % 读取等效绝热厚度，单位为 m。

surfaceK = T + 273.15; % 把外表面温度由 °C 转换为绝对温度 K，用于四次方辐射计算。
surroundingK = Tsur + 273.15; % 把等效辐射环境温度由 °C 转换为绝对温度 K。
qConv = h .* (Tamb - T); % 计算环境空气向低温外表面的对流热流密度。
qRad = emissivity .* sigma .* (surroundingK .^ 4 - surfaceK .^ 4); % 计算环境辐射面向低温外表面的净辐射热流密度。
qSurfRaw = qConv + qRad; % 把对流和辐射相加，得到未截断的外表面净吸热热流密度。
qSurf = qSurfRaw; % 复制原始外表面热流，后续只对负值执行截断。
qSurf(qSurf < 0) = 0; % 将太阳照射或测温误差造成的负值截为 0，不把它解释成负漏热。

geometryText = string(geometry); % 把几何类型统一转换为 string，便于不区分大小写比较。

if strcmpi(geometryText, "CylinderShell") % 判断当前表面是否为储槽圆柱筒体。
    innerRadius = outerRadius - delta; % 由外半径和绝热厚度估算绝热层冷侧半径。
    cylindricalResistanceLength = outerRadius * log(outerRadius / innerRadius); % 计算折算到外表面热流密度的圆柱导热几何分母。
    qCond = kApp .* (T - Tcold) ./ cylindricalResistanceLength; % 用圆柱稳态导热关系计算外表面等效导热热流密度。
else % 进入冷箱平壁或储槽平罐顶的等效导热分支。
    qCond = kApp .* (T - Tcold) ./ delta; % 用一维平壁近似计算等效导热热流密度。
end % 结束圆柱和平壁导热几何分支。

qCond(qCond < 0) = 0; % 将冷侧温度设置不当等原因造成的负等效导热热流截为 0。
method = normalizePrimaryMethod(p.PrimaryMethod(1)); % 对主方法名称做严格规范化，拼写错误将直接报错。

if method == "Conduction" % 判断用户是否选择等效导热法作为主漏热结果。
    qPrimary = qCond; % 把等效导热热流场指定为主热流场。
else % 进入外表面换热法作为主结果的分支。
    qPrimary = qSurf; % 把对流加辐射热流场指定为主热流场。
end % 结束主方法选择分支。
end % 结束 calculateFlux 函数。

function [mask, qThreshold, tempThreshold] = detectAnomaly(T, qSurface, p, periodicColumns) % 定义异常冷斑识别函数。
% DETECTANOMALY 使用高外表面吸热热流或低外表面温度联合识别异常冷斑。
% 热流阈值=max(F*中位热流, 中位热流+3*稳健标准差)。
% 温度阈值=中位温度-用户设定温降。

valid = isfinite(T) & isfinite(qSurface); % 建立温度和外表面热流同时为有限值的有效网格掩膜。

if nnz(valid) < 3 % 判断有效网格数量是否足以计算稳健统计量。
    error('异常识别至少需要 3 个有效温度-热流网格。'); % 有效点过少时停止，避免输出无意义阈值。
end % 结束异常识别有效网格数量检查。

temperatureValues = T(valid); % 提取有效区域的全部温度值。
fluxValues = qSurface(valid); % 提取有效区域的全部外表面热流值。
medianTemperature = median(temperatureValues); % 计算温度中位数，降低少量离群点对基准的影响。
medianFlux = median(fluxValues); % 计算外表面热流中位数，作为正常热流水平基准。
medianAbsoluteDeviation = median(abs(fluxValues - medianFlux)); % 计算热流的绝对中位差 MAD。
robustSigma = 1.4826 * medianAbsoluteDeviation; % 把正态分布下的 MAD 换算成近似稳健标准差。
factor = p.FluxFactorThreshold(1); % 读取热流倍数阈值 F。
temperatureDrop = p.TempDropThreshold_C(1); % 读取相对中位温度的冷斑温降阈值，单位为 °C。
qThreshold = max(medianFlux * factor, medianFlux + 3 * robustSigma); % 取倍数阈值和 3 倍稳健标准差阈值中的较严格者。
tempThreshold = medianTemperature - temperatureDrop; % 计算低温冷斑判据对应的绝对温度阈值。
mask = (qSurface > qThreshold) | (T <= tempThreshold); % 用“高外表面热流或低温”联合形成初始异常掩膜。
mask(~valid) = false; % 将无效或圆形罐顶外部网格强制标记为正常。

if ismatrix(mask) && all(size(mask) >= 3) % 判断当前异常掩膜是否具备执行 3×3 邻域过滤的二维尺寸。
    if periodicColumns % 判断列方向是否为储槽筒体 0°/360° 周期边界。
        leftPadding = mask(:, end - 1); % 用 360° 前一列作为 0° 左侧的周期填充值。
        rightPadding = mask(:, 2); % 用 0° 后一列作为 360° 右侧的周期填充值。
        paddedMask = [leftPadding, mask, rightPadding]; % 在左右各补一列以构造周期邻域。
        paddedNeighbours = conv2(double(paddedMask), ones(3), 'same'); % 统计周期扩展掩膜每个位置的 3×3 异常格点数。
        neighbours = paddedNeighbours(:, 2:end - 1); % 去除左右补列，恢复与原掩膜一致的尺寸。
    else % 进入普通矩形或圆形网格的非周期邻域统计分支。
        neighbours = conv2(double(mask), ones(3), 'same'); % 用二维卷积统计每个格点 3×3 邻域内的异常数量。
    end % 结束周期与非周期邻域统计分支。
    mask = mask & (neighbours >= 3); % 仅保留邻域内至少有 3 个异常格点的空间连续区域。
end % 结束 3×3 空间一致性过滤条件。

if periodicColumns % 判断是否需要再次强制首尾周向列闭合。
    mask(:, end) = mask(:, 1); % 使 360° 异常标志与 0° 完全一致，避免接缝断裂。
end % 结束周期边界闭合处理。
end % 结束 detectAnomaly 函数。

function Q = integrateRect(u, v, q) % 定义矩形表面二维梯形积分函数。
% INTEGRATERECT 对矩形规则网格上的热流密度做二维梯形面积积分。

if any(~isfinite(q(:))) % 检查矩形表面热流场中是否出现 NaN 或 Inf。
    error('矩形表面积分遇到 NaN/Inf，请检查插值结果和输入参数。'); % 阻止 NaN 静默传播到总漏热结果。
end % 结束矩形表面热流有限性检查。

integralAlongU = trapz(u, q, 2); % 先沿矩阵列对应的局部 U 方向积分。
Q = trapz(v, integralAlongU); % 再沿矩阵行对应的局部 V 方向积分，得到总量 W。
end % 结束 integrateRect 函数。

function Q = integrateCylinderShell(thetaDeg, z, q, R) % 定义圆柱筒体表面积分函数。
% INTEGRATECYLINDERSHELL 按 dA=R*dtheta*dz 对圆柱筒体外表面积分。

if any(~isfinite(q(:))) % 检查筒体热流场中是否出现 NaN 或 Inf。
    error('筒体表面积分遇到 NaN/Inf，请检查插值结果和输入参数。'); % 阻止无效值进入总漏热量。
end % 结束筒体热流有限性检查。

thetaRad = deg2rad(thetaDeg); % 把周向角度由 degree 转换为面积积分所需的 radian。
integralAlongTheta = trapz(thetaRad, q, 2); % 先沿每一高度层的周向角度积分。
Q = R * trapz(z, integralAlongTheta); % 再沿高度积分并乘外半径，得到圆柱表面总量 W。
end % 结束 integrateCylinderShell 函数。

function Q = integrateTankRoof(x, y, q, valid, targetArea) % 定义圆形罐顶归一化面积积分函数。
% INTEGRATETANKROOF 对圆形平罐顶 x-y 网格积分并按理论圆面积归一化。

if any(valid(:) & ~isfinite(q(:))) % 检查圆形有效区域内部是否存在 NaN 或 Inf。
    error('罐顶有效区域积分遇到 NaN/Inf，请检查插值结果和输入参数。'); % 有效区无效值会造成漏热低估，因此直接停止。
end % 结束罐顶有效区域热流有限性检查。

xAxis = x(1, :); % 从二维 x 网格第一行提取一维横坐标向量。
yAxis = y(:, 1); % 从二维 y 网格第一列提取一维纵坐标向量。
unitMask = double(valid); % 将圆形有效区域逻辑掩膜转换成可积分的 0/1 数值矩阵。
rawAreaAlongX = trapz(xAxis, unitMask, 2); % 先沿 x 方向积分 0/1 掩膜。
rawArea = trapz(yAxis, rawAreaAlongX); % 再沿 y 方向积分，得到方格离散近似圆面积。

if ~isfinite(rawArea) || rawArea <= 0 % 判断离散圆面积是否为有效正数。
    error('罐顶有效区域面积无效，无法执行圆面积归一化。'); % 防止除以零或无效面积。
end % 结束离散圆面积合法性检查。

qWork = q; % 复制待积分热流或异常掩膜，避免修改调用者原矩阵。
qWork(~valid) = 0; % 将圆形区域外全部值设为 0，使其不参与矩形网格积分。
rawIntegralAlongX = trapz(xAxis, qWork, 2); % 先沿 x 方向计算离散积分。
rawIntegral = trapz(yAxis, rawIntegralAlongX); % 再沿 y 方向积分，得到未归一化总量。
Q = rawIntegral * targetArea / rawArea; % 按理论圆面积与离散圆面积之比修正总量。
end % 结束 integrateTankRoof 函数。

function [coordinate1, coordinate2, minTemperature, maxFlux] = peakLocationRect(u, v, T, qSurface, mask) % 定义矩形异常峰值定位函数。
% PEAKLOCATIONRECT 返回矩形或筒体展开图异常区内最大外表面热流的位置。

if ~any(mask(:)) % 防御性检查调用者是否误在没有异常时调用本函数。
    error('peakLocationRect 只能在存在异常网格时调用。'); % 无异常时不存在有物理意义的异常峰值位置。
end % 结束异常掩膜非空检查。

candidate = qSurface; % 复制外表面热流场，用于在异常区域内寻找最大值。
candidate(~mask | ~isfinite(candidate)) = -Inf; % 把正常区和无效区设为负无穷，使其不会成为最大值。
[maxFlux, linearIndex] = max(candidate(:)); % 取得异常区最大外表面热流及其线性索引。
[rowIndex, columnIndex] = ind2sub(size(qSurface), linearIndex); % 把线性索引转换为网格行列索引。
coordinate1 = u(columnIndex); % 根据列索引返回局部 U 或周向角坐标。
coordinate2 = v(rowIndex); % 根据行索引返回局部 V 或高度坐标。
minTemperature = min(T(mask), [], 'omitnan'); % 统计整个异常区的最低外表面温度。
end % 结束 peakLocationRect 函数。

function [xPeak, yPeak, minTemperature, maxFlux] = peakLocationRoof(x, y, T, qSurface, mask) % 定义罐顶异常峰值定位函数。
% PEAKLOCATIONROOF 返回圆形罐顶异常区内最大外表面热流的 x-y 位置。

if ~any(mask(:)) % 防御性检查调用者是否误在没有异常时调用本函数。
    error('peakLocationRoof 只能在存在异常网格时调用。'); % 无异常时不存在有物理意义的峰值位置。
end % 结束罐顶异常掩膜非空检查。

candidate = qSurface; % 复制罐顶外表面热流场用于峰值搜索。
candidate(~mask | ~isfinite(candidate)) = -Inf; % 把正常区、圆外区和无效区设为负无穷。
[maxFlux, linearIndex] = max(candidate(:)); % 取得异常区最大外表面热流及其线性索引。
xPeak = x(linearIndex); % 返回最大异常热流点相对罐顶中心的 x 坐标。
yPeak = y(linearIndex); % 返回最大异常热流点相对罐顶中心的 y 坐标。
minTemperature = min(T(mask), [], 'omitnan'); % 统计整个罐顶异常区的最低外表面温度。
end % 结束 peakLocationRoof 函数。

%% 测点清洗与几何校验
function [x, y, temperature] = cleanPoints(x, y, temperature, context) % 定义带重复点合并的测点清洗函数。
% CLEANPOINTS 转换数值、删除无效测点并合并完全重复的二维坐标。

[x, y, temperature] = cleanRawPoints(x, y, temperature, context); % 先完成数值转换和 NaN/Inf 删除。
[x, y, temperature] = deduplicateXY(x, y, temperature); % 对完全相同坐标的多次测温取平均值。
end % 结束 cleanPoints 函数。

function [x, y, temperature] = cleanRawPoints(x, y, temperature, context) % 定义不合并坐标的原始测点清洗函数。
% CLEANRAWPOINTS 只负责数值转换和无效点删除，不在坐标变换前合并重复点。

x = toNumericVector(x, sprintf('%s 的坐标1', context)); % 将第一坐标列统一转换为 double 列向量。
y = toNumericVector(y, sprintf('%s 的坐标2', context)); % 将第二坐标列统一转换为 double 列向量。
temperature = toNumericVector(temperature, sprintf('%s 的 Temp_C', context)); % 将温度列统一转换为 double 列向量。

if numel(x) ~= numel(y) || numel(x) ~= numel(temperature) % 检查三列输入是否具有完全相同的行数。
    error('%s 的坐标和温度列长度不一致。', context); % 长度不一致时无法逐行组成测点。
end % 结束测点列长度一致性检查。

finiteMask = isfinite(x) & isfinite(y) & isfinite(temperature); % 标记坐标和温度均为有限数的有效测点行。
removedCount = nnz(~finiteMask); % 统计由于空白、NaN 或 Inf 被删除的测点数量。

if removedCount > 0 % 判断是否确实删除了无效测点。
    warning('%s 删除了 %d 个坐标或温度为空/无穷的测点。', context, removedCount); % 告知用户数据清洗数量，便于回查 Excel。
end % 结束无效测点删除提示判断。

x = x(finiteMask); % 仅保留第一坐标中的有效行。
y = y(finiteMask); % 仅保留第二坐标中的有效行。
temperature = temperature(finiteMask); % 仅保留温度中的有效行。

if isempty(temperature) % 判断清洗后是否已经没有任何有效测温点。
    error('%s 清洗后没有有效测温点。', context); % 无有效点时停止插值。
end % 结束清洗后有效点存在性检查。

if any(temperature <= -273.15) % 检查摄氏温度是否低于或等于绝对零度。
    error('%s 存在 Temp_C<=-273.15 的非物理温度。', context); % 非物理温度会使辐射四次方计算失真，因此停止。
end % 结束测温点绝对零度检查。
end % 结束 cleanRawPoints 函数。

function [xUnique, yUnique, temperatureMean] = deduplicateXY(x, y, temperature) % 定义重复二维坐标合并函数。
% DEDUPLICATEXY 对完全相同二维坐标的多次测温取算术平均值。

[xyUnique, ~, groupIndex] = unique([x, y], 'rows'); % 找出唯一坐标，并给每个原始点分配重复组编号。
temperatureMean = accumarray(groupIndex, temperature, [], @mean); % 对每组完全重复坐标的温度取平均值。
xUnique = xyUnique(:, 1); % 从唯一坐标矩阵中取出第一坐标列。
yUnique = xyUnique(:, 2); % 从唯一坐标矩阵中取出第二坐标列。
end % 结束 deduplicateXY 函数。

function validateScatteredGeometry(x, y, temperature, context) % 定义散点二维几何有效性检查函数。
% VALIDATESCATTEREDGEOMETRY 检查散点插值所需的点数和二维几何独立性。

if numel(temperature) < 3 % 判断有效且去重后的测温点是否少于 3 个。
    error('%s 至少需要 3 个有效且不重合的测温点。', context); % 少于 3 点无法构成二维插值三角形。
end % 结束有效测点数量检查。

centeredCoordinates = [x - mean(x), y - mean(y)]; % 将坐标平移到均值为零，便于判断几何秩。

if rank(centeredCoordinates) < 2 % 判断全部测点是否落在同一直线上。
    error('%s 的有效测温点共线，无法进行二维 scatteredInterpolant 插值。', context); % 共线点不能唯一重构二维表面。
end % 结束散点共线检查。
end % 结束 validateScatteredGeometry 函数。

function values = validateAndClampRange(values, lowerBound, upperBound, label) % 定义坐标范围检查和容差夹紧函数。
% VALIDATEANDCLAMPRANGE 检查坐标边界，并把仅由浮点误差造成的微小越界夹回边界。

tolerance = 1e-9 * max(1, abs(upperBound - lowerBound)); % 按坐标尺度定义浮点边界容差。
outsideMask = (values < lowerBound - tolerance) | (values > upperBound + tolerance); % 标记明显超出物理边界的坐标。

if any(outsideMask) % 判断是否存在不能用浮点容差解释的越界测点。
    firstBad = values(find(outsideMask, 1, 'first')); % 取得第一个越界值，便于给出具体错误信息。
    error('%s 存在越界值 %.6g，允许范围为 [%.6g, %.6g]。', label, firstBad, lowerBound, upperBound); % 输出越界值及合法范围。
end % 结束坐标明显越界判断。

values = min(max(values, lowerBound), upperBound); % 将容差范围内的微小越界值精确夹回上下边界。
end % 结束 validateAndClampRange 函数。

%% 冷箱绘图
function plotColdBoxAtlas(maps, name, fieldName, fileName) % 定义冷箱二维五面展开图函数。
% PLOTCOLDBOXATLAS 输出冷箱各面的二维展开图，并对温度或热流使用统一色标。

faces = fieldnames(maps); % 取得实际成功计算并保存在 maps 中的冷箱面名。

if isempty(faces) % 判断是否没有任何可绘制表面。
    return; % 无表面时直接退出，避免创建空图窗。
end % 结束可绘制表面存在性判断。

colorLimits = collectMapLimits(maps, fieldName); % 统计所有表面的共同最小值和最大值，供统一色标使用。
fig = figure('Color', 'w', 'Visible', 'off', 'Position', [80, 80, 1500, 780]); % 创建白底且不弹出的高分辨率图窗。
layout = tiledlayout(fig, 2, 3, 'Padding', 'compact', 'TileSpacing', 'compact'); % 建立最多容纳五个表面的 2×3 布局。

for i = 1:numel(faces) % 逐个绘制实际存在的冷箱表面。
    face = faces{i}; % 取得当前结构体字段形式的面名。
    map = maps.(face); % 取得当前面的坐标、温度、热流和异常数据。
    ax = nexttile(layout); % 在布局中创建并激活下一个子坐标轴。

    if strcmp(fieldName, 'mask') % 判断当前是否绘制异常区域 0/1 掩膜。
        imagesc(ax, map.u, map.v, double(map.mask)); % 用图像方式显示当前面的异常掩膜。
        caxis(ax, [0, 1]); % 固定异常图色标范围为 0 到 1。
        colormap(ax, [0.88, 0.92, 0.96; 0.85, 0.12, 0.12]); % 用浅色表示正常、红色表示异常。
        colorbarHandle = colorbar(ax); % 为当前异常图添加颜色说明条。
        colorbarHandle.Ticks = [0, 1]; % 只在 0 和 1 两个离散状态处显示刻度。
        colorbarHandle.TickLabels = {'正常','异常'}; % 把数值刻度替换为中文状态标签。
    else % 进入温度场或主方法热流密度场绘制分支。
        imagesc(ax, map.u, map.v, map.(fieldName)); % 显示当前面的连续温度或热流矩阵。
        colormap(ax, parula); % 使用低值偏蓝、高值偏黄的连续色图。
        colorbar(ax); % 为当前连续变量图添加颜色条。
        applyColorLimits(ax, colorLimits); % 对所有冷箱面应用同一颜色上下限，确保可以直接比较。
    end % 结束异常图与连续场图的绘制分支。

    axis(ax, 'xy'); % 使 V 坐标由下向上增加，符合物理坐标方向。
    axis(ax, 'equal'); % 设置 U、V 两个方向单位长度显示比例相同。
    axis(ax, 'tight'); % 让坐标范围紧贴当前表面实际尺寸。
    xlabel(ax, '局部坐标 U / m'); % 标注横轴为当前表面的局部 U 坐标。
    ylabel(ax, '局部坐标 V / m'); % 标注纵轴为当前表面的局部 V 坐标。
    title(ax, faceChinese(face)); % 把英文面名转换为中文并作为子图标题。
end % 结束冷箱各表面的二维绘图循环。

titleText = fieldTitle(fieldName); % 取得温度、热流或异常图的统一中文标题和单位。
title(layout, sprintf('%s - %s', char(name), titleText), 'FontSize', 16, 'FontWeight', 'bold'); % 设置整张展开图总标题。
saveFigure(fig, fileName); % 以 300 dpi 把图窗保存为指定 PNG 文件。
close(fig); % 保存完成后关闭隐藏图窗，释放图形内存。
end % 结束 plotColdBoxAtlas 函数。

function plotColdBox3D(maps, name, W, D, H, fieldName, fileName) % 定义冷箱三维外壳云图函数。
% PLOTCOLDBOX3D 将各局部二维网格映射到冷箱三维矩形外壳。

faces = fieldnames(maps); % 取得实际存在的冷箱表面字段。

if isempty(faces) % 判断是否没有任何可绘制表面。
    return; % 无表面时直接退出。
end % 结束可绘制表面存在性判断。

colorLimits = collectMapLimits(maps, fieldName); % 统计全部冷箱面的共同颜色范围。
fig = figure('Color', 'w', 'Visible', 'off', 'Position', [100, 80, 1200, 850]); % 创建白底隐藏三维图窗。
ax = axes(fig); % 在图窗中创建三维坐标轴。
hold(ax, 'on'); % 允许将多个冷箱表面叠加到同一坐标轴。

for i = 1:numel(faces) % 逐个把局部表面映射到三维坐标。
    face = faces{i}; % 取得当前面名。
    map = maps.(face); % 取得当前面的二维网格数据。
    [U, V] = meshgrid(map.u, map.v); % 把局部一维坐标展开为二维矩阵。
    C = map.(fieldName); % 取得当前面用于着色的温度或主热流矩阵。

    switch face % 根据面名定义局部 U、V 到全局 X、Y、Z 的映射。
        case 'North' % 处理位于 Y=0 的北侧面。
            X = U; % 北侧面局部 U 对应全局宽度 X。
            Y = zeros(size(U)); % 北侧面全部网格的全局 Y 坐标为 0。
            Z = V; % 北侧面局部 V 对应全局高度 Z。
        case 'South' % 处理位于 Y=D 的南侧面。
            X = U; % 南侧面局部 U 对应全局宽度 X。
            Y = D .* ones(size(U)); % 南侧面全部网格的全局 Y 坐标为深度 D。
            Z = V; % 南侧面局部 V 对应全局高度 Z。
        case 'East' % 处理位于 X=W 的东侧面。
            X = W .* ones(size(U)); % 东侧面全部网格的全局 X 坐标为宽度 W。
            Y = U; % 东侧面局部 U 对应全局深度 Y。
            Z = V; % 东侧面局部 V 对应全局高度 Z。
        case 'West' % 处理位于 X=0 的西侧面。
            X = zeros(size(U)); % 西侧面全部网格的全局 X 坐标为 0。
            Y = U; % 西侧面局部 U 对应全局深度 Y。
            Z = V; % 西侧面局部 V 对应全局高度 Z。
        case 'Top' % 处理位于 Z=H 的顶部平面。
            X = U; % 顶面局部 U 对应全局宽度 X。
            Y = V; % 顶面局部 V 对应全局深度 Y。
            Z = H .* ones(size(U)); % 顶面全部网格的全局 Z 坐标为高度 H。
        otherwise % 进入未知冷箱面名的防御性分支。
            error('三维绘图遇到未知冷箱表面：%s', face); % 未知面无法确定坐标映射，因此停止。
    end % 结束冷箱面三维坐标映射分支。

    surf(ax, X, Y, Z, C, 'EdgeColor', 'none', 'FaceAlpha', 0.96); % 绘制当前面的连续着色三维表面。
end % 结束冷箱表面三维映射循环。

axis(ax, 'equal'); % 让 X、Y、Z 三个方向的物理长度比例一致。
axis(ax, 'tight'); % 让坐标范围紧贴实际冷箱尺寸。
grid(ax, 'on'); % 显示三维坐标网格，便于判断空间位置。
box(ax, 'on'); % 显示坐标轴边框。
view(ax, 42, 24); % 设置便于观察多个表面的三维视角。
xlabel(ax, '宽度 X / m'); % 标注全局 X 轴为冷箱宽度方向。
ylabel(ax, '深度 Y / m'); % 标注全局 Y 轴为冷箱深度方向。
zlabel(ax, '高度 Z / m'); % 标注全局 Z 轴为冷箱高度方向。
title(ax, sprintf('%s - 三维%s', char(name), fieldTitle(fieldName)), 'FontSize', 15, 'FontWeight', 'bold'); % 设置三维图标题。
colormap(ax, parula); % 设置低值偏蓝、高值偏黄的连续色图。
colorbar(ax); % 添加温度或热流颜色条。
applyColorLimits(ax, colorLimits); % 应用所有冷箱表面的共同颜色上下限。
saveFigure(fig, fileName); % 以 300 dpi 保存三维 PNG。
close(fig); % 保存后关闭隐藏图窗并释放内存。
end % 结束 plotColdBox3D 函数。

%% 储槽绘图
function plotTankOverview(maps, name, fileName) % 定义储槽二维六联综合图函数。
% PLOTTANKOVERVIEW 输出筒体和罐顶的二维温度、主热流和异常六联图。

if ~isfield(maps, 'Shell') && ~isfield(maps, 'Roof') % 判断是否筒体和罐顶都没有可绘制数据。
    return; % 无储槽表面数据时直接退出。
end % 结束储槽可绘制数据存在性判断。

temperatureLimits = collectMapLimits(maps, 'T'); % 计算筒体和罐顶共同的温度色标范围。
fluxLimits = collectMapLimits(maps, 'q'); % 计算筒体和罐顶共同的主热流色标范围。
fig = figure('Color', 'w', 'Visible', 'off', 'Position', [60, 60, 1600, 900]); % 创建白底隐藏的六联图图窗。
layout = tiledlayout(fig, 2, 3, 'Padding', 'compact', 'TileSpacing', 'compact'); % 建立上排筒体、下排罐顶的 2×3 布局。

ax = nexttile(layout); % 创建筒体温度子图坐标轴。
plotTankMapPanel(ax, maps, 'Shell', 'T', temperatureLimits); % 绘制筒体二维温度展开图。
ax = nexttile(layout); % 创建筒体热流子图坐标轴。
plotTankMapPanel(ax, maps, 'Shell', 'q', fluxLimits); % 绘制筒体二维主方法热流展开图。
ax = nexttile(layout); % 创建筒体异常子图坐标轴。
plotTankMapPanel(ax, maps, 'Shell', 'mask', [0, 1]); % 绘制筒体二维异常区域图。
ax = nexttile(layout); % 创建罐顶温度子图坐标轴。
plotTankMapPanel(ax, maps, 'Roof', 'T', temperatureLimits); % 绘制罐顶二维温度云图。
ax = nexttile(layout); % 创建罐顶热流子图坐标轴。
plotTankMapPanel(ax, maps, 'Roof', 'q', fluxLimits); % 绘制罐顶二维主方法热流云图。
ax = nexttile(layout); % 创建罐顶异常子图坐标轴。
plotTankMapPanel(ax, maps, 'Roof', 'mask', [0, 1]); % 绘制罐顶二维异常区域图。

title(layout, sprintf('%s - 外表面绝热状态综合图', char(name)), 'FontSize', 16, 'FontWeight', 'bold'); % 设置储槽六联图总标题。
saveFigure(fig, fileName); % 以 300 dpi 保存储槽二维综合 PNG。
close(fig); % 保存完成后关闭隐藏图窗。
end % 结束 plotTankOverview 函数。

function plotTankMapPanel(ax, maps, zone, fieldName, colorLimits) % 定义单个储槽二维面板绘图函数。
% PLOTTANKMAPPANEL 在指定坐标轴绘制一个筒体或罐顶二维变量面板。

if ~isfield(maps, zone) % 判断指定筒体或罐顶数据是否缺失。
    axis(ax, 'off'); % 关闭缺失区域子图坐标轴。
    text(ax, 0.5, 0.5, sprintf('%s 数据缺失', zoneChinese(zone)), ... % 在空子图中央说明缺失区域。
        'HorizontalAlignment', 'center', 'FontSize', 12, 'Color', [0.4, 0.4, 0.4]); % 设置缺失提示文本样式。
    return; % 缺失区域无需继续绘制。
end % 结束指定区域数据存在性判断。

map = maps.(zone); % 取得指定储槽区域的坐标、变量和异常数据。

if strcmp(fieldName, 'mask') % 判断当前是否绘制异常 0/1 掩膜。
    C = double(map.mask); % 将逻辑异常掩膜转换为绘图需要的数值矩阵。
else % 进入温度或主方法热流绘制分支。
    C = map.(fieldName); % 取得指定的连续温度或热流矩阵。
end % 结束异常掩膜与连续变量数据选择分支。

if strcmp(zone, 'Shell') % 判断当前区域是否为筒体展开图。
    imageHandle = imagesc(ax, map.theta, map.z, C); % 用周向角度和高度坐标绘制筒体展开图。
    xlabel(ax, '周向角 / °'); % 标注筒体展开图横轴为周向角。
    ylabel(ax, '高度 / m'); % 标注筒体展开图纵轴为距底部高度。
    axis(ax, 'xy'); % 使高度坐标由下向上增加。
else % 进入圆形罐顶 x-y 平面绘制分支。
    imageHandle = imagesc(ax, map.x(1, :), map.y(:, 1), C); % 用罐顶 x-y 坐标向量绘制圆形平面图。
    set(imageHandle, 'AlphaData', double(map.valid)); % 把圆形区域外设为透明，避免显示正方形背景数据。
    xlabel(ax, 'X / m'); % 标注罐顶横轴为相对中心的 X 坐标。
    ylabel(ax, 'Y / m'); % 标注罐顶纵轴为相对中心的 Y 坐标。
    axis(ax, 'xy'); % 使 Y 坐标由下向上增加。
    axis(ax, 'equal'); % 使罐顶圆形在图中保持真实圆形而非椭圆。
end % 结束筒体与罐顶二维坐标绘制分支。

axis(ax, 'tight'); % 让坐标范围紧贴当前区域的实际范围。

if strcmp(fieldName, 'mask') % 判断是否需要应用异常离散色图。
    caxis(ax, [0, 1]); % 固定异常掩膜色标为 0 到 1。
    colormap(ax, [0.88, 0.92, 0.96; 0.85, 0.12, 0.12]); % 用浅色表示正常、红色表示异常。
    colorbarHandle = colorbar(ax); % 添加异常状态颜色条。
    colorbarHandle.Ticks = [0, 1]; % 只在正常和异常两个状态显示刻度。
    colorbarHandle.TickLabels = {'正常','异常'}; % 将数值状态转换成中文标签。
else % 进入温度或热流连续色图设置分支。
    colormap(ax, parula); % 使用低值偏蓝、高值偏黄的连续色图。
    colorbar(ax); % 添加连续变量颜色条。
    applyColorLimits(ax, colorLimits); % 对筒体和罐顶应用共同色标以便比较。
end % 结束离散色图与连续色图设置分支。

title(ax, sprintf('%s%s', zoneChinese(zone), fieldTitle(fieldName))); % 设置包含区域和变量名称的子图标题。
end % 结束 plotTankMapPanel 函数。

function plotTank3D(maps, name, D, H, fieldName, fileName) % 定义储槽三维温度或热流云图函数。
% PLOTTANK3D 将筒体展开网格卷回圆柱面，并在顶部叠加圆形罐顶。

if ~isfield(maps, 'Shell') && ~isfield(maps, 'Roof') % 判断是否完全没有可绘制储槽区域。
    return; % 无数据时直接退出。
end % 结束储槽三维可绘制数据判断。

R = D / 2; % 由储槽外径计算三维绘图外半径。
colorLimits = collectMapLimits(maps, fieldName); % 计算筒体和罐顶共同的颜色范围。
fig = figure('Color', 'w', 'Visible', 'off', 'Position', [100, 80, 1100, 850]); % 创建白底隐藏三维图窗。
ax = axes(fig); % 在图窗中创建三维坐标轴。
hold(ax, 'on'); % 允许筒体和罐顶叠加显示。

if isfield(maps, 'Shell') % 判断是否存在可绘制的筒体数据。
    shell = maps.Shell; % 取得筒体角度、高度和变量矩阵。
    [thetaMatrix, zMatrix] = meshgrid(shell.theta, shell.z); % 把一维角度和高度展开成二维矩阵。
    xShell = R .* cosd(thetaMatrix); % 把筒体周向角转换为三维 X 坐标。
    yShell = R .* sind(thetaMatrix); % 把筒体周向角转换为三维 Y 坐标。
    cShell = shell.(fieldName); % 取得筒体温度或主热流着色矩阵。
    surf(ax, xShell, yShell, zMatrix, cShell, 'EdgeColor', 'none'); % 绘制无网格线的圆柱筒体连续云图。
end % 结束筒体三维绘制判断。

if isfield(maps, 'Roof') % 判断是否存在可绘制的罐顶数据。
    roof = maps.Roof; % 取得罐顶 x-y 坐标和变量矩阵。
    zRoof = H .* ones(size(roof.x)); % 把罐顶全部网格放置在筒体高度 H 处。
    cRoof = roof.(fieldName); % 取得罐顶温度或主热流着色矩阵。
    surf(ax, roof.x, roof.y, zRoof, cRoof, 'EdgeColor', 'none'); % 绘制无网格线的圆形罐顶连续云图。
end % 结束罐顶三维绘制判断。

axis(ax, 'equal'); % 让 X、Y、Z 三个方向物理比例一致。
axis(ax, 'tight'); % 让坐标范围紧贴储槽外形。
grid(ax, 'on'); % 显示三维网格以便判断空间位置。
box(ax, 'on'); % 显示三维坐标轴边框。
view(ax, 42, 25); % 设置便于同时观察筒体和罐顶的三维视角。
xlabel(ax, 'X / m'); % 标注三维 X 坐标。
ylabel(ax, 'Y / m'); % 标注三维 Y 坐标。
zlabel(ax, '高度 Z / m'); % 标注三维高度坐标。
title(ax, sprintf('%s - 三维%s', char(name), fieldTitle(fieldName)), 'FontSize', 15, 'FontWeight', 'bold'); % 设置储槽三维图标题。
colormap(ax, parula); % 设置连续色图。
colorbar(ax); % 添加温度或主热流颜色条。
applyColorLimits(ax, colorLimits); % 对筒体和罐顶应用共同颜色范围。
saveFigure(fig, fileName); % 以 300 dpi 保存储槽三维 PNG。
close(fig); % 保存完成后关闭隐藏图窗。
end % 结束 plotTank3D 函数。

function makeCombinedSummaryFigure(summaryTable, outDir) % 定义多设备关键指标汇总图函数。
% MAKECOMBINEDSUMMARYFIGURE 对所有有效冷箱和储槽输出一张主要指标汇总图。

if isempty(summaryTable) % 判断汇总表是否为空。
    return; % 无设备结果时不创建汇总图。
end % 结束汇总表非空判断。

deviceCount = height(summaryTable); % 取得有效设备数量。
xPositions = 1:deviceCount; % 建立保持 Parameters 原始顺序的数值横坐标。
labels = string(summaryTable.DisplayName); % 取得每个设备的显示名称作为横轴标签。
fig = figure('Color', 'w', 'Visible', 'off', 'Position', [60, 80, 1500, 760]); % 创建白底隐藏汇总图窗。
layout = tiledlayout(fig, 1, 3, 'Padding', 'compact', 'TileSpacing', 'compact'); % 建立漏热、异常面积和价值损失三个并列子图。

ax = nexttile(layout); % 创建总漏热量子图坐标轴。
bar(ax, xPositions, summaryTable.PrimaryHeatLoss_kW, 'FaceColor', [0.10, 0.45, 0.75]); % 绘制各设备主方法漏热量柱状图。
formatSummaryXAxis(ax, xPositions, labels); % 按输入顺序设置设备名称横轴标签。
ylabel(ax, '主方法漏热量 / kW'); % 标注漏热量纵轴单位。
title(ax, '纳入表面的漏热量'); % 强调柱状图仅对应程序纳入的可测表面。
grid(ax, 'on'); % 显示水平网格便于读数比较。

ax = nexttile(layout); % 创建异常面积占比子图坐标轴。
bar(ax, xPositions, summaryTable.AnomalyArea_pct, 'FaceColor', [0.85, 0.25, 0.18]); % 绘制各设备异常面积占比柱状图。
formatSummaryXAxis(ax, xPositions, labels); % 按输入顺序设置设备名称横轴标签。
ylabel(ax, '异常面积占比 / %'); % 标注异常面积百分比单位。
title(ax, '异常区域占比'); % 设置异常面积占比子图标题。
grid(ax, 'on'); % 显示水平网格便于比较。

valueLoss = summaryTable.AnnualValueLoss_CNY ./ 10000; % 把年价值损失由元换算为万元。
valueLoss(~isfinite(valueLoss)) = 0; % 冷箱等不适用项仅在绘图中置 0，原结果表仍保留 NaN。
ax = nexttile(layout); % 创建储槽理论等效价值损失子图坐标轴。
bar(ax, xPositions, valueLoss, 'FaceColor', [0.15, 0.60, 0.35]); % 绘制理论等效年价值损失柱状图。
formatSummaryXAxis(ax, xPositions, labels); % 按输入顺序设置设备名称横轴标签。
ylabel(ax, '理论等效年价值 / 万元'); % 标注理论等效价值纵轴单位。
title(ax, '储槽漏热等效蒸发价值'); % 明确该图不是实际放散经济损失。
grid(ax, 'on'); % 显示水平网格便于比较。

title(layout, '冷箱与低温储槽绝热性能汇总', 'FontSize', 17, 'FontWeight', 'bold'); % 设置整张汇总图总标题。
saveFigure(fig, fullfile(outDir, '00_insulation_summary.png')); % 以 300 dpi 保存汇总 PNG。
close(fig); % 保存后关闭隐藏图窗。
end % 结束 makeCombinedSummaryFigure 函数。

function formatSummaryXAxis(ax, xPositions, labels) % 定义汇总图设备名称横轴格式函数。
% FORMATSUMMARYXAXIS 设置汇总图横轴位置、标签和倾斜角度。

set(ax, 'XTick', xPositions); % 把横轴刻度固定在每个设备柱子的整数位置。
set(ax, 'XTickLabel', cellstr(labels)); % 用设备显示名称替换数值刻度。
xtickangle(ax, 20); % 将较长设备名称倾斜 20°，减少相互遮挡。
xlim(ax, [0.5, numel(xPositions) + 0.5]); % 在首尾柱子两侧保留半个柱宽的视觉边距。
end % 结束 formatSummaryXAxis 函数。

function limits = collectMapLimits(maps, fieldName) % 定义跨表面统一色标范围收集函数。
% COLLECTMAPLIMITS 汇总结构体全部表面指定变量的有限最小值和最大值。

mapNames = fieldnames(maps); % 取得 maps 中所有实际存在的表面或区域名称。
allValues = []; % 初始化用于累积全部有限绘图值的列向量。

for i = 1:numel(mapNames) % 逐个读取每个表面或区域的指定变量。
    map = maps.(mapNames{i}); % 取得当前表面或区域结构体。
    if ~isfield(map, fieldName) % 判断当前结构体是否缺少指定变量字段。
        continue; % 缺少字段时跳过当前表面。
    end % 结束指定变量字段存在性判断。
    currentValues = map.(fieldName); % 取得当前表面的温度、热流或异常矩阵。
    currentValues = currentValues(isfinite(currentValues)); % 只保留有限值，排除罐顶圆外 NaN。
    allValues = [allValues; currentValues(:)]; %#ok<AGROW> % 把当前表面有限值追加到总列向量。
end % 结束全部表面绘图值汇总循环。

if isempty(allValues) % 判断是否没有任何有限绘图值。
    limits = [NaN, NaN]; % 无有限值时返回 NaN 范围，让坐标轴保持自动设置。
else % 进入存在有限绘图值的分支。
    limits = [min(allValues), max(allValues)]; % 返回全部表面共同的最小值和最大值。
end % 结束绘图值存在性判断。
end % 结束 collectMapLimits 函数。

function applyColorLimits(ax, limits) % 定义安全应用颜色上下限的函数。
% APPLYCOLORLIMITS 仅在颜色上下限均有限且不相等时手动设置 caxis。

if numel(limits) == 2 && all(isfinite(limits)) && limits(2) > limits(1) % 判断颜色范围是否可用于 caxis。
    caxis(ax, limits); % 应用统一颜色上下限。
end % 结束颜色范围有效性判断。
end % 结束 applyColorLimits 函数。

function saveFigure(fig, fileName) % 定义兼容两种 MATLAB 图形导出方式的函数。
% SAVEFIGURE 优先使用 exportgraphics 输出 300 dpi PNG，失败时回退到 print。

drawnow; % 强制 MATLAB 完成图形渲染，避免保存到尚未绘制完整的图窗。

try % 捕获个别 MATLAB 版本或显卡环境不支持 exportgraphics 的情况。
    exportgraphics(fig, fileName, 'Resolution', 300); % 以 300 dpi 导出图窗到指定 PNG 文件。
catch firstError % 捕获 exportgraphics 的异常并尝试兼容方案。
    try % 开始使用传统 print 函数作为第二种保存方式。
        print(fig, fileName, '-dpng', '-r300'); % 用 print 以 300 dpi PNG 格式保存同一图窗。
    catch secondError % 捕获 print 也失败的异常。
        error('图片保存失败：%s。exportgraphics：%s；print：%s', fileName, firstError.message, secondError.message); % 同时报告两种保存方式的错误。
    end % 结束 print 保存异常捕获。
end % 结束 exportgraphics 保存异常捕获。
end % 结束 saveFigure 函数。

%% 输入文件、表格与参数校验工具
function inputFile = locateInputFile(baseDir) % 定义默认 Excel 输入文件自动定位函数。
% LOCATEINPUTFILE 优先读取标准文件名；若存在下载后缀版本，则选择最近修改的文件。

preferred = fullfile(baseDir, 'coldbox_tank_insulation_input.xlsx'); % 组合标准输入文件的完整路径。

if isfile(preferred) % 判断程序目录中是否存在不带下载后缀的标准文件。
    inputFile = preferred; % 优先返回标准文件，避免误选旧副本。
    return; % 找到标准文件后立即结束定位函数。
end % 结束标准输入文件存在性判断。

files = dir(fullfile(baseDir, 'coldbox_tank_insulation_input*.xlsx')); % 搜索可能带 (1)、(2) 等下载后缀的输入文件。

if isempty(files) % 判断程序目录中是否完全没有匹配的 Excel 输入文件。
    error('程序目录中未找到 coldbox_tank_insulation_input.xlsx。'); % 提示用户把配套输入表放到程序同目录。
end % 结束候选输入文件存在性判断。

[~, newestIndex] = max([files.datenum]); % 根据文件修改时间选择最新候选文件的索引。
inputFile = fullfile(files(newestIndex).folder, files(newestIndex).name); % 返回最新候选输入文件的完整路径。
warning('未找到标准文件名，自动使用最近修改的文件：%s', inputFile); % 告知用户实际自动选中的带后缀文件。
end % 结束 locateInputFile 函数。

function validateColumns(tableData, requiredNames, sheetName) % 定义 Excel 必需列检查函数。
% VALIDATECOLUMNS 在正式计算前检查 Excel 工作表是否缺少必需列。

missingNames = setdiff(requiredNames, tableData.Properties.VariableNames); % 计算必需列名与实际表头之间的差集。

if ~isempty(missingNames) % 判断是否至少缺少一个必需列。
    error('%s 工作表缺少列：%s', sheetName, strjoin(missingNames, ', ')); % 一次性列出全部缺失列，便于用户修改表头。
end % 结束工作表必需列检查。
end % 结束 validateColumns 函数。

function tableData = normalizeNumericColumns(tableData, columnNames, sheetName) % 定义 Excel 数值列标准化函数。
% NORMALIZENUMERICCOLUMNS 将指定工作表列统一转换为 double 列向量。

for i = 1:numel(columnNames) % 逐列处理所有应为数值的字段。
    columnName = columnNames{i}; % 取得当前需要转换的列名。
    label = sprintf('%s.%s', sheetName, columnName); % 组合工作表和列名，用于具体报错。
    values = toNumericVector(tableData.(columnName), label); % 将当前列的数字或文本数字转换为 double。

    if numel(values) ~= height(tableData) % 检查转换后的元素数是否与表格行数一致。
        error('%s 转换后的元素数与工作表行数不一致。', label); % 数量不一致时阻止列错位。
    end % 结束数值列元素数量检查。

    tableData.(columnName) = values; % 用统一的 double 列替换原始数值或文本列。
end % 结束全部指定数值列转换循环。
end % 结束 normalizeNumericColumns 函数。

function values = toNumericVector(rawValues, label) % 定义通用文本数字到 double 转换函数。
% TONUMERICVECTOR 把 numeric、logical、string、char 或 cell 文本数字转换为 double 列向量。

if isnumeric(rawValues) || islogical(rawValues) % 判断输入列是否已经是数值或逻辑类型。
    values = double(rawValues(:)); % 直接转换为 double 列向量并保持 NaN/Inf 供后续校验。
    return; % 已完成转换，无需进入文本解析分支。
end % 结束输入是否已经为数值类型的判断。

textValues = string(rawValues(:)); % 将字符、字符串、分类或 cell 内容统一转换为 string 列向量。
values = str2double(textValues); % 尝试把每个文本单元格解析为 double 数值。
blankMask = ismissing(textValues) | (strlength(strtrim(textValues)) == 0); % 标记真正空白或缺失的单元格。
nanLiteralMask = strcmpi(strtrim(textValues), "NaN"); % 允许用户显式填写 NaN 作为缺失值。
badMask = isnan(values) & ~blankMask & ~nanLiteralMask; % 标记既不是空白也不能转换为数字的文本。

if any(badMask) % 判断是否存在例如“二十”或带单位字符串等非法数值文本。
    firstBadText = textValues(find(badMask, 1, 'first')); % 取得第一个无法解析的文本值。
    error('%s 存在无法转换为数字的内容：%s', label, char(firstBadText)); % 输出具体列名和非法内容。
end % 结束非法数值文本检查。

values(blankMask) = NaN; % 把空白单元格统一表示为 NaN，后续按参数或测点规则处理。
end % 结束 toNumericVector 函数。

function validateObjectCatalog(parameterTable) % 定义设备编码、类型和方法目录检查函数。
% VALIDATEOBJECTCATALOG 检查 Parameters 中设备编码、显示名称、类型和主方法。

objects = strtrim(string(parameterTable.Object)); % 读取并清理全部设备唯一编码。
displayNames = strtrim(string(parameterTable.DisplayName)); % 读取并清理全部设备显示名称。
types = upper(strtrim(string(parameterTable.Type))); % 读取并统一全部设备类型大小写。

if any(ismissing(objects) | (strlength(objects) == 0)) % 判断是否存在空白设备编码。
    error('Parameters.Object 不允许为空。'); % 空设备编码无法与测点表匹配，因此停止。
end % 结束设备编码空白检查。

if any(ismissing(displayNames) | (strlength(displayNames) == 0)) % 判断是否存在空白显示名称。
    error('Parameters.DisplayName 不允许为空。'); % 空显示名称会使图表和结果难以识别，因此停止。
end % 结束设备显示名称空白检查。

lowerObjects = lower(objects); % 把设备编码转换为小写，以执行不区分大小写的唯一性检查。
[uniqueObjects, ~, groupIndex] = unique(lowerObjects); % 找到不区分大小写的唯一设备编码及每行所属组。
objectCounts = accumarray(groupIndex, 1); % 统计每个设备编码在 Parameters 中出现的次数。
duplicateObjects = uniqueObjects(objectCounts > 1); % 提取出现次数大于 1 的重复设备编码。

if ~isempty(duplicateObjects) % 判断是否存在重复设备编码。
    error('Parameters.Object 存在重复编码：%s', char(strjoin(duplicateObjects, ', '))); % 列出重复编码，防止同一测点被重复计算。
end % 结束设备编码唯一性检查。

validTypeMask = (types == "BOX") | (types == "TANK"); % 标记设备类型是否属于程序支持的两种类型。

if any(~validTypeMask) % 判断是否存在未知设备类型。
    invalidTypes = unique(types(~validTypeMask)); % 提取全部未知类型名称。
    error('Parameters.Type 只允许 BOX 或 TANK，发现：%s', char(strjoin(invalidTypes, ', '))); % 一次性列出未知类型。
end % 结束设备类型合法性检查。

for i = 1:height(parameterTable) % 逐行严格检查 PrimaryMethod 的拼写。
    normalizePrimaryMethod(parameterTable.PrimaryMethod(i)); % 调用规范化函数；非法值会直接报错。
end % 结束全部设备主方法名称检查循环。
end % 结束 validateObjectCatalog 函数。

function warnUnmatchedPointObjects(parameterTable, coldBoxPoints, tankPoints) % 定义未匹配测点设备编码提示函数。
% WARNUNMATCHEDPOINTOBJECTS 提醒测点表中是否存在 Parameters 未定义的 Object。

parameterObjects = lower(strtrim(string(parameterTable.Object))); % 取得不区分大小写的 Parameters 设备编码集合。
coldBoxObjects = lower(strtrim(string(coldBoxPoints.Object))); % 取得冷箱测点表的设备编码。
tankObjects = lower(strtrim(string(tankPoints.Object))); % 取得储槽测点表的设备编码。
pointObjects = unique([coldBoxObjects; tankObjects]); % 合并两个测点表并保留唯一设备编码。
pointObjects = pointObjects(~ismissing(pointObjects) & (strlength(pointObjects) > 0)); % 删除空白测点设备编码。
unmatched = setdiff(pointObjects, parameterObjects); % 找出测点表存在但 Parameters 未定义的设备编码。

if ~isempty(unmatched) % 判断是否存在永远不会参与计算的测点设备编码。
    warning('测点表中以下 Object 未在 Parameters 定义，相关测点将被忽略：%s', char(strjoin(unmatched, ', '))); % 提醒用户检查设备编码拼写。
end % 结束未匹配设备编码提示判断。
end % 结束 warnUnmatchedPointObjects 函数。

function validateParameterRow(p, rowIndex) % 定义单行设备参数物理合法性检查函数。
% VALIDATEPARAMETERROW 对 Parameters 当前设备行执行物理范围和几何合法性检查。

obj = strtrim(string(p.Object(1))); % 读取当前参数行设备编码，供报错定位。
objType = upper(strtrim(string(p.Type(1)))); % 读取当前设备类型并统一大小写。
ambient = p.AmbientTemp_C(1); % 读取环境空气温度，单位为 °C。
surrounding = p.SurroundingTemp_C(1); % 读取等效辐射环境温度，单位为 °C。
coldSide = p.ColdSideTemp_C(1); % 读取绝热层冷侧等效温度，单位为 °C。
emissivity = p.Emissivity(1); % 读取外护板发射率。
convectionCoefficient = p.ConvCoeff_W_m2K(1); % 读取对流换热系数，单位为 W/(m²·K)。
apparentK = p.ApparentK_W_mK(1); % 读取表观导热系数，单位为 W/(m·K)。
thickness = p.InsulationThickness_m(1); % 读取等效绝热厚度，单位为 m。
temperatureDrop = p.TempDropThreshold_C(1); % 读取异常低温阈值，单位为 °C。
fluxFactor = p.FluxFactorThreshold(1); % 读取异常热流倍数阈值。

assertFiniteGreater(ambient, -273.15, 'AmbientTemp_C', obj, rowIndex); % 检查环境温度高于绝对零度且为有限数。
assertFiniteGreater(surrounding, -273.15, 'SurroundingTemp_C', obj, rowIndex); % 检查辐射环境温度高于绝对零度且为有限数。
assertFiniteGreater(coldSide, -273.15, 'ColdSideTemp_C', obj, rowIndex); % 检查冷侧温度高于绝对零度且为有限数。

if coldSide >= ambient || coldSide >= surrounding % 判断冷侧是否不再低于环境空气或辐射环境。
    error('Parameters 第 %d 行对象 %s 的 ColdSideTemp_C 应低于环境温度和辐射环境温度。', rowIndex, char(obj)); % 低温设备边界方向错误时停止。
end % 结束冷侧与环境温度关系检查。

assertFiniteRange(emissivity, 0, 1, 'Emissivity', obj, rowIndex); % 检查发射率位于 0 到 1。
assertFiniteNonnegative(convectionCoefficient, 'ConvCoeff_W_m2K', obj, rowIndex); % 检查对流换热系数非负且有限。
assertFiniteGreater(apparentK, 0, 'ApparentK_W_mK', obj, rowIndex); % 检查表观导热系数为正数。
assertFiniteGreater(thickness, 0, 'InsulationThickness_m', obj, rowIndex); % 检查绝热厚度为正数。
assertFiniteGreater(temperatureDrop, 0, 'TempDropThreshold_C', obj, rowIndex); % 检查冷斑温降阈值为正数。
assertFiniteGreater(fluxFactor, 1, 'FluxFactorThreshold', obj, rowIndex); % 检查热流倍数阈值严格大于 1。

if convectionCoefficient == 0 && emissivity == 0 % 判断外表面对流和辐射是否同时被人为关闭。
    error('Parameters 第 %d 行对象 %s 的 ConvCoeff_W_m2K 与 Emissivity 不能同时为 0。', rowIndex, char(obj)); % 两者同时为零时无法用外表面法识别异常。
end % 结束外表面换热通道有效性检查。

if objType == "BOX" % 判断当前设备是否为冷箱。
    assertFiniteGreater(p.Width_m(1), 0, 'Width_m', obj, rowIndex); % 检查冷箱宽度为正数。
    assertFiniteGreater(p.Depth_m(1), 0, 'Depth_m', obj, rowIndex); % 检查冷箱深度为正数。
    assertFiniteGreater(p.Height_m(1), 0, 'Height_m', obj, rowIndex); % 检查冷箱高度为正数。
elseif objType == "TANK" % 判断当前设备是否为储槽。
    assertFiniteGreater(p.Diameter_m(1), 0, 'Diameter_m', obj, rowIndex); % 检查储槽外径为正数。
    assertFiniteGreater(p.Height_m(1), 0, 'Height_m', obj, rowIndex); % 检查储槽筒体高度为正数。
    assertFiniteGreater(p.LatentHeat_kJ_kg(1), 0, 'LatentHeat_kJ_kg', obj, rowIndex); % 检查储存液体汽化潜热为正数。
    assertFiniteNonnegative(p.ProductPrice_CNY_t(1), 'ProductPrice_CNY_t', obj, rowIndex); % 检查产品价格非负且有限。
    assertFiniteNonnegative(p.OperatingDays_y(1), 'OperatingDays_y', obj, rowIndex); % 检查年运行天数非负且有限。
    outerRadius = p.Diameter_m(1) / 2; % 计算储槽绝热外表面半径。
    if thickness >= outerRadius % 判断等效绝热厚度是否大于或等于外半径。
        error('Parameters 第 %d 行对象 %s 的 InsulationThickness_m 必须小于 Diameter_m/2。', rowIndex, char(obj)); % 防止圆柱导热公式出现零或负内半径。
    end % 结束储槽绝热厚度与半径关系检查。
end % 结束冷箱与储槽几何和经济参数分支检查。

normalizePrimaryMethod(p.PrimaryMethod(1)); % 再次确认当前行主方法是 Surface 或 Conduction。
end % 结束 validateParameterRow 函数。

function assertFiniteGreater(value, lowerBound, fieldName, obj, rowIndex) % 定义有限且严格大于下限的断言函数。
% ASSERTFINITEGREATER 检查一个参数是否为有限数且严格大于给定下限。

if ~isscalar(value) || ~isfinite(value) || value <= lowerBound % 判断参数是否违反有限性、标量性或严格下限。
    error('Parameters 第 %d 行对象 %s 的 %s 必须为有限数且 > %.6g。', rowIndex, char(obj), fieldName, lowerBound); % 输出设备、字段和合法范围。
end % 结束严格下限参数检查。
end % 结束 assertFiniteGreater 函数。

function assertFiniteNonnegative(value, fieldName, obj, rowIndex) % 定义有限非负参数断言函数。
% ASSERTFINITENONNEGATIVE 检查一个参数是否为有限非负标量。

if ~isscalar(value) || ~isfinite(value) || value < 0 % 判断参数是否为 NaN、Inf、非标量或负数。
    error('Parameters 第 %d 行对象 %s 的 %s 必须为有限非负数。', rowIndex, char(obj), fieldName); % 输出具体设备和字段名。
end % 结束非负参数检查。
end % 结束 assertFiniteNonnegative 函数。

function assertFiniteRange(value, lowerBound, upperBound, fieldName, obj, rowIndex) % 定义有限闭区间参数断言函数。
% ASSERTFINITERANGE 检查一个参数是否为有限标量且位于闭区间内。

if ~isscalar(value) || ~isfinite(value) || value < lowerBound || value > upperBound % 判断参数是否超出闭区间。
    error('Parameters 第 %d 行对象 %s 的 %s 必须位于 [%.6g, %.6g]。', rowIndex, char(obj), fieldName, lowerBound, upperBound); % 输出字段和合法区间。
end % 结束闭区间参数检查。
end % 结束 assertFiniteRange 函数。

function method = normalizePrimaryMethod(rawMethod) % 定义 PrimaryMethod 严格规范化函数。
% NORMALIZEPRIMARYMETHOD 严格规范主方法名称，不再把拼写错误静默当作 Surface。

methodText = strtrim(string(rawMethod)); % 将输入方法名称转换为去除首尾空格的 string。

if ~isscalar(methodText) || ismissing(methodText) || strlength(methodText) == 0 % 判断方法名是否为单个非空文本。
    error('PrimaryMethod 必须填写 Surface 或 Conduction。'); % 空白或多值方法名无法确定主结果。
end % 结束主方法文本有效性检查。

if strcmpi(methodText, 'Surface') % 判断是否选择外表面换热法。
    method = "Surface"; % 返回统一大小写的 Surface。
elseif strcmpi(methodText, 'Conduction') % 判断是否选择等效导热法。
    method = "Conduction"; % 返回统一大小写的 Conduction。
else % 进入未知主方法名称分支。
    error('PrimaryMethod=%s 无法识别，只允许 Surface 或 Conduction。', char(methodText)); % 明确报错而不是静默使用默认方法。
end % 结束主方法名称分支。
end % 结束 normalizePrimaryMethod 函数。

function warnUnknownLabels(rawLabels, allowedLabels, context) % 定义未知 Surface 或 Zone 标签提示函数。
% WARNUNKNOWNLABELS 提醒测点表中的 Surface 或 Zone 是否存在未知拼写。

labels = strtrim(string(rawLabels)); % 读取并清理当前设备测点的全部区域标签。
knownMask = false(size(labels)); % 初始化每一行标签是否属于允许集合的逻辑掩膜。

for i = 1:numel(allowedLabels) % 逐个允许标签进行不区分大小写匹配。
    knownMask = knownMask | strcmpi(labels, allowedLabels(i)); % 把匹配当前允许标签的行标记为已知。
end % 结束允许标签匹配循环。

unknownLabels = unique(labels(~knownMask & ~ismissing(labels) & (strlength(labels) > 0))); % 提取非空且不属于允许集合的唯一标签。

if ~isempty(unknownLabels) % 判断是否存在将被程序忽略的未知标签。
    warning('%s 存在无法识别的标签，相关测点将被忽略：%s', context, char(strjoin(unknownLabels, ', '))); % 提醒用户检查 Surface/Zone 拼写。
end % 结束未知标签提示判断。
end % 结束 warnUnknownLabels 函数。

function tableData = rowsToTable(rows, variableNames) % 定义 cell 行转固定列名 table 的函数。
% ROWSTOTABLE 将循环中累积的 cell 行转换为带固定列名的 table。

if isempty(rows) % 判断是否没有任何数据行，例如全项目未检测到异常。
    tableData = cell2table(cell(0, numel(variableNames)), 'VariableNames', variableNames); % 创建保留表头的零行空 table。
else % 进入存在一行或多行结果的分支。
    tableData = cell2table(rows, 'VariableNames', variableNames); % 将 cell 行直接转换为固定列名的 table。
end % 结束空结果与非空结果转换分支。
end % 结束 rowsToTable 函数。

%% 几何、标题和检查建议工具
function [L1, L2] = coldBoxFaceSize(face, W, D, H) % 定义冷箱局部表面尺寸映射函数。
% COLDBOXFACESIZE 返回冷箱不同表面的局部 U、V 方向尺寸。

switch char(face) % 根据英文面名选择对应的两个物理方向长度。
    case {'North','South'} % 北、南面由宽度和高度组成。
        L1 = W; % 北、南面局部 U 方向为冷箱宽度。
        L2 = H; % 北、南面局部 V 方向为冷箱高度。
    case {'East','West'} % 东、西面由深度和高度组成。
        L1 = D; % 东、西面局部 U 方向为冷箱深度。
        L2 = H; % 东、西面局部 V 方向为冷箱高度。
    case 'Top' % 顶面由宽度和深度组成。
        L1 = W; % 顶面局部 U 方向为冷箱宽度。
        L2 = D; % 顶面局部 V 方向为冷箱深度。
    otherwise % 进入未知冷箱表面分支。
        error('未知冷箱表面：%s', char(face)); % 未知面无法确定几何尺寸，因此停止。
end % 结束冷箱面尺寸选择分支。
end % 结束 coldBoxFaceSize 函数。

function output = faceChinese(face) % 定义冷箱面名中英文转换函数。
% FACECHINESE 把冷箱英文面名转换为图表使用的中文名称。

switch char(face) % 根据英文面名返回对应中文名称。
    case 'North' % 匹配北侧面。
        output = '北侧面'; % 返回北侧面中文名称。
    case 'South' % 匹配南侧面。
        output = '南侧面'; % 返回南侧面中文名称。
    case 'East' % 匹配东侧面。
        output = '东侧面'; % 返回东侧面中文名称。
    case 'West' % 匹配西侧面。
        output = '西侧面'; % 返回西侧面中文名称。
    case 'Top' % 匹配冷箱顶面。
        output = '顶面'; % 返回顶面中文名称。
    otherwise % 进入未知面名回退分支。
        output = char(face); % 直接返回原英文文本，便于发现新标签。
end % 结束冷箱面中英文转换分支。
end % 结束 faceChinese 函数。

function output = zoneChinese(zone) % 定义储槽区域名中英文转换函数。
% ZONECHINESE 把储槽区域英文名转换为图表使用的中文名称。

if strcmp(zone, 'Shell') % 判断区域是否为储槽筒体。
    output = '筒体'; % 返回 Shell 对应的中文名称。
elseif strcmp(zone, 'Roof') % 判断区域是否为储槽罐顶。
    output = '罐顶'; % 返回 Roof 对应的中文名称。
else % 进入未知区域名回退分支。
    output = char(zone); % 直接返回原文本，便于发现新标签。
end % 结束储槽区域中英文转换分支。
end % 结束 zoneChinese 函数。

function output = fieldTitle(fieldName) % 定义绘图变量中文标题和单位函数。
% FIELDTITLE 统一温度、主热流和异常图的中文标题及单位。

switch fieldName % 根据结构体字段名选择对应标题文本。
    case 'T' % 匹配外表面温度字段。
        output = '外表面温度场 / °C'; % 返回温度场标题及摄氏度单位。
    case 'q' % 匹配主方法热流密度字段。
        output = '主方法热流密度场 / W·m^{-2}'; % 返回热流密度标题和单位。
    case 'mask' % 匹配异常区域逻辑掩膜字段。
        output = '异常漏热区域'; % 返回异常区域标题。
    otherwise % 进入未知绘图字段回退分支。
        output = fieldName; % 直接返回原字段名，便于调试扩展。
end % 结束绘图字段标题选择分支。
end % 结束 fieldTitle 函数。

function suggestion = coldBoxSuggestion(face, verticalCoordinate, H) % 定义冷箱异常位置筛查建议函数。
% COLDBOXSUGGESTION 根据异常表面和高度位置给出筛查性现场复核方向。
% 该建议不是故障结论，必须结合结构图纸、热成像复测和检修情况确认。

if face == "Top" % 判断异常是否位于冷箱顶面。
    suggestion = "检查顶部穿箱管、阀门箱、防雨密封及顶部绝热完整性"; % 给出顶面常见检查方向。
elseif verticalCoordinate > 0.8 * H % 判断侧面异常是否位于高度上部 20% 区域。
    suggestion = "检查上部珍珠砂沉降空洞、顶部连接及穿箱件热桥"; % 给出上部沉降和热桥检查方向。
elseif verticalCoordinate < 0.15 * H % 判断侧面异常是否位于底部 15% 区域。
    suggestion = "检查底部支撑、基础连接、积水受潮及局部密封"; % 给出底部支撑和受潮检查方向。
else % 进入冷箱侧面中部异常分支。
    suggestion = "检查对应壁面珍珠砂受潮、局部空洞及穿箱件热桥"; % 给出侧面中部常见检查方向。
end % 结束冷箱异常位置建议分支。
end % 结束 coldBoxSuggestion 函数。

function suggestion = tankSuggestion(zone, secondCoordinate, H) % 定义储槽异常位置筛查建议函数。
% TANKSUGGESTION 根据储槽区域和高度位置给出筛查性现场复核方向。

if zone == "Roof" % 判断异常是否位于罐顶。
    suggestion = "检查顶部人孔、放空管根部、阀门和顶部绝热层"; % 给出罐顶常见热桥和绝热缺陷检查方向。
elseif secondCoordinate < 0.15 * H % 判断筒体异常是否位于底部 15% 区域。
    suggestion = "检查底部支撑、基础热桥、夹层密封及积水受潮"; % 给出筒体底部常见检查方向。
elseif secondCoordinate > 0.8 * H % 判断筒体异常是否位于顶部 20% 区域。
    suggestion = "检查顶部管口、气相空间邻近区域和夹层真空状态"; % 给出筒体上部常见检查方向。
else % 进入筒体中部异常分支。
    suggestion = "检查筒体夹层真空度、绝热材料沉降及相邻管口热桥"; % 给出筒体中部常见检查方向。
end % 结束储槽异常位置建议分支。
end % 结束 tankSuggestion 函数。

function safeText = safeName(inputText) % 定义跨操作系统安全文件名转换函数。
% SAFENAME 将设备编码转换为适合 Windows、macOS 和 Linux 文件名的安全字符。

safeText = regexprep(char(inputText), '[^a-zA-Z0-9_-]', '_'); % 用下划线替换字母、数字、下划线和连字符之外的字符。

if isempty(safeText) % 判断替换后文件名是否意外变成空字符串。
    safeText = 'Object'; % 使用通用后备名称防止生成无文件名的路径。
end % 结束安全文件名空值检查。
end % 结束 safeName 函数。
