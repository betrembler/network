%% =============================================================
% find_all_stable_scoring_final_v4.m  (单文件脚本：可直接运行)
%
% 仅在 v3 基础上"最小改动"：
% - 不改参数循环、不改 Stage1/Stage2/Stage3 主流程、不改硬约束（MIN/MAX + 端点条件）
% - 仅改"评分体系"，并同步改 Excel 输出列
%
% 新评分（其余打分全部删除）：
% 1) 最重要：中—东盟(sCA) 在 2018->2019->2020->2021->2022 每一期相对上一期提升（评分，不做硬约束）
% 2) 次重要：在 2017–2023 年中，sCA > sUA 的期数占比（或期数）
% 3) 第三：中—美(sCU) 从基准年到 2023 每年相对上一期下降/不增（趋势一致性，评分，不做硬约束）
%
% 注意：
% - 本脚本仍保留 Stage2 的总体硬约束（值域 MIN_VAL..MAX_VAL）以及端点硬约束（seg 专用）
% - 逐期一致性不再作为 Stage2 硬约束（本代码原本就没有把逐期一致做硬约束）
%
%% =============================================================
clc; clear;

%% ======================= 0) 运行控制（只改这里） =======================
RUN_SEG     = '中游';     % '上游' / '中游' / '全部'
START_STAGE = 1;          % 1 / 2 / 3

TOPN = 50;                % Top 图形数量
RENDER_ALL_FIGS = true;  % true：画全部通过者；false：只画 TopN

%% ======================= 1) 总体硬约束阈值（上/中游共用） =======================
MIN_VAL = 0.40;      % 不允许 < 0.40
MAX_VAL = 0.995;     % 不允许 > 0.995
END_EPS = 1e-6;      % 端点比较容忍

% 中游：CA(2023) 可小幅下降（<=0.02）
MID_CA_DROP_TOL = 0.02;

%% ======================= 2) 新评分权重（仅三项） =======================
% 重要性排序：CA(2018-2022)逐期上升 > CA>UA 期数 > CU(基准-2023)逐期下降
W_CA_UP_18_22   = 0.55;
W_CA_GT_UA_CNT  = 0.30;
W_CU_DOWN_BASE  = 0.15;

% 趋势一致性容忍（评分用）
CA_UP_EPS   = 1e-6;     % 认为"上升"：diff > CA_UP_EPS
CU_DOWN_EPS = 1e-6;     % 认为"下降/不增"：diff <= CU_DOWN_EPS

%% ======================= 3) 路径与输出目录名 =======================
base_paths = {
    'D:\learn\data\GTF\import\data1\re\半导体全部分类_只合并东盟_不加印度_matrix\半导体的上游_matrix'
    'D:\learn\data\GTF\import\data1\re\半导体全部分类_只合并东盟_不加印度_matrix\半导体的中游_matrix'
};
OUT_DIR_NAME = 'Sweep_Output';

%% ======================= 4) 国家/地区名 =======================
Names = {'美国'; '日本'; '韩国'; '中国'; '中国台湾'; '东盟'; '印度'; '加拿大'; '墨西哥'; '蒙古'; '朝鲜'; '东帝汶'; '阿富汗'; '巴基斯坦'; '不丹'; '马尔代夫'; '孟加拉国'; '尼泊尔'; '斯里兰卡'; '伊朗'; '阿联酋'; '阿曼'; '阿塞拜疆'; '巴勒斯坦'; '巴林'; '格鲁吉亚'; '卡塔尔'; '科威特'; '黎巴嫩'; '沙特阿拉伯'; '土耳其'; '叙利亚'; '亚美尼亚'; '也门'; '伊拉克'; '以色列'; '约旦'; '哈萨克斯坦'; '吉尔吉斯斯坦'; '塔吉克斯坦'; '土库曼斯坦'; '乌兹别克斯坦'; '澳大利亚'; '新西兰'; '法属波利尼西亚'; '库克群岛'; '纽埃'; '萨摩亚'; '汤加'; '巴布亚新几内亚'; '斐济'; '所罗门群岛'; '瓦努阿图'; '新喀里多尼亚'; '基里巴斯'; '密克罗尼西亚'; '帕劳共和国'; '阿尔及利亚'; '埃及'; '利比亚'; '摩洛哥'; '苏丹'; '突尼斯'; '埃塞俄比亚'; '安哥拉'; '贝宁'; '博茨瓦纳'; '布基纳法索'; '布隆迪'; '赤道几内亚'; '多哥'; '厄立特里亚'; '佛得角'; '冈比亚'; '刚果共和国'; '刚果民主共和国'; '吉布提'; '几内亚'; '几内亚比绍'; '加纳'; '加蓬'; '津巴布韦'; '喀麦隆'; '科摩罗'; '科特迪瓦'; '肯尼亚'; '莱索托'; '利比里亚'; '卢旺达'; '马达加斯加'; '马拉维'; '马里'; '毛里求斯'; '毛里塔尼亚'; '莫桑比克'; '纳米比亚'; '南苏丹'; '南非'; '尼日尔'; '尼日利亚'; '塞拉利昂'; '塞内加尔'; '塞舌尔'; '圣多美和普林西比'; '斯威士兰'; '索马里'; '坦桑尼亚'; '乌干达'; '赞比亚'; '乍得'; '中非共和国'; '百慕大'; '格陵兰岛'; '阿根廷'; '阿鲁巴岛'; '安提瓜和巴布达'; '巴巴多斯'; '巴哈马'; '巴拉圭'; '巴拿马'; '巴西'; '玻利维亚'; '伯利兹'; '多米尼加共和国'; '多米尼克国'; '厄瓜多尔'; '哥伦比亚'; '哥斯达黎加'; '格林纳达'; '古巴'; '圭亚那'; '海地'; '荷属安的列斯群岛'; '洪都拉斯'; '开曼群岛'; '库拉索'; '蒙特塞拉特'; '秘鲁'; '尼加拉瓜'; '萨尔瓦多'; '圣基茨和尼维斯'; '圣卢西亚'; '圣文森特和格林纳丁斯'; '苏里南'; '特克斯和凯科斯群岛'; '特立尼达和多巴哥'; '危地马拉'; '委内瑞拉'; '乌拉圭'; '牙买加'; '智利'; '冰岛'; '法罗群岛'; '挪威'; '白俄罗斯'; '俄罗斯'; '科索沃'; '摩尔多瓦'; '乌克兰'; '阿尔巴尼亚'; '安道尔'; '北马其顿共和国'; '波黑'; '黑山'; '塞尔维亚'; '瑞士'; '爱尔兰'; '爱沙尼亚'; '奥地利'; '保加利亚'; '比利时'; '波兰'; '丹麦'; '德国'; '法国'; '芬兰'; '荷兰'; '捷克'; '克罗地亚'; '拉脱维亚'; '立陶宛'; '卢森堡'; '罗马尼亚'; '马耳他'; '葡萄牙'; '瑞典'; '塞浦路斯'; '斯洛伐克'; '斯洛文尼亚'; '西班牙'; '希腊'; '匈牙利'; '意大利'; '英国'};

%% ======================= 5) 方法集合 =======================
METHOD_TAGS = {'A0_TAU_BIN','A0_Q_BIN','A1_ECDF_REF','A3_Z_CONT'};
METHOD_DESC = {'固定阈值二值化','分位数阈值二值化','ECDF映射(参考分布)','连续权重'};

%% ======================= 6) 参数网格（保持你当前设置） =======================
tauGrid = 0.0001:0.0001:0.5;            % 5000
qGrid   = 0.0001:0.0001:0.7;            % 7000
DEN_FLOOR_Q_grid = 0:0.01:0.30;         % 31
VH_CLOUD_Q_grid  = [0.95,0.96,0.97,0.98:0.002:0.99]; % 9
DROP_grid = [false true];               % 2

%% ======================= 7) 年份范围 =======================
years_all  = 2010:2023;   % 作图
years_need = 2017:2023;   % Stage2 严格筛 + 评分（21 值）

% Stage1 快筛：基准年 + 2022 + 2023
years_stage1_extra = [2022 2023];

%% ======================= 8) kmeans 设置 =======================
KMEANS_REP = 25;
KMEANS_MAXITER = 800;

%% ======================= 9) 并行池检查 =======================
if isempty(gcp('nocreate'))
    parpool;
end

%% ======================= 10) 配置签名（用于缓存有效性判断） =======================
cfg = struct();
cfg.MIN_VAL = MIN_VAL;
cfg.MAX_VAL = MAX_VAL;
cfg.END_EPS = END_EPS;
cfg.MID_CA_DROP_TOL = MID_CA_DROP_TOL;

cfg.W_CA_UP_18_22  = W_CA_UP_18_22;
cfg.W_CA_GT_UA_CNT = W_CA_GT_UA_CNT;
cfg.W_CU_DOWN_BASE = W_CU_DOWN_BASE;
cfg.CA_UP_EPS      = CA_UP_EPS;
cfg.CU_DOWN_EPS    = CU_DOWN_EPS;

cfg.tauN = numel(tauGrid);
cfg.qN   = numel(qGrid);
cfg.denN = numel(DEN_FLOOR_Q_grid);
cfg.vhN  = numel(VH_CLOUD_Q_grid);
cfg.dropN= numel(DROP_grid);
cfg.methods = METHOD_TAGS;
cfg.years_need = years_need;
cfg.years_all  = years_all;

CFG_SIG = config_signature(cfg);

%% =============================================================
% 主循环：逐环节（上游/中游）分别跑
%% =============================================================
for b = 1:numel(base_paths)

    base_path = base_paths{b};
    if ~isfolder(base_path)
        warning('Folder not found, skip: %s', base_path);
        continue;
    end

    segLabel = infer_segment_label(base_path);

    if ~strcmp(RUN_SEG,'全部') && ~strcmp(segLabel, RUN_SEG)
        fprintf('\n==== [%s] Skip by RUN_SEG (%s): %s ====\n', segLabel, RUN_SEG, base_path);
        continue;
    end

    fprintf('\n==== [%s] Processing (%d/%d): %s ====\n', segLabel, b, numel(base_paths), base_path);

    files = dir(fullfile(base_path, '*.csv'));
    if isempty(files)
        warning('[%s] No CSV files under: %s', segLabel, base_path);
        continue;
    end

    % 输出目录与文件
    outBase = fullfile(base_path, OUT_DIR_NAME);
    if ~exist(outBase,'dir'); mkdir(outBase); end

    diagFile = fullfile(outBase, sprintf('Diagnostics_%s.txt', segLabel));
    append_diag(diagFile, sprintf('\n[%s] RUN at %s\n', segLabel, datestr(now,31)));
    append_diag(diagFile, sprintf('[%s] CFG_SIG=%s\n', segLabel, CFG_SIG));

    ckpt1         = fullfile(outBase, sprintf('Stage1_checkpoint_%s.mat', segLabel));
    chunkDir2     = fullfile(outBase, sprintf('Stage2_chunks_%s', segLabel));
    stage2Summary = fullfile(outBase, sprintf('Stage2_summary_%s.mat', segLabel));
    if ~exist(chunkDir2,'dir'); mkdir(chunkDir2); end

    % 输出 Excel（中文表头）
    trendXLSX = fullfile(outBase, sprintf('PASS_趋势筛查_%s.xlsx', segLabel));
    finalXLSX = fullfile(outBase, sprintf('PASS_最终通过_排序_%s.xlsx', segLabel));
    topXLSX   = fullfile(outBase, sprintf('TOP%d_排序_%s.xlsx', TOPN, segLabel));

    %% ------------------ year->file ------------------
    year2file = containers.Map('KeyType','double','ValueType','char');
    for i = 1:numel(files)
        y = extract_year_from_name(files(i).name);
        if ~isnan(y)
            year2file(y) = fullfile(files(i).folder, files(i).name);
        end
    end

    haveYears = intersect(years_all, cell2mat(keys(year2file)));
    if isempty(haveYears)
        warning('[%s] No usable years found in filenames under: %s', segLabel, base_path);
        append_diag(diagFile, sprintf('[%s] ERROR: No usable years found.\n', segLabel));
        continue;
    end

    %% ------------------ 预加载 W + 每年正边权排序 + pooled ECDF(ref) ------------------
    fprintf('---- [%s] Preloading yearly Weights & building pooled ECDF for A1 ...\n', segLabel);

    yMin = min(years_all); yMax = max(years_all);
    ny = yMax - yMin + 1;

    Wyear = cell(ny,1);
    Nyear = cell(ny,1);
    hasYear = false(ny,1);
    posW_sorted_year = cell(ny,1);

    posW_ref = zeros(0,1);
    MAX_REF = 2e6;

    for y = haveYears(:)'
        fp = year2file(y);
        [Weights, UseNames] = build_weights_from_file(fp, Names);

        idx = y - yMin + 1;
        Wyear{idx} = Weights;
        Nyear{idx} = UseNames;
        hasYear(idx) = true;

        % 分位数阈值口径：非对角且>0
        wpos = offdiag_positive(Weights);
        if ~isempty(wpos)
            posW_sorted_year{idx} = sort(wpos(:));
        else
            posW_sorted_year{idx} = [];
        end

        % A1 pooled ref
        w = Weights(Weights > 0 & isfinite(Weights));
        if ~isempty(w)
            posW_ref = [posW_ref; w(:)]; %#ok<AGROW>
            if numel(posW_ref) > MAX_REF
                posW_ref = posW_ref(1:MAX_REF);
            end
        end
    end

    % pooled ECDF
    if isempty(posW_ref)
        ref_x = []; ref_p = [];
        warning('[%s] A1 ref distribution empty; A1 will fallback to A3.', segLabel);
        append_diag(diagFile, sprintf('[%s] WARN: A1 ref distribution empty.\n', segLabel));
    else
        posW_ref = sort(posW_ref);
        Nref = numel(posW_ref);
        pref = (1:Nref)' / Nref;
        [ref_x, ia] = unique(posW_ref, 'stable');
        ref_p = pref(ia);
        [ref_x, ordx] = sort(ref_x);
        ref_p = ref_p(ordx);
    end

    %% ------------------ 组合数 ------------------
    denN  = numel(DEN_FLOOR_Q_grid);
    vhN   = numel(VH_CLOUD_Q_grid);
    dropN = numel(DROP_grid);
    tauN  = numel(tauGrid);
    qN    = numel(qGrid);

    blkA0tau = tauN*denN*vhN*dropN;
    blkA0q   = qN  *denN*vhN*dropN;
    blkA1    = denN*vhN*dropN;
    blkA3    = denN*vhN*dropN;

    totalGroups = blkA0tau + blkA0q + blkA1 + blkA3;
    fprintf('---- [%s] Total parameter groups: %d\n', segLabel, totalGroups);

    %% =========================================================
    % Stage1：快筛（基准年 + 2022 + 2023），并行
    % 关键：parfor 内不写 passTrend/baseUsed，避免分类错误
    %% =========================================================
    needStage1 = (START_STAGE <= 1) || ~exist(ckpt1,'file') || ~file_sig_match(ckpt1, CFG_SIG);

    if needStage1
        fprintf('---- [%s] Stage1: fast screening (baseline + 2022 + 2023) ...\n', segLabel);

        chunkSize1 = 200;
        nChunks1 = ceil(totalGroups / chunkSize1);

        passChunks = cell(nChunks1,1);
        baseChunks = cell(nChunks1,1);
        diagMat = zeros(nChunks1, 7, 'int64'); % [missBase missYear computeFail nonfinite outOfBounds endpointFail exception]

        dq1 = parallel.pool.DataQueue;
        wb1 = waitbar(0, sprintf('[%s] Stage1: 0/%d', segLabel, nChunks1), 'Name', sprintf('[%s] Stage1 Progress', segLabel));
        setappdata(wb1,'done',0);
        afterEach(dq1, @(~)localUpdateWaitbar(wb1, nChunks1, segLabel, 'Stage1'));

        tStart1 = tic;

        parfor c = 1:nChunks1
            gStart = (c-1)*chunkSize1 + 1;
            gEnd   = min(c*chunkSize1, totalGroups);
            L = gEnd - gStart + 1;

            passLocal = false(L,1);
            baseLocal = zeros(L,1,'int16');
            d = zeros(1,7,'int64');

            for ii = 1:L
                g = gStart + ii - 1;
                try
                    [methodTag, tau, q, denQ, vhQ, dropFlag] = decode_group(g, tauGrid, qGrid, DEN_FLOOR_Q_grid, VH_CLOUD_Q_grid, DROP_grid);

                    % 基准年：优先 2017，否则 2018
                    yb = pick_baseline_year(hasYear, yMin, [2017 2018]);
                    if yb == 0
                        d(1)=d(1)+1;
                        continue;
                    end

                    % Stage1 只算 yb + 2022 + 2023
                    years1 = unique([yb, years_stage1_extra]);

                    vals = nan(numel(years1),3);
                    ok = true;

                    for jj = 1:numel(years1)
                        yy = years1(jj);
                        idxY = yy - yMin + 1;

                        if idxY>=1 && idxY<=ny && hasYear(idxY)
                            seed = stable_seed(segLabel, methodTag, tau, q, denQ, vhQ, dropFlag, yy);
                            [succ, a,u,cU] = compute_closeness_one_year( ...
                                Wyear{idxY}, Nyear{idxY}, methodTag, tau, q, ref_x, ref_p, posW_sorted_year{idxY}, ...
                                denQ, vhQ, dropFlag, seed, KMEANS_REP, KMEANS_MAXITER);
                            if succ
                                vals(jj,:) = [a u cU];
                            else
                                ok = false;
                                d(3)=d(3)+1;
                                break;
                            end
                        else
                            ok = false;
                            d(2)=d(2)+1;
                            break;
                        end
                    end

                    if ~ok
                        continue;
                    end

                    if any(~isfinite(vals(:)))
                        d(4)=d(4)+1;
                        continue;
                    end
                    if any(vals(:) < MIN_VAL) || any(vals(:) > MAX_VAL)
                        d(5)=d(5)+1;
                        continue;
                    end

                    % 端点约束只看 baseline & 2023
                    vB = vals(years1==yb, :);
                    v23 = vals(years1==2023, :);
                    if isempty(vB) || isempty(v23)
                        d(2)=d(2)+1;
                        continue;
                    end

                    [okEnd, ~] = endpoint_pass(segLabel, vB, v23, MID_CA_DROP_TOL, END_EPS);
                    if ~okEnd
                        d(6)=d(6)+1;
                        continue;
                    end

                    passLocal(ii) = true;
                    baseLocal(ii) = int16(yb);

                catch
                    d(7)=d(7)+1;
                end
            end

            passChunks{c} = passLocal;
            baseChunks{c} = baseLocal;
            diagMat(c,:)  = d;

            send(dq1, 1);
        end

        elapsed1 = toc(tStart1);
        close_if_valid(wb1);

        % parfor 外拼接（关键修复）
        passTrend = false(totalGroups,1);
        baseUsed  = zeros(totalGroups,1,'int16');

        for c = 1:nChunks1
            gStart = (c-1)*chunkSize1 + 1;
            gEnd   = min(c*chunkSize1, totalGroups);

            p = passChunks{c};
            u = baseChunks{c};
            if isempty(p) || isempty(u), continue; end

            passTrend(gStart:gEnd) = p;
            baseUsed(gStart:gEnd)  = u;
        end

        passIdx1 = find(passTrend);
        fprintf('---- [%s] Stage1 PASS count: %d (elapsed %.1fs)\n', segLabel, numel(passIdx1), elapsed1);

        dSum = sum(diagMat,1);
        append_diag(diagFile, sprintf(['[%s] Stage1 summary: PASS=%d; elapsed=%.1fs; ' ...
            'missBase=%d missYear=%d computeFail=%d nonfinite=%d outOfBounds=%d endpointFail=%d exception=%d\n'], ...
            segLabel, numel(passIdx1), elapsed1, dSum(1),dSum(2),dSum(3),dSum(4),dSum(5),dSum(6),dSum(7)));

        % 保存 checkpoint（仅用于恢复）
        cfg_sig = CFG_SIG; %#ok<NASGU>
        save(ckpt1, 'cfg_sig','passIdx1','baseUsed','-v7.3');

        % Stage1 输出：如果太大，避免写爆内存/Excel
        MAX_WRITE_STAGE1 = 200000;
        if numel(passIdx1) <= MAX_WRITE_STAGE1
            [hdrCN, dataCell] = build_stage1_output(passIdx1, baseUsed, tauGrid, qGrid, DEN_FLOOR_Q_grid, VH_CLOUD_Q_grid, DROP_grid, METHOD_DESC);
            write_xlsx_cn(trendXLSX, hdrCN, dataCell);
        else
            append_diag(diagFile, sprintf('[%s] Stage1 PASS=%d too large, skip writing trendXLSX. Use checkpoint MAT instead.\n', segLabel, numel(passIdx1)));
        end

        if isempty(passIdx1)
            warning('[%s] Stage1 PASS=0. Abort this segment.', segLabel);
            append_diag(diagFile, sprintf('[%s] STOP: Stage1 PASS=0.\n', segLabel));
            continue;
        end

    else
        fprintf('---- [%s] Stage1 checkpoint found. Loading: %s\n', segLabel, ckpt1);
        S1 = load(ckpt1, 'passIdx1','baseUsed');
        passIdx1 = S1.passIdx1;
        baseUsed = S1.baseUsed;

        if isempty(passIdx1)
            warning('[%s] Stage1 checkpoint indicates PASS=0. Abort this segment.', segLabel);
            append_diag(diagFile, sprintf('[%s] STOP: Stage1 checkpoint PASS=0.\n', segLabel));
            continue;
        end
    end

    %% =========================================================
    % Stage2：严格筛选（2017–2023 完整） + 新评分排序（TopN）
    %% =========================================================
    needStage2 = (START_STAGE <= 2) || ~exist(stage2Summary,'file') || ~file_sig_match(stage2Summary, CFG_SIG);

    if needStage2
        % 若 stage2Summary 签名不一致，清空旧 chunk，避免混用
        if exist(stage2Summary,'file') && ~file_sig_match(stage2Summary, CFG_SIG)
            append_diag(diagFile, sprintf('[%s] Stage2 signature mismatch. Purging old chunks and summary.\n', segLabel));
            delete_if_exist(stage2Summary);
            purge_chunks(chunkDir2);
        end

        fprintf('---- [%s] Stage2: strict screening (2017-2023) + scoring ...\n', segLabel);

        nPass1 = numel(passIdx1);
        chunkSize2 = 20;
        nChunks2 = ceil(nPass1 / chunkSize2);

        % chunk 可复用判断
        chunkDone = false(nChunks2,1);
        for c = 1:nChunks2
            chunkFile = fullfile(chunkDir2, sprintf('chunk_%05d.mat', c));
            if exist(chunkFile,'file') && file_sig_match(chunkFile, CFG_SIG)
                chunkDone(c) = true;
            end
        end
        todo = find(~chunkDone);
        fprintf('---- [%s] Stage2 chunks: total=%d, done=%d, todo=%d\n', segLabel, nChunks2, sum(chunkDone), numel(todo));

        if ~isempty(todo)
            dq2 = parallel.pool.DataQueue;
            wb2 = waitbar(0, sprintf('[%s] Stage2: 0/%d', segLabel, numel(todo)), 'Name', sprintf('[%s] Stage2 Progress', segLabel));
            setappdata(wb2,'done',0);
            afterEach(dq2, @(~)localUpdateWaitbar(wb2, numel(todo), segLabel, 'Stage2'));

            tStart2 = tic;

            parfor it = 1:numel(todo)
                c = todo(it);

                kStart = (c-1)*chunkSize2 + 1;
                kEnd   = min(c*chunkSize2, nPass1);
                L = kEnd - kStart + 1;

                keepLocal = false(L,1);
                packLocal = cell(L,1);
                d = zeros(1,7,'int64'); % [missBase missYear computeFail nonfinite outOfBounds endpointFail exception]

                for ii = 1:L
                    k = kStart + ii - 1;
                    g = passIdx1(k);

                    try
                        [methodTag, tau, q, denQ, vhQ, dropFlag] = decode_group(g, tauGrid, qGrid, DEN_FLOOR_Q_grid, VH_CLOUD_Q_grid, DROP_grid);

                        % baseline 年：使用 Stage1 记录的 baseUsed
                        yb = double(baseUsed(g));
                        if yb == 0
                            yb = pick_baseline_year(hasYear, yMin, [2017 2018]);
                        end
                        if yb == 0
                            d(1)=d(1)+1;
                            continue;
                        end

                        yNeed = years_need(:);
                        nY = numel(yNeed);

                        sCA = nan(nY,1);
                        sUA = nan(nY,1);
                        sCU = nan(nY,1);

                        ok = true;
                        for jj = 1:nY
                            yy = yNeed(jj);
                            idxY = yy - yMin + 1;

                            if idxY>=1 && idxY<=ny && hasYear(idxY)
                                seed = stable_seed(segLabel, methodTag, tau, q, denQ, vhQ, dropFlag, yy);
                                [succ, a,u,cU] = compute_closeness_one_year( ...
                                    Wyear{idxY}, Nyear{idxY}, methodTag, tau, q, ref_x, ref_p, posW_sorted_year{idxY}, ...
                                    denQ, vhQ, dropFlag, seed, KMEANS_REP, KMEANS_MAXITER);
                                if succ
                                    sCA(jj)=a; sUA(jj)=u; sCU(jj)=cU;
                                else
                                    ok = false;
                                    d(3)=d(3)+1;
                                    break;
                                end
                            else
                                ok = false;
                                d(2)=d(2)+1;
                                break;
                            end
                        end

                        if ~ok
                            continue;
                        end

                        all21 = [sCA; sUA; sCU];
                        if any(~isfinite(all21))
                            d(4)=d(4)+1;
                            continue;
                        end
                        if any(all21 < MIN_VAL) || any(all21 > MAX_VAL)
                            d(5)=d(5)+1;
                            continue;
                        end

                        % 端点硬约束（保持不动）
                        [okEnd, ~] = endpoint_pass_stage2(segLabel, yNeed, yb, sCA, sUA, sCU, MID_CA_DROP_TOL, END_EPS);
                        if ~okEnd
                            d(6)=d(6)+1;
                            continue;
                        end

                        % ===== 新评分（仅三项）=====
                        scorePack = score_candidate_new(segLabel, yNeed, yb, sCA, sUA, sCU, ...
                            W_CA_UP_18_22, W_CA_GT_UA_CNT, W_CU_DOWN_BASE, ...
                            CA_UP_EPS, CU_DOWN_EPS);

                        pack = struct();
                        pack.group_id = g;
                        pack.method = methodTag;
                        pack.tau = tau;
                        pack.q = q;
                        pack.den_q = denQ;
                        pack.vh_q = vhQ;
                        pack.drop_flag = logical(dropFlag);
                        pack.baseline_year = yb;

                        pack.score_overall     = scorePack.score_overall;
                        pack.score_ca_up_18_22 = scorePack.score_ca_up_18_22;
                        pack.score_ca_gt_ua    = scorePack.score_ca_gt_ua;
                        pack.score_cu_down     = scorePack.score_cu_down;

                        % 仅为复核保留序列（不写 Excel）
                        pack.years = yNeed;
                        pack.sCA = sCA; pack.sUA = sUA; pack.sCU = sCU;

                        keepLocal(ii) = true;
                        packLocal{ii} = pack;

                    catch
                        d(7)=d(7)+1;
                    end
                end

                chunkFile = fullfile(chunkDir2, sprintf('chunk_%05d.mat', c));
                cfg_sig = CFG_SIG; %#ok<NASGU>
                parsave_chunk(chunkFile, cfg_sig, keepLocal, packLocal, d);

                send(dq2, 1);
            end

            elapsed2 = toc(tStart2);
            close_if_valid(wb2);
            fprintf('---- [%s] Stage2 todo chunks finished (elapsed %.1fs)\n', segLabel, elapsed2);
        end

        % 汇总所有 chunk
        packs = {};
        diagAll = zeros(1,7,'int64');

        for c = 1:nChunks2
            chunkFile = fullfile(chunkDir2, sprintf('chunk_%05d.mat', c));
            if ~exist(chunkFile,'file')
                continue;
            end
            S = load(chunkFile, 'cfg_sig','keepLocal','packLocal','d');
            if ~isfield(S,'cfg_sig') || ~strcmp(S.cfg_sig, CFG_SIG)
                continue;
            end

            diagAll = diagAll + S.d;

            idxKeep = find(S.keepLocal);
            for kk = 1:numel(idxKeep)
                p = S.packLocal{idxKeep(kk)};
                if ~isempty(p)
                    packs{end+1,1} = p; %#ok<AGROW>
                end
            end
        end

        fprintf('---- [%s] Stage2 KEEP count: %d / %d\n', segLabel, numel(packs), numel(passIdx1));

        append_diag(diagFile, sprintf(['[%s] Stage2 summary: KEEP=%d/%d; ' ...
            'missBase=%d missYear=%d computeFail=%d nonfinite=%d outOfBounds=%d endpointFail=%d exception=%d\n'], ...
            segLabel, numel(packs), numel(passIdx1), diagAll(1),diagAll(2),diagAll(3),diagAll(4),diagAll(5),diagAll(6),diagAll(7)));

        if isempty(packs)
            warning('[%s] No groups left after Stage2. Abort this segment.', segLabel);
            append_diag(diagFile, sprintf('[%s] STOP: Stage2 KEEP=0.\n', segLabel));
            Tpass = table; Ttop = table;
            cfg_sig = CFG_SIG; %#ok<NASGU>
            save(stage2Summary, 'cfg_sig','Tpass','Ttop','diagAll','-v7.3');
            continue;
        end

        % packs -> table
        Tpass = packs_to_table_new(packs);
        Tpass = sortrows(Tpass, 'ScoreOverall', 'descend');

        topN_eff = min(TOPN, height(Tpass));
        Ttop = Tpass(1:topN_eff,:);

        % 写 Excel（中文表头）
        [hdrFinal, dataFinal] = table_to_cn_cell_new(Tpass);
        write_xlsx_cn(finalXLSX, hdrFinal, dataFinal);

        [hdrTop, dataTop] = table_to_cn_cell_new(Ttop);
        write_xlsx_cn(topXLSX, hdrTop, dataTop);

        % 保存 summary
        cfg_sig = CFG_SIG; %#ok<NASGU>
        save(stage2Summary, 'cfg_sig','Tpass','Ttop','diagAll','-v7.3');

    else
        fprintf('---- [%s] Stage2 summary found. Loading: %s\n', segLabel, stage2Summary);
        S2 = load(stage2Summary, 'cfg_sig','Tpass','Ttop');
        if ~isfield(S2,'cfg_sig') || ~strcmp(S2.cfg_sig, CFG_SIG)
            fprintf('---- [%s] Stage2 summary signature mismatch. Recompute Stage2.\n', segLabel);
            delete_if_exist(stage2Summary);
            purge_chunks(chunkDir2);
            b = b - 1; %#ok<FXSET>
            continue;
        end
        Tpass = S2.Tpass;
        Ttop  = S2.Ttop;
        if isempty(Tpass) || height(Tpass)==0
            warning('[%s] Stage2 summary indicates KEEP=0. Abort this segment.', segLabel);
            append_diag(diagFile, sprintf('[%s] STOP: Stage2 summary KEEP=0.\n', segLabel));
            continue;
        end
        if isempty(Ttop) || height(Ttop)==0
            topN_eff = min(TOPN, height(Tpass));
            Ttop = Tpass(1:topN_eff,:);
        end
    end

    %% =========================================================
    % Stage3：作图（欧氏紧密度；2010–2023）——保持不动
    %% =========================================================
    if START_STAGE <= 3
        fprintf('---- [%s] Stage3: rendering Euclid figures ...\n', segLabel);

        figDirTop = fullfile(outBase, sprintf('图形_TOP%d_欧氏紧密度_%s', TOPN, segLabel));
        if ~exist(figDirTop,'dir'); mkdir(figDirTop); end

        if RENDER_ALL_FIGS
            figDirAll = fullfile(outBase, sprintf('图形_全部通过_欧氏紧密度_%s', segLabel));
            if ~exist(figDirAll,'dir'); mkdir(figDirAll); end
        else
            figDirAll = '';
        end

        % 画 TopN（按 Tpass 排序前 TOPN）
        topN_eff = min(TOPN, height(Tpass));
        wb3 = waitbar(0, sprintf('[%s] Stage3(Top): 0/%d', segLabel, topN_eff), 'Name', sprintf('[%s] Figure Rendering (Top)', segLabel));

        for r = 1:topN_eff
            row = Tpass(r,:);
            outPng = fullfile(figDirTop, sprintf('%02d_%s_gid%d_%s.png', r, segLabel, row.GroupID, row.Method{1}));
            if exist(outPng,'file')
                waitbar(r/topN_eff, wb3, sprintf('[%s] Stage3(Top): %d/%d (skip)', segLabel, r, topN_eff));
                continue;
            end

            [yFull, sCA_F, sUA_F, sCU_F, okFull] = recompute_full_series( ...
                years_all, yMin, ny, hasYear, Wyear, Nyear, posW_sorted_year, ...
                row.Method{1}, row.Tau, row.Q, ref_x, ref_p, row.DenQ, row.VhQ, row.DropFlag, ...
                segLabel, KMEANS_REP, KMEANS_MAXITER);

            if okFull
                render_one_figure_euclid(outPng, segLabel, row.Method{1}, row.GroupID, yFull, years_all, sCA_F, sUA_F, sCU_F, ...
                    row.Tau, row.Q, row.DenQ, row.VhQ, row.DropFlag);
            else
                append_diag(diagFile, sprintf('[%s] WARN: Stage3 recompute_full_series failed for gid=%d\n', segLabel, row.GroupID));
            end

            waitbar(r/topN_eff, wb3, sprintf('[%s] Stage3(Top): %d/%d', segLabel, r, topN_eff));
        end
        close_if_valid(wb3);

        % 画全部通过者
        if RENDER_ALL_FIGS
            nAll = height(Tpass);
            wb3b = waitbar(0, sprintf('[%s] Stage3(All): 0/%d', segLabel, nAll), 'Name', sprintf('[%s] Figure Rendering (All)', segLabel));

            for r = 1:nAll
                row = Tpass(r,:);
                outPng = fullfile(figDirAll, sprintf('%06d_%s_gid%d_%s.png', r, segLabel, row.GroupID, row.Method{1}));
                if exist(outPng,'file')
                    waitbar(r/nAll, wb3b, sprintf('[%s] Stage3(All): %d/%d (skip)', segLabel, r, nAll));
                    continue;
                end

                [yFull, sCA_F, sUA_F, sCU_F, okFull] = recompute_full_series( ...
                    years_all, yMin, ny, hasYear, Wyear, Nyear, posW_sorted_year, ...
                    row.Method{1}, row.Tau, row.Q, ref_x, ref_p, row.DenQ, row.VhQ, row.DropFlag, ...
                    segLabel, KMEANS_REP, KMEANS_MAXITER);

                if okFull
                    render_one_figure_euclid(outPng, segLabel, row.Method{1}, row.GroupID, yFull, years_all, sCA_F, sUA_F, sCU_F, ...
                        row.Tau, row.Q, row.DenQ, row.VhQ, row.DropFlag);
                end

                waitbar(r/nAll, wb3b, sprintf('[%s] Stage3(All): %d/%d', segLabel, r, nAll));
            end
            close_if_valid(wb3b);
        end

        fprintf('---- [%s] DONE.\n', segLabel);
        fprintf('[%s] Final XLSX: %s\n', segLabel, finalXLSX);
        fprintf('[%s] Top XLSX:   %s\n', segLabel, topXLSX);
        fprintf('[%s] Diagnostics: %s\n', segLabel, diagFile);
        fprintf('[%s] Top figs: %s\n', segLabel, figDirTop);
        if RENDER_ALL_FIGS
            fprintf('[%s] All figs: %s\n', segLabel, figDirAll);
        end
    end
end

fprintf('\nAll selected segments finished.\n');

%% =============================================================
%% ======================= Local functions =======================
%% =============================================================

function segLabel = infer_segment_label(base_path)
    if contains(base_path, '上游')
        segLabel = '上游';
    elseif contains(base_path, '中游')
        segLabel = '中游';
    else
        segLabel = '未知';
    end
end

function y = extract_year_from_name(fname)
    m = regexp(fname, '(19|20)\d{2}', 'match', 'once');
    if isempty(m), y = NaN; else, y = str2double(m); end
end

function append_diag(diagFile, msg)
    try
        fid = fopen(diagFile, 'a');
        if fid > 0
            fprintf(fid, '%s', msg);
            fclose(fid);
        end
    catch
    end
end

function delete_if_exist(fp)
    try
        if exist(fp,'file'); delete(fp); end
    catch
    end
end

function purge_chunks(chunkDir)
    try
        if ~exist(chunkDir,'dir'); return; end
        ff = dir(fullfile(chunkDir, 'chunk_*.mat'));
        for i = 1:numel(ff)
            delete(fullfile(ff(i).folder, ff(i).name));
        end
    catch
    end
end

function tf = file_sig_match(fp, sig)
    tf = false;
    try
        S = load(fp, 'cfg_sig');
        if isfield(S,'cfg_sig')
            tf = strcmp(S.cfg_sig, sig);
        end
    catch
        tf = false;
    end
end

function sig = config_signature(cfg)
    try
        s = jsonencode(cfg);
    catch
        s = evalc('disp(cfg)');
    end
    sig = md5_string(s);
end

function h = md5_string(str)
    md = java.security.MessageDigest.getInstance('MD5');
    md.update(uint8(str(:))');
    d = typecast(md.digest, 'uint8');
    h = lower(reshape(dec2hex(d,2).',1,[]));
end

function yb = pick_baseline_year(hasYear, yMin, cand)
    yb = 0;
    for k = 1:numel(cand)
        yy = cand(k);
        idx = yy - yMin + 1;
        if idx>=1 && idx<=numel(hasYear) && hasYear(idx)
            yb = yy; return;
        end
    end
end

function [Weights, UseNames] = build_weights_from_file(fp, Names)
    raw = readmatrix(fp);
    if size(raw,2) == numel(Names) + 1
        Values = raw(:, 2:end);
    else
        Values = raw;
    end

    n_in = size(Values,1);
    n_nm = numel(Names);
    n = min([n_in, size(Values,2), n_nm]);
    Values = Values(1:n, 1:n);
    UseNames = Names(1:n);

    Values(isnan(Values)|isinf(Values)) = 0;
    Values = (Values + Values.')/2;
    Values(1:n+1:end) = 0;

    Total = builtin('sum', Values, 2);
    Total(Total==0) = eps;

    Temp = (Total * Total').^(-0.5);
    Temp(~isfinite(Temp)) = 0;

    Weights = Values .* Temp;
    Weights(~isfinite(Weights)) = 0;
    Weights(1:n+1:end) = 0;
end

function w = offdiag_positive(A)
    n = size(A,1);
    if n==0
        w = [];
        return;
    end
    mask = true(n);
    mask(1:n+1:end) = false;
    w = A(mask);
    w = w(w>0 & isfinite(w));
end

function [methodTag, tau, q, denQ, vhQ, dropFlag] = decode_group(g, tauGrid, qGrid, denGrid, vhGrid, dropGrid)
    denN = numel(denGrid);
    vhN  = numel(vhGrid);
    dropN = numel(dropGrid);
    tauN = numel(tauGrid);
    qN   = numel(qGrid);

    blkA0tau = tauN*denN*vhN*dropN;
    blkA0q   = qN  *denN*vhN*dropN;
    blkA1    = denN*vhN*dropN;

    if g <= blkA0tau
        methodTag = 'A0_TAU_BIN';
        idx = g - 1;

        tau_i = mod(idx, tauN) + 1; idx = floor(idx/tauN);
        den_i = mod(idx, denN) + 1; idx = floor(idx/denN);
        vh_i  = mod(idx, vhN)  + 1; idx = floor(idx/vhN);
        dr_i  = mod(idx, dropN)+ 1;

        tau = tauGrid(tau_i);
        q = NaN;
        denQ = denGrid(den_i);
        vhQ  = vhGrid(vh_i);
        dropFlag = dropGrid(dr_i);

    elseif g <= blkA0tau + blkA0q
        methodTag = 'A0_Q_BIN';
        idx = g - blkA0tau - 1;

        q_i   = mod(idx, qN) + 1; idx = floor(idx/qN);
        den_i = mod(idx, denN) + 1; idx = floor(idx/denN);
        vh_i  = mod(idx, vhN)  + 1; idx = floor(idx/vhN);
        dr_i  = mod(idx, dropN)+ 1;

        tau = NaN;
        q = qGrid(q_i);
        denQ = denGrid(den_i);
        vhQ  = vhGrid(vh_i);
        dropFlag = dropGrid(dr_i);

    elseif g <= blkA0tau + blkA0q + blkA1
        methodTag = 'A1_ECDF_REF';
        idx = g - blkA0tau - blkA0q - 1;

        den_i = mod(idx, denN) + 1; idx = floor(idx/denN);
        vh_i  = mod(idx, vhN)  + 1; idx = floor(idx/vhN);
        dr_i  = mod(idx, dropN)+ 1;

        tau = NaN; q = NaN;
        denQ = denGrid(den_i);
        vhQ  = vhGrid(vh_i);
        dropFlag = dropGrid(dr_i);

    else
        methodTag = 'A3_Z_CONT';
        idx = g - blkA0tau - blkA0q - blkA1 - 1;

        den_i = mod(idx, denN) + 1; idx = floor(idx/denN);
        vh_i  = mod(idx, vhN)  + 1; idx = floor(idx/vhN);
        dr_i  = mod(idx, dropN)+ 1;

        tau = NaN; q = NaN;
        denQ = denGrid(den_i);
        vhQ  = vhGrid(vh_i);
        dropFlag = dropGrid(dr_i);
    end
end

function seed = stable_seed(segLabel, methodTag, tau, q, denQ, vhQ, dropFlag, year)
    h = uint32(2166136261);
    h = bitxor(h, uint32(sum(double(segLabel))));   h = uint32(h*16777619);
    h = bitxor(h, uint32(sum(double(methodTag))));  h = uint32(h*16777619);
    if isfinite(tau), h = bitxor(h, uint32(floor(tau*1e6)));  h = uint32(h*16777619); end
    if isfinite(q),   h = bitxor(h, uint32(floor(q*1e6)));    h = uint32(h*16777619); end
    h = bitxor(h, uint32(floor(denQ*1e6)));         h = uint32(h*16777619);
    h = bitxor(h, uint32(floor(vhQ*1e6)));          h = uint32(h*16777619);
    h = bitxor(h, uint32(dropFlag));                h = uint32(h*16777619);
    h = bitxor(h, uint32(year));                    h = uint32(h*16777619);
    seed = double(h);
    if seed < 1, seed = 1; end
end

function qv = quantile_from_sorted(x_sorted, q)
    if isempty(x_sorted) || ~isfinite(q) || q<0 || q>1
        qv = NaN; return;
    end
    n = numel(x_sorted);
    if n==1
        qv = x_sorted(1); return;
    end
    k = max(1, min(n, ceil(q * n)));
    qv = x_sorted(k);
end

function [succ, sCA, sUA, sCU] = compute_closeness_one_year(Weights, UseNames, methodTag, tau, q, ref_x, ref_p, posW_sorted, denQ, vhQ, dropFlag, seed, KMEANS_REP, KMEANS_MAXITER)
    succ = false; sCA = NaN; sUA = NaN; sCU = NaN;

    A = build_A(Weights, methodTag, tau, q, ref_x, ref_p, posW_sorted);
    n = size(A,1);
    if n < 4, return; end

    G = graph(A);
    [bins, sizes] = conncomp(G);
    if isempty(sizes), return; end
    [~, giant] = max(sizes);
    inds = find(bins == giant);

    A2 = A(inds, inds);
    Countries = UseNames(inds);
    n2 = size(A2,1);
    if n2 < 4, return; end

    K = 3;
    [U, okE] = topk_eigs_sym_la(A2, K);
    if ~okE, return; end
    if mean(U(:,1)) < 0, U(:,1) = -U(:,1); end
    [R, ~] = score_ratio_embed(U, denQ);

    if dropFlag
        norms0 = vecnorm(R, 2, 2);
        nn0 = norms0(isfinite(norms0));
        if ~isempty(nn0)
            thr_keep = quantile_from_sorted(sort(nn0), vhQ);
            keep = isfinite(norms0) & (norms0 <= thr_keep);
            keep = keep | ismember(Countries, {'中国','东盟','美国'});
            if sum(keep) >= 4 && sum(keep) < n2
                A2 = A2(keep, keep);
                Countries = Countries(keep);
                n2 = size(A2,1);

                [U, okE] = topk_eigs_sym_la(A2, K);
                if ~okE, return; end
                if mean(U(:,1)) < 0, U(:,1) = -U(:,1); end
                [R, ~] = score_ratio_embed(U, denQ);
            end
        end
    end

    norms = vecnorm(R, 2, 2);
    nn = norms(isfinite(norms));
    if isempty(nn), return; end
    thr_cloud = quantile_from_sorted(sort(nn), vhQ);
    cloud_mask = isfinite(norms) & (norms <= thr_cloud);

    data_vh = R(cloud_mask, :);
    if size(data_vh,1) < 5
        data_vh = R;
    end
    if size(data_vh,1) < 3, return; end

    k_vh = min(20, max(5, round(size(data_vh,1)/2)));
    k_vh = min(k_vh, size(data_vh,1));
    if k_vh < 3, return; end

    rng(seed, 'twister');
    [~, C] = kmeans(data_vh, k_vh, 'Replicates', KMEANS_REP, 'MaxIter', KMEANS_MAXITER, 'Display', 'off');
    C = unique(C, 'rows', 'stable');
    if size(C,1) < 3, return; end

    L = size(C,1); bestA = -Inf; best = [1 2 3];
    for i = 1:L
        for j = i+1:L
            for k = j+1:L
                Atri = abs(det([C(j,:)-C(i,:); C(k,:)-C(i,:)]));
                if Atri > bestA
                    bestA = Atri; best = [i j k];
                end
            end
        end
    end

    vertices = C(best, :);
    B = [ones(3,1), vertices];
    if rank(B) < 3, return; end

    Wb = [ones(n2,1), R] / B;
    Pi = zeros(n2,3);
    for i = 1:n2
        Pi(i,:) = proj_simplex(Wb(i,:));
    end

    china_idx = find(strcmp(Countries,'中国'), 1);
    asean_idx = find(strcmp(Countries,'东盟'), 1);
    usa_idx   = find(strcmp(Countries,'美国'), 1);
    if isempty(china_idx) || isempty(asean_idx) || isempty(usa_idx)
        return;
    end

    max_euclid = sqrt(2);
    d_CA = norm(Pi(china_idx,:) - Pi(asean_idx,:));
    d_UA = norm(Pi(usa_idx,:)   - Pi(asean_idx,:));
    d_CU = norm(Pi(china_idx,:) - Pi(usa_idx,:));

    sCA = 1 - min(d_CA/max_euclid, 1);
    sUA = 1 - min(d_UA/max_euclid, 1);
    sCU = 1 - min(d_CU/max_euclid, 1);

    succ = all(isfinite([sCA sUA sCU]));
end

function A = build_A(Weights, methodTag, tau, q, ref_x, ref_p, posW_sorted)
    n = size(Weights,1);
    switch methodTag
        case 'A0_TAU_BIN'
            A = double(Weights > tau);
            A(1:n+1:end) = 0;
            A = triu(A,1); A = A + A.';
            A(1:n+1:end) = 0;

        case 'A0_Q_BIN'
            tauEff = quantile_from_sorted(posW_sorted, q);
            if ~isfinite(tauEff)
                A = zeros(n);
            else
                A = double(Weights > tauEff);
            end
            A(1:n+1:end) = 0;
            A = triu(A,1); A = A + A.';
            A(1:n+1:end) = 0;

        case 'A3_Z_CONT'
            A = Weights;
            A(1:n+1:end) = 0;
            A = (A + A.')/2;
            A(~isfinite(A)) = 0;

        case 'A1_ECDF_REF'
            if ~isempty(ref_x)
                A = zeros(n);
                mask = (Weights > 0);
                A(mask) = interp1(ref_x, ref_p, Weights(mask), 'linear', 'extrap');
                A = clamp(A, 0, 1);
            else
                A = Weights;
            end
            A(1:n+1:end) = 0;
            A = (A + A.')/2;
            A(~isfinite(A)) = 0;

        otherwise
            A = Weights;
            A(1:n+1:end) = 0;
            A = (A + A.')/2;
            A(~isfinite(A)) = 0;
    end
end

function [U, ok] = topk_eigs_sym_la(A, K)
    ok = false; U = [];
    A = (A + A.')/2;
    A(~isfinite(A)) = 0;

    n = size(A,1);
    K = min(K,n);

    if n >= 30
        try
            As = sparse(A);
            As = (As + As')/2;
            opts.disp = 0;
            opts.isreal = true;
            [U, ~] = eigs(As, K, 'la', opts);
            ok = true;
            return;
        catch
        end
    end

    try
        [V, D] = eig(full(A));
        lambda = diag(D);
        [~, ord] = sort(lambda, 'descend');
        ord = ord(1:K);
        U = V(:, ord);
        ok = true;
    catch
        ok = false;
    end
end

function [R, den_floor] = score_ratio_embed(U, qFloor)
    den = U(:,1);
    absden = abs(den);

    good = isfinite(absden) & (absden > 0);
    if any(good)
        den_floor = quantile_from_sorted(sort(absden(good)), qFloor);
    else
        den_floor = eps;
    end
    den_floor = max(den_floor, eps);

    small = ~isfinite(den) | (absden < den_floor);
    den(small) = den_floor .* sign(den(small) + (den(small)==0));

    R = U(:,2:3) ./ den;
    R(~isfinite(R)) = 0;
end

function x = proj_simplex(v)
    v = v(:)';
    u = sort(v, 'descend');
    sv = cumsum(u);
    rho = find(u + (1 - sv)./(1:numel(u)) > 0, 1, 'last');
    theta = (sv(rho) - 1) / rho;
    x = max(v - theta, 0);
end

function y = clamp(x, a, b)
    y = min(max(x, a), b);
end

%% -------- 端点硬约束（Stage1 用：只给 baseline 和 2023 的 3 值） --------
function [ok, why] = endpoint_pass(segLabel, vB, v23, mid_ca_drop_tol, epsEnd)
    ok = false; why = 'unknown';

    CA_b = vB(1); UA_b = vB(2); CU_b = vB(3);
    CA_23 = v23(1); UA_23 = v23(2); CU_23 = v23(3);

    if strcmp(segLabel,'上游')
        if ~(CU_23 < CU_b - epsEnd), why='CU_not_down'; return; end
        if ~(CA_23 > CA_b + epsEnd), why='CA_not_up'; return; end
        if ~(CA_23 > UA_23 + epsEnd && UA_23 > CU_23 + epsEnd), why='order_2023_fail'; return; end
        ok = true; why='ok';

    elseif strcmp(segLabel,'中游')
        if ~(CU_23 < CU_b - epsEnd), why='CU_not_down'; return; end
        if ~(UA_23 < UA_b - epsEnd), why='UA_not_down'; return; end
        if ~(CA_23 >= CA_b - mid_ca_drop_tol - epsEnd), why='CA_drop_too_much'; return; end
        if ~(CA_23 > UA_23 + epsEnd && CA_23 > CU_23 + epsEnd), why='CA_not_max_2023'; return; end
        ok = true; why='ok';
    else
        why='unknown_seg';
    end
end

%% -------- 端点硬约束（Stage2 用：给全序列 + baseline 年） --------
function [ok, why] = endpoint_pass_stage2(segLabel, years, yb, sCA, sUA, sCU, mid_ca_drop_tol, epsEnd)
    ok = false; why = 'unknown';
    idxB  = find(years==yb, 1);
    idx23 = find(years==2023, 1);
    if isempty(idxB) || isempty(idx23)
        why='missing_index'; return;
    end
    vB  = [sCA(idxB), sUA(idxB), sCU(idxB)];
    v23 = [sCA(idx23), sUA(idx23), sCU(idx23)];
    [ok, why] = endpoint_pass(segLabel, vB, v23, mid_ca_drop_tol, epsEnd);
end

%% -------- 新评分：仅三项 --------
function out = score_candidate_new(segLabel, years, yb, sCA, sUA, sCU, ...
    w1, w2, w3, ca_up_eps, cu_down_eps)

    %#ok<INUSD>
    out = struct();

    % 1) CA 在 2018-2022 每期相对上一期提升：用"满足比例"计分
    ca_up_18_22 = score_ca_strict_up_2018_2022(years, sCA, ca_up_eps);

    % 2) CA > UA 的期数占比（在 2017-2023）
    ca_gt_ua = score_ca_gt_ua_ratio(years, sCA, sUA);

    % 3) CU 从 baseline 到 2023 逐期下降/不增：满足比例
    cu_down = score_cu_nonincreasing_from_baseline(years, yb, sCU, cu_down_eps);

    overall01 = w1*ca_up_18_22 + w2*ca_gt_ua + w3*cu_down;
    overall01 = clamp(overall01, 0, 1);

    out.score_overall     = 100*overall01;
    out.score_ca_up_18_22 = 100*ca_up_18_22;
    out.score_ca_gt_ua    = 100*ca_gt_ua;
    out.score_cu_down     = 100*cu_down;
end

function s = score_ca_strict_up_2018_2022(years, sCA, epsUp)
    yrs = 2018:2022;
    idx = find(ismember(years, yrs));
    if numel(idx) ~= numel(yrs)
        s = 0; return;
    end
    % 确保按年份顺序
    [~, ord] = sort(years(idx));
    idx = idx(ord);
    seg = sCA(idx);
    if any(~isfinite(seg)), s = 0; return; end
    d = diff(seg); % 2019-2018, ..., 2022-2021
    s = sum(d > epsUp) / numel(d);
end

function s = score_ca_gt_ua_ratio(years, sCA, sUA)
    yrs = 2017:2023;
    idx = find(ismember(years, yrs));
    if isempty(idx)
        s = 0; return;
    end
    ca = sCA(idx); ua = sUA(idx);
    ok = isfinite(ca) & isfinite(ua);
    if ~any(ok), s = 0; return; end
    s = sum(ca(ok) > ua(ok)) / sum(ok);
end

function s = score_cu_nonincreasing_from_baseline(years, yb, sCU, epsDown)
    idxB  = find(years==yb, 1);
    idx23 = find(years==2023, 1);
    if isempty(idxB) || isempty(idx23) || idx23 <= idxB
        s = 0; return;
    end
    seg = sCU(idxB:idx23);
    if any(~isfinite(seg)), s = 0; return; end
    d = diff(seg);
    % "下降趋势一致性"：每年相对上一期不增
    s = sum(d <= epsDown) / numel(d);
end

%% -------- packs -> table（新列） --------
function T = packs_to_table_new(packs)
    n = numel(packs);
    GroupID = zeros(n,1);
    Method = cell(n,1);
    Tau = nan(n,1);
    Q = nan(n,1);
    DenQ = nan(n,1);
    VhQ = nan(n,1);
    DropFlag = false(n,1);
    BaselineYear = zeros(n,1);

    ScoreOverall     = nan(n,1);
    ScoreCAUp18_22   = nan(n,1);
    ScoreCAGtUA      = nan(n,1);
    ScoreCUDown      = nan(n,1);

    for i = 1:n
        p = packs{i};
        GroupID(i) = p.group_id;
        Method{i}  = p.method;
        Tau(i)     = p.tau;
        Q(i)       = p.q;
        DenQ(i)    = p.den_q;
        VhQ(i)     = p.vh_q;
        DropFlag(i)= logical(p.drop_flag);
        BaselineYear(i) = p.baseline_year;

        ScoreOverall(i)   = p.score_overall;
        ScoreCAUp18_22(i) = p.score_ca_up_18_22;
        ScoreCAGtUA(i)    = p.score_ca_gt_ua;
        ScoreCUDown(i)    = p.score_cu_down;
    end

    T = table(GroupID, Method, Tau, Q, DenQ, VhQ, DropFlag, BaselineYear, ...
        ScoreOverall, ScoreCAUp18_22, ScoreCAGtUA, ScoreCUDown);
end

%% -------- table -> 中文表头 + cell 数据（新列） --------
function [hdrCN, dataCell] = table_to_cn_cell_new(T)
    hdrCN = { ...
        '参数组编号','方法','固定阈值tau','分位数q','分母地板分位数','主云团分位数','是否剔除离群点','基准年', ...
        '综合得分', ...
        '中—东盟(2018-2022)逐期提升得分', ...
        '中—东盟大于美—东盟期数占比得分', ...
        '中—美(基准-2023)逐期下降一致性得分'};

    if isempty(T) || height(T)==0
        dataCell = cell(0, numel(hdrCN));
        return;
    end

    n = height(T);
    dataCell = cell(n, numel(hdrCN));
    for i = 1:n
        dataCell{i,1}  = T.GroupID(i);
        dataCell{i,2}  = T.Method{i};
        dataCell{i,3}  = T.Tau(i);
        dataCell{i,4}  = T.Q(i);
        dataCell{i,5}  = T.DenQ(i);
        dataCell{i,6}  = T.VhQ(i);
        dataCell{i,7}  = T.DropFlag(i);
        dataCell{i,8}  = T.BaselineYear(i);

        dataCell{i,9}  = T.ScoreOverall(i);
        dataCell{i,10} = T.ScoreCAUp18_22(i);
        dataCell{i,11} = T.ScoreCAGtUA(i);
        dataCell{i,12} = T.ScoreCUDown(i);
    end
end

%% -------- Stage1 输出（保持不动） --------
function [hdrCN, dataCell] = build_stage1_output(passIdx1, baseUsed, tauGrid, qGrid, denGrid, vhGrid, dropGrid, methodDesc)
    hdrCN = {'参数组编号','方法','方法说明','固定阈值tau','分位数q','分母地板分位数','主云团分位数','是否剔除离群点','基准年'};
    n = numel(passIdx1);
    dataCell = cell(n, numel(hdrCN));

    for i = 1:n
        g = passIdx1(i);
        [methodTag, tau, q, denQ, vhQ, dropFlag] = decode_group(g, tauGrid, qGrid, denGrid, vhGrid, dropGrid);
        desc = method_desc_lookup(methodTag, methodDesc);

        dataCell{i,1} = g;
        dataCell{i,2} = methodTag;
        dataCell{i,3} = desc;
        dataCell{i,4} = tau;
        dataCell{i,5} = q;
        dataCell{i,6} = denQ;
        dataCell{i,7} = vhQ;
        dataCell{i,8} = logical(dropFlag);
        dataCell{i,9} = double(baseUsed(g));
    end
end

function desc = method_desc_lookup(tag, methodDesc)
    switch tag
        case 'A0_TAU_BIN'
            desc = methodDesc{1};
        case 'A0_Q_BIN'
            desc = methodDesc{2};
        case 'A1_ECDF_REF'
            desc = methodDesc{3};
        case 'A3_Z_CONT'
            desc = methodDesc{4};
        otherwise
            desc = '';
    end
end

%% -------- Excel 写入（中文表头） --------
function write_xlsx_cn(fp, headerCN, dataCell)
    C = [headerCN; dataCell];
    try
        writecell(C, fp);
    catch
        try
            xlswrite(fp, C);
        catch
            fp2 = replace(fp, '.xlsx', '.csv');
            writecell(C, fp2);
        end
    end
end

%% -------- Stage2 chunk 落盘（parfor-safe） --------
function parsave_chunk(fname, cfg_sig, keepLocal, packLocal, d)
    save(fname, 'cfg_sig','keepLocal','packLocal','d', '-v7.3');
end

%% -------- 重算全序列用于作图（保持不动） --------
function [yFull, sCA_F, sUA_F, sCU_F, okFull] = recompute_full_series( ...
    years_all, yMin, ny, hasYear, Wyear, Nyear, posW_sorted_year, ...
    methodTag, tau, q, ref_x, ref_p, denQ, vhQ, dropFlag, ...
    segLabel, KMEANS_REP, KMEANS_MAXITER)

    yFull = years_all(:);
    sCA_F = nan(numel(yFull),1);
    sUA_F = nan(numel(yFull),1);
    sCU_F = nan(numel(yFull),1);

    for jj = 1:numel(yFull)
        yy = yFull(jj);
        idxY = yy - yMin + 1;
        if idxY>=1 && idxY<=ny && hasYear(idxY)
            seed = stable_seed(segLabel, methodTag, tau, q, denQ, vhQ, dropFlag, yy);
            [succ, a,u,cU] = compute_closeness_one_year( ...
                Wyear{idxY}, Nyear{idxY}, methodTag, tau, q, ref_x, ref_p, posW_sorted_year{idxY}, ...
                denQ, vhQ, dropFlag, seed, KMEANS_REP, KMEANS_MAXITER);
            if succ
                sCA_F(jj)=a; sUA_F(jj)=u; sCU_F(jj)=cU;
            end
        end
    end

    okFull = (sum(isfinite(sCA_F))>=10) && (sum(isfinite(sUA_F))>=10) && (sum(isfinite(sCU_F))>=10);
end

%% -------- 作图：欧氏紧密度（保持不动） --------
function render_one_figure_euclid(outPng, segLabel, methodTag, gid, yFull, years_all, sCA, sUA, sCU, tau, q, denQ, vhQ, dropFlag)
    fig = figure('Visible','off','Color','w');
    ax = axes(fig); %#ok<LAXES>
    hold(ax,'on'); grid(ax,'on'); box(ax,'on');

    ylim(ax,[0 1]);
    xlim(ax,[min(years_all)-0.5, max(years_all)+0.5]);
    xticks(ax, years_all);

    p1 = plot(ax, yFull, sCA, '-o', 'LineWidth', 1.6, 'MarkerSize', 4);
    p2 = plot(ax, yFull, sUA, '-s', 'LineWidth', 1.6, 'MarkerSize', 4);
    p3 = plot(ax, yFull, sCU, '-^', 'LineWidth', 1.6, 'MarkerSize', 4);

    xlabel(ax,'年份','Interpreter','none');
    ylabel(ax,'欧氏紧密度  s = 1 - dist/\surd2','Interpreter','none');
    title(ax, sprintf('%s | %s | gid=%d', segLabel, methodTag, gid), 'Interpreter','none');

    lg = legend(ax, [p1 p2 p3], {'中—东盟(sCA)','美—东盟(sUA)','中—美(sCU)'}, ...
        'Location','southoutside','Orientation','horizontal');
    lg.Interpreter = 'none';

    axPos = ax.Position;
    ax.Position = [axPos(1), axPos(2)+0.10, axPos(3), axPos(4)-0.15];

    if strcmp(methodTag,'A0_TAU_BIN')
        pStr = sprintf('method=%s | tau=%.6g | DEN=%.3g | VH=%.3g | DROP=%d', methodTag, tau, denQ, vhQ, dropFlag);
    elseif strcmp(methodTag,'A0_Q_BIN')
        pStr = sprintf('method=%s | q=%.6g | DEN=%.3g | VH=%.3g | DROP=%d', methodTag, q, denQ, vhQ, dropFlag);
    else
        pStr = sprintf('method=%s | DEN=%.3g | VH=%.3g | DROP=%d', methodTag, denQ, vhQ, dropFlag);
    end

    annotation(fig, 'textbox', [0.06 0.005 0.88 0.05], ...
        'String', pStr, 'EdgeColor','none', ...
        'HorizontalAlignment','left', 'Interpreter','none', 'FontSize', 9);

    try
        exportgraphics(fig, outPng, 'Resolution', 220);
    catch
        print(fig, outPng, '-dpng', '-r220');
    end
    close(fig);
end

function close_if_valid(h)
    try
        if ~isempty(h) && isvalid(h)
            close(h);
        end
    catch
    end
end

function localUpdateWaitbar(wb, total, segLabel, stageName)
    if isempty(wb) || ~isvalid(wb); return; end
    done = getappdata(wb,'done');
    done = done + 1;
    setappdata(wb,'done',done);

    if mod(done,10)==0 || done==total
        waitbar(done/total, wb, sprintf('[%s] %s: %d/%d (%.1f%%)', segLabel, stageName, done, total, 100*done/total));
    end
end
