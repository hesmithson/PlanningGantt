% =============================================
% GANTT CHART FROM AVAILABILITY CSV
% Uses built-in MATLAB XLSX export and PNG chart generation
% =============================================

% CSV FORMAT:
% Name,Periods
% Person 1,"01/05/2026-03/05/2026,05/05/2026-10/05/2026"
% Person 2,"02/05/2026-07/05/2026"

clear all

% =============================================
% LOAD DATA
% =============================================

scriptDir = fileparts(mfilename('fullpath'));
primaryFile = fullfile(scriptDir, 'availability_example.csv');
fallbackFile = fullfile(scriptDir, 'availability.csv');
if exist(primaryFile, 'file')
    inputFile = primaryFile;
    disp('Using availability_example.csv as input.');
elseif exist(fallbackFile, 'file')
    inputFile = fallbackFile;
    disp('Using availability.csv as input.');
else
    error('No availability CSV found. Create availability_example.csv or availability.csv in %s.', scriptDir);
end
outputFile = fullfile(scriptDir, 'availability_gantt.xlsx');
pngFile = fullfile(scriptDir, 'availability_gantt.png');

opts = detectImportOptions(inputFile, 'Delimiter', ',', 'TextType', 'string');
opts = setvartype(opts, 'string');
opts = setvaropts(opts, opts.VariableNames, 'WhitespaceRule', 'preserve', 'EmptyFieldRule', 'auto');
T = readtable(inputFile, opts);

if ~ismember('Name', T.Properties.VariableNames) || ~ismember('Periods', T.Properties.VariableNames)
    error('CSV must contain Name and Periods columns.');
end

names = string(T.Name);
periodsRaw = string(T.Periods);
periodStarts = cell(numel(names), 1);
periodEnds = cell(numel(names), 1);

dateFormats = ["dd/MM/yyyy", "yyyy-MM-dd", "MM/dd/yyyy"];
for i = 1:numel(names)
    pairs = strtrim(split(periodsRaw(i), ','));
    pairs(pairs == "") = [];

    starts = datetime.empty;
    ends = datetime.empty;
    for j = 1:numel(pairs)
        bounds = split(pairs(j), '-');
        if numel(bounds) ~= 2
            error('Invalid period token on row %d: %s', i, pairs(j));
        end
        starts(end+1,1) = parseDateTokens(strtrim(bounds(1)), dateFormats, i, 'start');
        ends(end+1,1) = parseDateTokens(strtrim(bounds(2)), dateFormats, i, 'end');
    end

    periodStarts{i} = starts;
    periodEnds{i} = ends;
end

n = numel(names);
if n == 0
    error('No people found in %s.', inputFile);
end

disp(['Loaded ', num2str(n), ' availability rows from ', inputFile]);
disp(['People: ', strjoin(cellstr(names), ', ')]);

% =============================================
% BUILD GLOBAL DATE RANGE
% =============================================

allStarts = [];
allEnds = [];

for i = 1:n
    allStarts = [allStarts; periodStarts{i}];
    allEnds = [allEnds; periodEnds{i}];
end

minDate = min(allStarts);
maxDate = max(allEnds);

dateVector = (minDate:maxDate)';
numDays = length(dateVector);

% =============================================
% BUILD AVAILABILITY MATRIX
% =============================================

availability = false(n, numDays);

for i = 1:n
    s = periodStarts{i};
    e = periodEnds{i};

    if numel(s) ~= numel(e)
        error('Row %d has mismatched start/end date counts.', i);
    end

    for j = 1:numel(s)
        if e(j) < s(j)
            error('End date is before start date on row %d range %d.', i, j);
        end
        idx = dateVector >= s(j) & dateVector <= e(j);
        availability(i, idx) = true;
    end
end

% =============================================
% CREATE EXCEL FILE WITH AVAILABILITY DATA
% =============================================

% Build date labels for the header
dateLabels = cellstr(string(dateVector,'yyyy-MM-dd'));

header = [{'Name'}, dateLabels'];

excelRows = repmat({''}, n, numDays + 1);
excelRows(:,1) = cellstr(names);
for i = 1:n
    for j = 1:numDays
        if availability(i,j)
            excelRows{i,j+1} = 'Available';
        end
    end
end

outputData = [header; excelRows];

disp(['Writing ', num2str(size(outputData,1)-1), ' person rows and ', num2str(size(outputData,2)-1), ' date columns to Excel.']);

if exist(outputFile, 'file')
    try
        delete(outputFile);
    catch
        error('Unable to delete existing file %s. Close it if it is open and try again.', outputFile);
    end
end

writecell(outputData, outputFile);

disp(['Excel file created: ', outputFile]);

% =============================================
% CREATE PNG VISUALISATION
% =============================================

plotDateLabels = cellstr(string(dateVector,'dd/MM'));
peopleCount = sum(availability, 1);
colors = lines(n);
img = ones(n+1, numDays, 3);
for i = 1:n
    for c = 1:3
        channel = img(:,:,c);
        channel(i, availability(i,:)) = colors(i,c);
        img(:,:,c) = channel;
    end
end

highlightThreshold = 12;
highlightColor = [1.0 0.85 0.6];
for j = 1:numDays
    if peopleCount(j) > highlightThreshold
        img(n+1, j, :) = reshape(highlightColor, 1, 1, 3);
    end
end

fig = figure('Visible','off','Units','pixels','Position',[100 100 max(900, 40*numDays) max(300, 40*(n+1))]);
image(img,'XData',[1 numDays],'YData',[1 n+1]);
axis xy;
set(gca,'XLim',[0.5 numDays+0.5],'YLim',[0.5 n+1+0.5]);
set(gca,'DataAspectRatio',[1 1 1]);
set(gca,'PlotBoxAspectRatio',[numDays n+1 1]);
set(gca,'XAxisLocation','top');
set(gca,'YDir','reverse');
set(gca,'XTick',1:numDays,'XTickLabelRotation',45,'TickLength',[0 0]);
if numDays > 20
    labelStep = ceil(numDays / min(20, numDays));
    compactLabels = repmat(string(''), numDays, 1);
    compactLabels(1:labelStep:end) = plotDateLabels(1:labelStep:end);
    if compactLabels(end) == ""
        compactLabels(end) = plotDateLabels(end);
    end
    set(gca,'XTickLabel',compactLabels);
else
    set(gca,'XTickLabel',plotDateLabels);
end
set(gca,'YTick',1:(n+1),'YTickLabel',[cellstr(names); 'Total']);
set(gca,'FontSize',10);
set(gca,'Box','on');
set(gca,'XGrid','off','YGrid','off');
hold on;
for x = 0.5:1:numDays+0.5
    plot([x x],[0.5 n+1+0.5],'Color',[0.8 0.8 0.8],'LineWidth',1);
end
for y = 0.5:1:n+1+0.5
    plot([0.5 numDays+0.5],[y y],'Color',[0.8 0.8 0.8],'LineWidth',1);
end
for j = 1:numDays
    text(j, n+1, num2str(peopleCount(j)), 'HorizontalAlignment', 'center', 'VerticalAlignment', 'middle', 'FontWeight', 'bold', 'Color', [0 0 0]);
end
hold off;

saveas(fig,pngFile);
close(fig);

disp(['PNG file created: ', pngFile]);

% =============================================
% DONE
% =============================================

function dt = parseDateTokens(tokens, formats, rowIdx, label)
    dt = NaT(size(tokens));
    for k = 1:numel(formats)
        try
            dtTry = datetime(tokens, 'InputFormat', formats(k));
            if all(~isnat(dtTry))
                dt = dtTry;
                return;
            end
        catch
        end
    end
    error('Unable to parse %s date tokens on row %d: %s', label, rowIdx, strjoin(cellstr(tokens), ', '));
end
