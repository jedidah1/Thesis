function excelHierarchyImport()

    topRefReq = slreq.getCurrentObject;
    if isempty(topRefReq)
        return;
    end

    % connect to Excel
    excelObj = actxserver ('Excel.Application');
    if isempty(excelObj)
        return;
    end

    % get workbook and sheet
    workbook = excelObj.Workbooks.Open(which(topRefReq.Artifact));

    % get sheet
    sheetPath = split(topRefReq.Id,'!');
    sheet = workbook.Sheets.Item(sheetPath{2});

    % get all reqs, for now all at same depth
    reqs = topRefReq.children;

    % get all spreadsheet rows with data
    raw = sheet.UsedRange.Value;
    notEmpty = cellfun(@ischar, raw);
    rowNotEmpty = arrayfun(@(x) any(notEmpty(x,:)), 1:size(notEmpty,1));

    % get outline level (or depth)
    rows = sheet.UsedRange.Rows;
    depths = arrayfun(@(x) rows.Item(x).OutlineLevel, (1:rows.Count));

    % remove empty rows and header row
    depths = depths([false rowNotEmpty(2:end)]);

    % check for alignment between activeX spreadsheet read and reqs imported
    if numel(reqs)~=numel(depths)
        excelObj.delete;
        return;
    end

    % initialize last req to top ref and depth 0
    reqLast = topRefReq;
    depthLast = 0;
    parents = zeros(20,1);  % supports up to 20 levels

    % set depth for each requirement
    
    for ii=1:numel(reqs)

        % check for depth change
        if depths(ii)>depthLast  % create new parent
            parents(depths(ii)) = reqLast.SID;
        end

        % set parent based on depth
        reqs(ii).setParent(parents(depths(ii)));

        % check for empty description --> container
        if isempty(reqs(ii).Description)
            reqs(ii).Type = 'Container';
        end

        % set depth flags for setting parent req
        reqLast = reqs(ii);
        depthLast = depths(ii);

    end

    % close connection to Excel
    excelObj.delete;

end
