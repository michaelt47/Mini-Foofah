const MAX_CANDIDATE_PROGRAMS = 4;
const MAX_SEARCH_DEPTH = 25;
const BEAM_WIDTH = 80;
const OPERATION_BRANCH_LIMIT = 90;
const MAX_SELECTED_CELLS = 1800;
const QUICK_SEARCH_MAX_DEPTH = 8;
const WIDE_BEAM_WIDTH = 400;
const WIDE_BEAM_UNIQUE_MULTIPLIER = 2;
const WIDE_SEARCH_MAX_DEPTH = 16;
const WIDE_SEARCH_MAX_CELLS = 90;
const PREVIEW_ROWS = 5;
const PREVIEW_COLUMNS = 3;


// Sidebar

function onOpen() {
    SpreadsheetApp.getUi()
        .createMenu('Mini-Foofah')
        .addItem('Open tool in Sidebar', 'showSidebar')
        .addToUi();
}

function showSidebar() {
    const html = HtmlService.createHtmlOutputFromFile('Sidebar')
        .setTitle('Mini-Foofah')
        .setWidth(460);
    SpreadsheetApp.getUi().showSidebar(html);
}

// Sidebar Button Action Handlers

function getActiveSelection() {
    const sheet = SpreadsheetApp.getActiveSheet();
    const range = sheet.getActiveRange();
    if (!range) {
        return { ok: false, message: 'No active selection' };
    }
    const values = normalizeTable(range.getDisplayValues());
    return {
        ok: true,
        sheetName: sheet.getName(),
        a1Notation: range.getA1Notation(),
        row: range.getRow(),
        column: range.getColumn(),
        numRows: range.getNumRows(),
        numColumns: range.getNumColumns(),
        values: values,
        preview: buildPreview(values, PREVIEW_ROWS, PREVIEW_COLUMNS)
    };
}

function synthesizeFromIOExamples(inputSelection, outputSelection) {
    try {
        const sheet = SpreadsheetApp.getActiveSheet();
        const inputRange = sheet.getRange(inputSelection);
        const outputRange = sheet.getRange(outputSelection);
        const inputValues = normalizeTable(inputRange.getDisplayValues());
        const outputValues = normalizeTable(outputRange.getDisplayValues());
        const synthesis = synthesizePrograms(inputValues, outputValues);
        return {
            ok: true,
            input: {
                sheetName: sheet.getName(),
                a1Notation: inputSelection,
                rows: inputValues.length,
                columns: inputValues[0] ? inputValues[0].length : 0,
                preview: buildPreview(inputValues, PREVIEW_ROWS, PREVIEW_COLUMNS)
            },
            output: {
                sheetName: sheet.getName(),
                a1Notation: outputSelection,
                rows: outputValues.length,
                columns: outputValues[0] ? outputValues[0].length : 0,
                preview: buildPreview(outputValues, PREVIEW_ROWS, PREVIEW_COLUMNS)
            },
            candidates: synthesis.candidates,
            searchStats: synthesis.searchStats
        };
    } catch (error) {
        return { ok: false, message: 'Unable to synthesize from examples: ' + error.message };
    }
}

function applyProgramToSelection(program) {
    try {
        const operations = program.operations
            .map((operation) => prepareOperation(operation))
            .filter((operation) => Boolean(operation));
        const shape = program.inputShape;
        const inputShape = {
            rows: Math.max(1, Number(shape.rows || 1)),
            columns: Math.max(1, Number(shape.columns || 1))
        };
        const programLabel = String(program.label || 'program').trim();
        const sheet = SpreadsheetApp.getActiveSheet();
        const range = sheet.getActiveRange();
        if (!range) {
            throw new Error('No active selection');
        }
        const expectedRows = inputShape.rows;
        const expectedColumns = inputShape.columns;
        if (range.getNumRows() !== expectedRows || range.getNumColumns() !== expectedColumns) {
            throw new Error(
                'Input size does not match program. Select ' + 
                expectedRows + ' rows x ' + expectedColumns +
                ' columns before applying this program.'
            );
        }
        const selectedValues = normalizeTable(range.getDisplayValues());
        const transformed = applyProgramOperations(selectedValues, operations);
        range.clearContent();
        if (transformed.length && transformed[0] && transformed[0].length) {
            const targetRange = sheet.getRange(
                range.getRow(),
                range.getColumn(),
                transformed.length,
                transformed[0].length
            );
            targetRange.setValues(transformed);
        }
        return {
            ok: true,
            message: 'Applied "' + programLabel + '" to ' + range.getA1Notation() + '.',
            outputShape: {
                rows: transformed.length,
                columns: transformed[0] ? transformed[0].length : 0
            }
        };
    } catch (error) {
        return { ok: false, message: 'Unable to apply program: ' + error.message };
    }
}

// Program Synthesis

function synthesizePrograms(inputValues, outputValues) {
    const searchStats = {
        depth: 0,
        statesExpanded: 0,
        matchCount: 0
    };

    if (tablesEqual(inputValues, outputValues)) {
        return {
            candidates: [
                buildCandidate(inputValues, outputValues, {
                    table: inputValues,
                    operations: [],
                    score: 1
                }, 1)
            ],
            searchStats: searchStats
        };
    }

    let matchStates = [];
    const useWidenedSearch = shouldTryWidenedBeamSearch(inputValues, outputValues);
    const quickDepthLimit = useWidenedSearch
        ? Math.min(MAX_SEARCH_DEPTH, QUICK_SEARCH_MAX_DEPTH)
        : MAX_SEARCH_DEPTH;
    const searchedStates = collectStatesForTable(inputValues, outputValues, searchStats, {
        maxDepth: quickDepthLimit
    });
    if (searchedStates.length) {
        matchStates = matchStates.concat(searchedStates);
    }

    if (!matchStates.length && useWidenedSearch) {
        const widenedStates = collectStatesForTable(inputValues, outputValues, searchStats, {
            beamWidth: WIDE_BEAM_WIDTH,
            uniqueMultiplier: WIDE_BEAM_UNIQUE_MULTIPLIER,
            maxDepth: Math.min(MAX_SEARCH_DEPTH, WIDE_SEARCH_MAX_DEPTH)
        });
        if (widenedStates.length) {
            matchStates = matchStates.concat(widenedStates);
        }
    }

    if (!matchStates.length && quickDepthLimit < MAX_SEARCH_DEPTH) {
        const deepStates = collectStatesForTable(inputValues, outputValues, searchStats);
        if (deepStates.length) {
            matchStates = matchStates.concat(deepStates);
        }
    }

    if (!matchStates.length) {
        const rowComposedState = synthesizeIndependentRowsProgram(inputValues, outputValues);
        if (rowComposedState && tablesEqual(rowComposedState.table, outputValues)) {
            matchStates.push(rowComposedState);
        }
    }
    matchStates = dedupeStatesByProgram(matchStates).sort(compareStates);
    
    searchStats.matchCount = matchStates.length;
    const chosenStates = matchStates.slice(0, MAX_CANDIDATE_PROGRAMS);
    const candidates = chosenStates.map((state, index) =>
        buildCandidate(inputValues, outputValues, state, index + 1)
    );
    return { candidates: candidates, searchStats: searchStats };
}

function shouldTryWidenedBeamSearch(inputTable, outputTable) {
    const input = normalizeTable(inputTable);
    const output = normalizeTable(outputTable);
    const inputRows = input.length;
    const outputRows = output.length;
    const inputColumns = input[0] ? input[0].length : 0;
    const outputColumns = output[0] ? output[0].length : 0;
    if (!inputRows || !outputRows || !inputColumns || !outputColumns) { return false; }
    if (inputRows !== outputRows) { return false; }
    if (Math.abs(inputColumns - outputColumns) > 2) { return false; }
    if (cellCount(input) > WIDE_SEARCH_MAX_CELLS || cellCount(output) > WIDE_SEARCH_MAX_CELLS) { return false; }
    return true;
}

function collectStatesForTable(inputTable, outputTable, searchStats, options) {
    const beamWidth = Math.max(1, Number(options && options.beamWidth ? options.beamWidth : BEAM_WIDTH));
    const uniqueMultiplier = Math.max(
        1,
        Number(options && options.uniqueMultiplier ? options.uniqueMultiplier : 2)
    );
    const maxDepth = Math.max(1, Number(options && options.maxDepth ? options.maxDepth : MAX_SEARCH_DEPTH));
    let frontier = [{
        table: inputTable,
        operations: [],
        score: progressScore(inputTable, outputTable)
    }];
    const visited = Object.create(null);
    visited[tableKey(inputTable)] = { depth: 0, score: frontier[0].score };
    let matchStates = [];
    for (let depth = 1; depth <= maxDepth; depth++) {
        if (searchStats) {
            searchStats.depth = Math.max(searchStats.depth || 0, depth);
        }
        const nextStates = [];
        frontier.forEach((state) => {
            const operationChoices = proposeOperations(state.table, outputTable);
            if (searchStats) {
                searchStats.statesExpanded += operationChoices.length;
            }
            operationChoices.forEach((choice) => {
                const operations = state.operations.concat([choice.operation]);
                const score = progressScore(choice.nextTable, outputTable);
                const key = tableKey(choice.nextTable);
                const seen = visited[key];
                if (seen && seen.depth <= depth && seen.score >= score) { return; }
                
                visited[key] = { depth: depth, score: score };
                nextStates.push({
                    table: choice.nextTable,
                    operations: operations,
                    score: score
                });
            });
        });
        if (!nextStates.length) { break; }

        const uniqueProgramStates = dedupeStatesByProgram(nextStates)
            .sort(compareStates)
            .slice(0, beamWidth * uniqueMultiplier);
        let foundMatchAtThisDepth = false;
        uniqueProgramStates.forEach((state) => {
            if (tablesEqual(state.table, outputTable)) {
                matchStates.push(state);
                foundMatchAtThisDepth = true;
            }
        });
        if (foundMatchAtThisDepth) {
            return dedupeStatesByProgram(matchStates).sort(compareStates);
        }
       
        frontier = uniqueProgramStates.slice(0, beamWidth);
        if (!frontier.length) { break; }
    }
    
    const columnComposedState = synthesizeIndependentColumnsProgram(inputTable, outputTable);
    if (columnComposedState && tablesEqual(columnComposedState.table, outputTable)) {
        matchStates.push(columnComposedState);
    }
    return dedupeStatesByProgram(matchStates).sort(compareStates);
}

// Row Group Synthesis

function synthesizeRowGroupProgram(inputTable, outputTable) {
    const rows = inputTable.length;
    const columns = inputTable[0] ? inputTable[0].length : 0;
    if (rows !== outputTable.length || columns !== (outputTable[0] ? outputTable[0].length : 0)) { return null; }
    
    const rowGroup = differingRowGroup(inputTable, outputTable);
    if (!rowGroup) { return null;}
    if (rowGroup.start === 0 && rowGroup.end === rows - 1) { return null; }

    const rowGroupStates = collectStatesForRowGroup(inputTable, outputTable, rowGroup, null);
    if (!rowGroupStates.length) { return null; }

    for (let i = 0; i < rowGroupStates.length; i++) {
        const state = rowGroupStates[i];
        const candidateTable = state.table;
        if (tablesEqual(candidateTable, outputTable)) {
            return { table: candidateTable, operations: state.operations, score: 1 };
        }

        const blankColumns = allBlankColumnIndices(candidateTable);
        if (blankColumns.length) {
            const cleanupDelete = { type: 'delete', axis: 'columns', indices: blankColumns };
            const cleanedTable = applyOperation(candidateTable, cleanupDelete);
            if (tablesEqual(cleanedTable, outputTable)) {
                const operations = state.operations.concat([cleanupDelete]);
                return {
                    table: cleanedTable,
                    operations: operations,
                    score: 1
                };
            }
        }
    }
    return null;
}

function differingRowGroup(leftTable, rightTable) {
    const rows = Math.min(leftTable.length, rightTable.length);
    const columns = Math.min(leftTable[0] ? leftTable[0].length : 0, rightTable[0] ? rightTable[0].length : 0);
    if (!rows || !columns) { return null; }
    let start = -1;
    for (let i = 0; i < rows; i++) {
        if (!rowsEqual(leftTable[i], rightTable[i])) {
            start = i;
            break;
        }
    }
    if (start === -1) { return null; }
    let end = rows - 1;
    for (let i = rows - 1; i >= 0; i--) {
        if (!rowsEqual(leftTable[i], rightTable[i])) {
            end = i;
            break;
        }
    }
    return { start: start, end: end };
}

function rowsEqual(leftRow, rightRow) {
    if (leftRow.length !== rightRow.length) { return false; }
    for (let i = 0; i < leftRow.length; i++) {
        if (String(leftRow[i] || '') !== String(rightRow[i] || '')) { return false; }
    }
    return true;
}

function collectStatesForRowGroup(inputTable, outputTable, rowGroup, searchStats) {
    const inputRows = selectRowGroupRows(inputTable, rowGroup);
    const outputRows = selectRowGroupRows(outputTable, rowGroup);
    let frontier = [{
        table: inputTable,
        operations: [],
        score: progressScore(inputRows, outputRows)
    }];

    const visited = Object.create(null);
    visited[tableKey(inputTable)] = { depth: 0, score: frontier[0].score };
    let matchStates = [];
    for (let depth = 1; depth <= MAX_SEARCH_DEPTH; depth++) {
        if (searchStats) {
            searchStats.depth = Math.max(searchStats.depth || 0, depth);
        }
        const nextStates = [];
        frontier.forEach((state) => {
            const selectedRows = selectRowGroupRows(state.table, rowGroup);
            if (!selectedRows) { return; }
            const operationChoices = proposeOperations(selectedRows, outputRows);
            if (searchStats) {
                searchStats.statesExpanded += operationChoices.length;
            }
            operationChoices.forEach((choice) => {
                const groupOperation = attachRowGroupToOperation(choice.operation, rowGroup);
                if (!groupOperation) { return; }

                const nextTable = applyOperation(state.table, groupOperation);
                if (tablesEqual(nextTable, state.table)) { return; }

                const nextSelectedRows = selectRowGroupRows(nextTable, rowGroup);
                if (!nextSelectedRows) { return; }

                const operations = state.operations.concat([groupOperation]);
                const score = progressScore(nextSelectedRows, outputRows);
                const key = tableKey(nextTable);
                const seen = visited[key];
                if (seen && seen.depth <= depth && seen.score >= score) { return; }

                visited[key] = { depth: depth, score: score };
                nextStates.push({
                    table: nextTable,
                    operations: operations,
                    score: score
                });
            });
        });

        if (!nextStates.length) { break; }

        const uniqueStates = dedupeStatesByProgram(nextStates)
            .sort(compareStates).slice(0, BEAM_WIDTH * 2);
        let foundMatchAtThisDepth = false;
        uniqueStates.forEach((state) => {
            if (tablesEqual(state.table, outputTable)) {
                matchStates.push(state);
                foundMatchAtThisDepth = true;
            }
        });
        if (foundMatchAtThisDepth) {
            return dedupeStatesByProgram(matchStates).sort(compareStates);
        }
        frontier = uniqueStates.slice(0, BEAM_WIDTH);
        if (!frontier.length) { break; }
    }

    return dedupeStatesByProgram(matchStates).sort(compareStates);
}

function attachRowGroupToOperations(operations, rowGroup) {
    const rowGroupOps = [];
    for (let i = 0; i < operations.length; i++) {
        const rowGroupOp = attachRowGroupToOperation(operations[i], rowGroup);
        if (!rowGroupOp) { return null; }
        rowGroupOps.push(rowGroupOp);
    }
    return rowGroupOps;
}

function attachRowGroupToOperation(operation, rowGroup) {
    const op = prepareOperation(operation);
    if (!op || !canUseRowGroup(op)) { return null; }
    return prepareOperation(Object.assign({}, op, {
        rowGroup: {
            start: rowGroup.start,
            end: rowGroup.end
        }
    }));
}

function selectRowGroupRows(table, rowGroup) {
    const start = Number(rowGroup && rowGroup.start);
    const end = Number(rowGroup && rowGroup.end);
    if (
        !Number.isInteger(start) || !Number.isInteger(end) ||
        start < 0 || end < start || end >= table.length
    ) {
        return null;
    }
    return table.slice(start, end + 1).map((row) => row.slice());
}

function allBlankColumnIndices(table) {
    const input = normalizeTable(table);
    const columns = input[0] ? input[0].length : 0;
    const indices = [];
    for (let c = 0; c < columns; c++) {
        let blank = true;
        for (let r = 0; r < input.length; r++) {
            if (!isBlank(input[r][c])) {
                blank = false;
                break;
            }
        }
        if (blank) { indices.push(c); }
    }
    return indices;
}

function synthesizeIndependentRowsProgram(inputTable, outputTable) {
    const rows = inputTable.length;
    const columns = inputTable[0] ? inputTable[0].length : 0;
    if (!rows || rows !== outputTable.length) { return null; }
    if (!columns || columns !== (outputTable[0] ? outputTable[0].length : 0)) { return null; }

    let current = inputTable;
    const operations = [];
    for (let row = 0; row < rows; row++) {
        if (rowMatchesOutputWithBlankTail(current[row], outputTable[row])) { continue; }
        const rowInput = normalizeTable([current[row].slice()]);
        const rowOutput = normalizeTable([outputTable[row].slice()]);
        const rowStates = collectStatesForTable(rowInput, rowOutput, null);
        if (!rowStates.length) { return null; }
        
        let solved = false;
        for (let i = 0; i < rowStates.length && i < 4; i++) {
            const rowGroupOps = attachRowGroupToOperations(rowStates[i].operations, { start: row, end: row });
            if (!rowGroupOps) { continue; }
            const candidate = applyProgramOperations(current, rowGroupOps);
            if (rowMatchesOutputWithBlankTail(candidate[row], outputTable[row])) {
                current = candidate;
                const blankColumns = allBlankColumnIndices(current);
                if (blankColumns.length && (current[0] ? current[0]. length : 0) > columns) {
                    current = applyOperation(current, {
                        type: 'delete',
                        axis: 'columns',
                        indices: blankColumns
                    });
                }
                operations.push.apply(operations, rowGroupOps);
                solved = true;
                break;
            }
        }
        if (!solved) {
            return null;
        }
    }
    if (!tablesEqual(current, outputTable)) {
        const blankColumns = allBlankColumnIndices(current);
        if (blankColumns.length) {
            const cleanupDelete = { 
                type: 'delete',
                axis: 'columns',
                indices: blankColumns
            };
            const cleanedTable = applyOperation(current, cleanupDelete);
            if (tablesEqual(cleanedTable, outputTable)) {
                operations.push(cleanupDelete);
                current = cleanedTable;
            }
        }
    }
    if (!tablesEqual(current, outputTable)) { return null; }
    return {
        table: current,
        operations: operations,
        score: 1
    };
}

function rowMatchesOutputWithBlankTail(candidateRow, outputRow) {
    const candidate = Array.isArray(candidateRow) ? candidateRow : [];
    const expected = Array.isArray(outputRow) ? outputRow : [];
    if (candidate.length < expected.length) { return false; }
    for (let i = 0; i < expected.length; i++) {
        if (String(candidate[i] || '') !== String(expected[i] || '')) { return false; }
    }
    for (let i = expected.length; i < candidate.length; i++) {
        if (!isBlank(candidate[i])) { return false; }
    }
    return true;
}

function synthesizeIndependentColumnsProgram(inputTable, outputTable) {
    const rows = inputTable.length;
    const columns = inputTable[0] ? inputTable[0].length : 0;
    if (!rows || rows !== outputTable.length) { return null; }
    if (!columns || columns !== (outputTable[0] ? outputTable[0].length : 0)) { return null; }

    let current = inputTable;
    const operations = [];
    for (let i = columns - 1; i >= 0; i--) {
        const sourceColumn = current.map((row) => [String(row[i] || '')]);
        const targetColumn = outputTable.map((row) => [String(row[i] || '')]);
        if (tablesEqual(sourceColumn, targetColumn)) { continue; }
        
        const columnState = synthesizeSingleColumn(sourceColumn, targetColumn);
        if (!columnState) { return null; }
        
        const shiftedOps = columnState.operations.map((op) => shiftOperationColumns(op, i));
        current = applyProgramOperations(current, shiftedOps);
        operations.push.apply(operations, shiftedOps);
    }
    if (!tablesEqual(current, outputTable)) { return null; }
    return { table: current, operations: operations, score: 1};
}

function synthesizeSingleColumn(inputColumnTable, outputColumnTable) {
    const input = normalizeTable(inputColumnTable);
    const output = normalizeTable(outputColumnTable);
    if (tablesEqual(input, output)) {
        return { table: input, operations: [], score: 1 };
    }

    let frontier = [{
        table: input,
        operations: [],
        score: progressScore(input, output)
    }];
    const visited = Object.create(null);
    visited[tableKey(input)] = { depth: 0, score: frontier[0].score };

    let matchStates = [];
    for (let depth = 1; depth < MAX_SEARCH_DEPTH; depth++) {
        const nextStates = [];
        frontier.forEach((state) =>  {
            const operationChoices = proposeColumnOperations(state.table, output);
            operationChoices.forEach((choice) => {
                const operations = state.operations.concat([choice.operation]);
                const score = progressScore(choice.nextTable, output);
                const key = tableKey(choice.nextTable);
                const seen = visited[key];
                if (seen && seen.depth <= depth && seen.score >= score) {
                    return;
                }

                visited[key] = { depth: depth, score: score};
                nextStates.push({ table: choice.nextTable, operations: operations, score: score });
            });
        });
        if (!nextStates.length) { break; }
        const uniqueStates = dedupeStatesByProgram(nextStates)
            .sort(compareStates)
            .slice(0, BEAM_WIDTH * 2);
        uniqueStates.forEach((state) => {
            if (tablesEqual(state.table, output)) {
                matchStates.push(state);
            }
        });
        if (matchStates.length) { break; }
        frontier = uniqueStates.slice(0, BEAM_WIDTH);
    }
    matchStates = dedupeStatesByProgram(matchStates).sort(compareStates);
    return matchStates.length ? matchStates[0] : null;
}

// Operation Proposal and Ranking

function createOperationChoiceContext(table, output) {
    const input = normalizeTable(table);
    const choices = [];
    const seenOps = Object.create(null);
    const consider = (operation) => {
        const key = opKey(operation);
        if (seenOps[key]) { return; }
        seenOps[key] = true;
        const nextTable = applyOperation(input, operation);
        if (tablesEqual(nextTable, input) || cellCount(nextTable) > MAX_SELECTED_CELLS) { return; }
        choices.push({
            operation: operation,
            nextTable: nextTable,
            score: progressScore(nextTable, output)
        });
    };
    return { input: input, target: normalizeTable(output), choices: choices, consider: consider };
}

function proposeSharedColumnOperations(input, target, consider, options) {
    const columns = input[0] ? input[0].length : 0;
    const outputColumns = target[0] ? target[0].length : 0;
    if (!columns) {
        return;
    }

    const maxPairMergeColumns = options && Number.isInteger(options.maxPairMergeColumns) ? options.maxPairMergeColumns : 6;
    const allowDiffDeleteCombos = Boolean(options && options.allowDiffDeleteCombos);
    const allowColumnMoves = Boolean(options && options.allowColumnMoves);
    const maxColumnMoveColumns = options && Number.isInteger(options.maxColumnMoveColumns) ? options.maxColumnMoveColumns : 7;
    const splitDelimiters = collectSplitDelimiters(target, input);
    const affixValues = collectAffixValues(input, target);
    
    for (let i = 0; i < columns; i++) {
        if (input.some((row) => String(row[i] || '').length > 1)) {
            consider({
                type: 'slice',
                column: i,
                start: 0,
                end: 1
            });
        }
        affixValues.forEach((value) => {
            consider({
                type: 'affix',
                mode: 'prefix',
                column: i,
                value: value
            });
            consider({
                type: 'affix',
                mode: 'suffix',
                column: i,
                value: value
            });
        });
        findColumnReplacementsFromOutput(input, target, i, 3).forEach((replacement) => {
            consider({
                type: 'replace',
                column: i,
                from: replacement.from,
                to: replacement.to
            });
        });
    }

    for (let i = 0; i < columns; i++) {
        splitDelimiters.forEach((delimiter) => {
            if (!delimiter || !input.some((row) => String(row[i] || '').indexOf(delimiter) !== -1)) { return; }
            consider({
                type: 'split',
                column: i,
                delimiter: delimiter
            });

            splitTakePatternsForDelimiter(delimiter).forEach((takePattern) => {
                if (!splitTakePatternIsViable(input, i, takePattern)) { return; }
                consider({
                    type: 'split',
                    column: i,
                    delimiter: delimiter,
                    take: takePattern
                });
            });
        });
    }
    if (columns >= 2) {
        for (let i = 0; i < columns - 1; i++) {
            findColumnMergeDelimitersFromOutput(input, target, i, i + 1, 6).forEach((delimiter) => {
                consider({
                    type: 'merge',
                    axis: 'columns',
                    indices: [i, i + 1],
                    delimiter: delimiter
                });
            });
        }
        if (columns <= maxPairMergeColumns) {
            for (let left = 0; left < columns; left++) {
                for (let right = left + 1; right < columns; right++) {
                    findColumnMergeDelimitersFromOutput(input, target, left, right, 4).forEach((delimiter) => {
                        consider({
                            type: 'merge',
                            axis: 'columns',
                            indices: [left, right],
                            delimiter: delimiter
                        });
                    });
                }
            }
        }
    }
    if (columns > 1) {
        for (let i = 0; i < columns; i++) {
            consider({
                type: 'delete',
                axis: 'columns',
                indices: [i]
            });
        }
        if (allowDiffDeleteCombos) {
            const diffColumns = columns - outputColumns;
            if (diffColumns > 1 && diffColumns <= 3 && columns <= 8) {
                const columnIndices = Array.from({ length: columns }, (_, i) => i);
                combinations(columnIndices, diffColumns, 20).forEach((indices) => {
                    consider({
                        type: 'delete',
                        axis: 'columns',
                        indices: indices
                    });
                });
            }
        }
    }
    for (let i = 0; i < columns; i++) {
        if (!input.some((row) => String(row[i] === undefined || row[i] === null ? '' : row[i]).trim() === '')) { continue; }
        consider({
            type: 'fill',
            mode: 'above',
            columns: [i]
        });
        consider({
            type: 'fill',
            mode: 'below',
            columns: [i]
        });
        findConstantFills(input, target, i).forEach((value) => {
            consider({
                type: 'fill',
                mode: 'constant',
                columns: [i],
                value: value
            });
        });
    }
    if (allowColumnMoves && columns > 1 && columns <= maxColumnMoveColumns) {
        for (let from = 0; from < columns; from++) {
            for (let to = 0; to < columns; to++) {
                if (from !== to) {
                    consider({
                        type: 'move',
                        axis: 'columns',
                        from: from,
                        to: to
                    });
                }
            }
        }
    }
}

function proposeColumnOperations(table, output) {
    const context = createOperationChoiceContext(table, output);
    const columns = context.input[0] ? context.input[0].length : 0;
    proposeSharedColumnOperations(context.input, context.target, context.consider, {
        maxPairMergeColumns: 7,
        allowColumnMoves: columns > 1 && columns <= 7
    });
    return context.choices
        .sort((a, b) => b.score - a.score)
        .slice(0, OPERATION_BRANCH_LIMIT);
}

function buildCandidate(input, output, state, index) {
    const isMatch = tablesEqual(state.table, output);
    const operationSummary = state.operations.length
        ? state.operations.map(opToLabel)
        : ['Input already matches output'];
    return {
        id: 'candidate-' + index,
        score: isMatch ? 1 : 0,
        isMatch: isMatch,
        operations: state.operations,
        operationSummary: operationSummary,
        resultPreview: buildPreview(state.table, PREVIEW_ROWS, PREVIEW_COLUMNS),
        outputShape: {
            rows: state.table.length,
            columns: state.table[0] ? state.table[0].length : 0
        }
    };
}

// Proposing Operations

function shiftOperationColumns(operation, offset) {
    const op = prepareOperation(operation);
    const delta = Number(offset || 0);
    if (!op || !Number.isInteger(delta)) { return op; }

    if (op.type === 'split') {
        const shifted = {
            type: 'split',
            column: op.column + delta,
            delimiter: op.delimiter
        };
        if (Array.isArray(op.take) && op.take.length) { shifted.take = op.take.slice(); }
        if (op.limit) { shifted.limit = op.limit; }
        if (hasRowGroup(op)) {
            shifted.rowGroup = {
                start: op.rowGroup.start,
                end: op.rowGroup.end
            };
        }
        return shifted;
    }

    if (op.type === 'slice') {
        const shifted = {
            type: 'slice',
            column: op.column + delta,
            start: op.start,
            end: op.end
        };
        if (hasRowGroup(op)) {
            shifted.rowGroup = {
                start: op.rowGroup.start,
                end: op.rowGroup.end
            };
        }
        return shifted;
    }

    if (op.type === 'affix') {
        const shifted = {
            type: 'affix',
            mode: op.mode,
            column: op.column + delta,
            value: op.value
        };
        if (hasRowGroup(op)) {
            shifted.rowGroup = {
                start: op.rowGroup.start,
                end: op.rowGroup.end
            };
        }
        return shifted;
    }

    if (op.type === 'replace') {
        const shifted = {
            type: 'replace',
            column: op.column + delta,
            from: op.from,
            to: op.to
        };
        if (hasRowGroup(op)) {
            shifted.rowGroup = {
                start: op.rowGroup.start,
                end: op.rowGroup.end
            };
        }
        return shifted;
    }

    if (op.type === 'merge' && op.axis === 'columns') {
        const shifted = {
            type: 'merge',
            axis: 'columns',
            indices: op.indices.map((index) => index + delta),
            delimiter: op.delimiter
        };
        if (hasRowGroup(op)) {
            shifted.rowGroup = {
                start: op.rowGroup.start,
                end: op.rowGroup.end
            };
        }
        return shifted;
    }

    if (op.type === 'delete' && op.axis === 'columns') {
        const shifted = {
            type: 'delete',
            axis: 'columns',
            indices: op.indices.map((index) => index + delta)
        };
        if (hasRowGroup(op)) {
            shifted.rowGroup = {
                start: op.rowGroup.start,
                end: op.rowGroup.end
            };
        }
        return shifted;
    }

    if (op.type === 'fill') {
        const shiftedFill = {
            type: 'fill',
            mode: op.mode,
            columns: op.columns.map((index) => index + delta)
        };
        if (op.mode === 'constant') { shiftedFill.value = String(op.value || ''); }
        if (hasRowGroup(op)) {
            shiftedFill.rowGroup = {
                start: op.rowGroup.start,
                end: op.rowGroup.end
            };
        }
        return shiftedFill;
    }

    if (op.type === 'move' && op.axis === 'columns') {
        const shifted = { type: 'move', axis: 'columns' };
        shifted.from = op.from + delta;
        shifted.to = op.to + delta;
        if (hasRowGroup(op)) {
            shifted.rowGroup = {
                start: op.rowGroup.start,
                end: op.rowGroup.end
            };
        }
        return shifted;
    }

    return op;
}

function proposeOperations(table, output) {
    const context = createOperationChoiceContext(table, output);
    const input = context.input;
    const target = context.target;
    const rows = input.length;
    const columns = input[0] ? input[0].length : 0;
    const outputRows = target.length;
    const outputColumns = target[0] ? target[0].length : 0;
    const allowRowStructuralOps = outputRows !== rows || rows <= 3;
    const allowRowMoves = rows > 1 && rows <= 7 && outputRows === rows;
    const allowColumnMoves = columns > 1 && columns <= 8 && outputColumns === columns;
    
    proposeSharedColumnOperations(input, target, context.consider, {
        maxPairMergeColumns: 6,
        allowDiffDeleteCombos: true,
        allowColumnMoves: allowColumnMoves,
        maxColumnMoveColumns: 8
    });

    if (rows >= 2 && allowRowStructuralOps) {
        for (let i = 0; i < rows - 1; i++) {
            const foundDelimiters = findAdjacentRowMergeDelimitersFromOutput(input, target, i, 4);
            foundDelimiters.forEach((delimiter) => {
                context.consider({
                    type: 'merge',
                    axis: 'rows',
                    indices: [i, i + 1],
                    delimiter: delimiter
                });
            });
        }
        if (rows <= 6 && outputRows === 1) {
            const allRows = [];
            for (let i = 0; i < rows; i++) {
                allRows.push(i);
            }
            const foundAllRowDelimiters = findAllRowMergeDelimitersFromOutput(input, target, allRows, 3);
            foundAllRowDelimiters.forEach((delimiter) => {
                context.consider({
                    type: 'merge',
                    axis: 'rows',
                    indices: allRows,
                    delimiter: delimiter
                });
            });
        }
    }

    if (rows > 1 && allowRowStructuralOps) {
        for (let i = 0; i < rows; i++) {
            context.consider({
                type: 'delete',
                axis: 'rows',
                indices: [i]
            });
        }
        const diffRows = rows - outputRows;
        if (diffRows > 1 && diffRows <= 3 && rows <= 8) {
            const rowIndices = Array.from({ length: rows }, (_, i) => i);
            combinations(rowIndices, diffRows, 20).forEach((indices) => {
                context.consider({
                    type: 'delete',
                    axis: 'rows',
                    indices: indices
                });
            });
        }
    }

    if (allowRowMoves) {
        for (let from = 0; from < rows; from++) {
            for (let to = 0; to < rows; to++) {
                if (from !== to) {
                    context.consider({
                        type: 'move',
                        axis: 'rows',
                        from: from,
                        to: to
                    });
                }
            }
        }
    }

    return context.choices
        .sort((a, b) => b.score - a.score)
        .slice(0, OPERATION_BRANCH_LIMIT);
}

// Operation Execution

function applyProgramOperations(table, operations) {
    let current = normalizeTable(table);
    operations.forEach((operation) => {
        current = applyOperation(current, operation);
    });
    return current;
}

function applyOperation(table, operation) {
    const op = prepareOperation(operation);
    if (!op) { return table; }
    if (hasRowGroup(op)) {
        const rowGroupResult = applyRowGroup(table, op.rowGroup, op);
        return rowGroupResult || table;
    }
    return applyOperationCore(table, op);
}

function applyOperationCore(table, op) {
    switch (op.type) {
        case 'slice':
            return applySlice(table, op);
        case 'affix':
            return applyAffix(table, op);
        case 'replace':
            return applyReplace(table, op);
        case 'split':
            return applySplit(table, op);
        case 'merge':
            return applyMerge(table, op);
        case 'delete':
            return applyDelete(table, op);
        case 'fill':
            return applyFill(table, op);
        case 'move':
            return applyMove(table, op);
        default:
            return table;
    }
}

function applyRowGroup(table, rowGroup, operation) {
    const selectedRows = selectRowGroupRows(table, rowGroup);
    if (!selectedRows || !canUseRowGroup(operation)) { return null; }

    let transformedRows = null;
    if (operation.type === 'split') {
        transformedRows = applyGroupSplit(selectedRows, operation);
    } else if (operation.type === 'fill') {
        transformedRows = applyGroupFill(selectedRows, operation);
    } else if (operation.type === 'delete' && operation.axis === 'columns') {
        transformedRows = applyGroupColumnDelete(selectedRows, operation);
    }

    if (!transformedRows || !sameHeight(selectedRows, transformedRows)) { return null; }

    const result = table.map((row) => row.slice());
    for (let i = 0; i < transformedRows.length; i++) {
        result[rowGroup.start + i] = transformedRows[i].slice();
    }
    return normalizeTable(result);
}

function applyGroupSplit(selectedRows, operation) {
    const splitOp = {
        type: 'split',
        column: operation.column,
        delimiter: operation.delimiter
    };

    if (Array.isArray(operation.take) && operation.take.length) {
        splitOp.take = operation.take.slice();
    }

    if (operation.limit) { splitOp.limit = operation.limit; }

    return applySplit(selectedRows, splitOp);
}

function applyGroupFill(selectedRows, operation) {
    const fillOp = {
        type: 'fill',
        mode: operation.mode,
        columns: Array.isArray(operation.columns) ? operation.columns.slice() : []
    };
    if (operation.mode === 'constant') {
        fillOp.value = String(operation.value || '');
    }
    return applyFill(selectedRows, fillOp);
}

function applyGroupColumnDelete(selectedRows, operation) {
    return applyDelete(selectedRows, {
        type: 'delete',
        axis: 'columns',
        indices: Array.isArray(operation.indices) ? operation.indices.slice() : []
    });
}

// Core DSL Ops

function sameHeight(leftTable, rightTable) {
    return normalizeTable(leftTable).length === normalizeTable(rightTable).length;
}

function applySlice(table, operation) {
    const columnCount = table[0] ? table[0].length : 0;
    const column = Number(operation.column);
    if (!Number.isInteger(column) || column < 0 || column >= columnCount) { return table; }

    const start = Number(operation.start);
    const end = Number(operation.end);
    if (!Number.isInteger(start) || !Number.isInteger(end) || start < 0 || end <= start) { return table; }

    return normalizeTable(table.map((row) => {
        const next = row.slice();
        const value = String(next[column] || '');
        next[column] = value.slice(start, end);
        return next;
    }));
}

function applyAffix(table, operation) {
    const columnCount = table[0] ? table[0].length : 0;
    const column = Number(operation.column);
    if (!Number.isInteger(column) || column < 0 || column >= columnCount) { return table; }

    const mode = String(operation.mode || '');
    const value = String(operation.value || '');
    if ((mode !== 'prefix' && mode !== 'suffix') || !value) { return table; }

    return normalizeTable(table.map((row) => {
        const next = row.slice();
        const cell = String(next[column] || '');
        next[column] = mode === 'prefix' ? value + cell : cell + value;
        return next;
    }));
}

function applyReplace(table, operation) {
    const columnCount = table[0] ? table[0].length : 0;
    const column = Number(operation.column);
    const from = String(operation.from || '');
    const to = String(operation.to || '');
    if (!Number.isInteger(column) || column < 0 || column >= columnCount || !from) { return table; }

    return normalizeTable(table.map((row) => {
        const next = row.slice();
        const value = String(next[column] || '');
        next[column] = value.split(from).join(to);
        return next;
    }));
}

function applySplit(table, operation) {
    const columnCount = table[0] ? table[0].length : 0;
    if (operation.column < 0 || operation.column >= columnCount) { return table; }

    const partsByRow = [];
    let maxParts = 1;
    const take = parseSplitTakeIndices(operation.take);
    const limit = Number(operation.limit);
    const hasLimit = Number.isInteger(limit) && limit > 0;
    const delimiter = String(
        Object.prototype.hasOwnProperty.call(operation, 'delimiter') ? operation.delimiter : ''
    );
    table.forEach((row) => {
        let parts = delimiter === '' ? String(row[operation.column] || '').split('') : String(row[operation.column] || '').split(delimiter);
        if (hasLimit && take.length === 0 && parts.length > limit) {
            const head = parts.slice(0, limit - 1);
            head.push(parts.slice(limit - 1).join(delimiter));
            parts = head;
        }

        if (take.length) {
            parts = take.map((index) => {
                const resolvedIndex = index >= 0 ? index : parts.length + index;
                return parts[resolvedIndex] !== undefined ? parts[resolvedIndex] : '';
            });
        }

        partsByRow.push(parts);
        if (parts.length > maxParts) {
            maxParts = parts.length;
        }
    });

    const output = table.map((row, rowIndex) => {
        const nextRow = row.slice(0, operation.column);
        const parts = partsByRow[rowIndex];
        for (let i = 0; i < maxParts; i++) {
            nextRow.push(parts[i] !== undefined ? parts[i] : '');
        }
        return nextRow.concat(row.slice(operation.column + 1));
    });
    return normalizeTable(output);
}

function applyMerge(table, operation) {
    if (operation.axis === 'rows') {
        return mergeRows(table, operation);
    }
    return mergeColumns(table, operation);
}

function mergeColumns(table, operation) {
    const columnCount = table[0] ? table[0].length : 0;
    const indices = operation.indices.filter((index) => index >= 0 && index < columnCount).sort((a, b) => a - b);
    if (indices.length < 2) { return table; }

    const indexSet = Object.create(null);
    indices.forEach((index) => { indexSet[index] = true; });

    const pivot = indices[0];
    const output = table.map((row) => {
        const mergedValue = indices.map((index) => String(row[index] || '')).join(operation.delimiter || '');
        const next = [];
        for (let i = 0; i < row.length; i++) {
            if (i === pivot) {
                next.push(mergedValue);
            } else if (!indexSet[i]) {
                next.push(row[i]);
            }
        }
        return next;
    });
    return normalizeTable(output);
}

function mergeRows(table, operation) {
    const rowCount = table.length;
    const columnCount = table[0] ? table[0].length : 0;
    const indices = operation.indices.filter((index) => index >= 0 && index < rowCount).sort((a, b) => a - b);
    if (indices.length < 2) { return table; }

    const indexSet = Object.create(null);
    indices.forEach((index) => { indexSet[index] = true; });

    const mergedRow = [];
    for (let i = 0; i < columnCount; i++) {
        const value = indices.map((rowIndex) => String(table[rowIndex][i] || '')).join(operation.delimiter || '');
        mergedRow.push(value);
    }

    const firstIndex = indices[0];
    const keptRows = [];
    let insertAt = 0;
    for (let i = 0; i < rowCount; i++) {
        if (i < firstIndex && !indexSet[i]) {
            insertAt++;
        }
        if (!indexSet[i]) {
            keptRows.push(table[i].slice());
        }
    }
    keptRows.splice(insertAt, 0, mergedRow);
    return normalizeTable(keptRows);
}

function applyDelete(table, operation) {
    if (operation.axis === 'rows') {
        return deleteRows(table, operation.indices);
    }
    return deleteColumns(table, operation.indices);
}

function deleteRows(table, indices) {
    const rowCount = table.length;
    const toDelete = Object.create(null);
    indices.forEach((index) => {
        if (index >= 0 && index < rowCount) { toDelete[index] = true; }
    });

    const output = table.filter((_, rowIndex) => !toDelete[rowIndex]).map((row) => row.slice());
    return normalizeTable(output.length ? output : [['']]);
}

function deleteColumns(table, indices) {
    const columnCount = table[0] ? table[0].length : 0;
    const toDelete = Object.create(null);
    indices.forEach((index) => {
        if (index >= 0 && index < columnCount) { toDelete[index] = true; }
    });

    const output = table.map((row) => {
        const next = [];
        for (let i = 0; i < row.length; i++) {
            if (!toDelete[i]) {
                next.push(row[i]);
            }
        }
        return next.length ? next : [''];
    });
    return normalizeTable(output);
}

function applyFill(table, operation) {
    const output = normalizeTable(table).map((row) => row.slice());
    const rowCount = output.length;
    const columnCount = output[0] ? output[0].length : 0;
    const columns = operation.columns.filter((index) => index >= 0 && index < columnCount);
    if (!columns.length) { return output; }

    columns.forEach((columnIndex) => {
        if (operation.mode === 'above') {
            let lastSeen = '';
            for (let i = 0; i < rowCount; i++) {
                const value = String(output[i][columnIndex] || '');
                if (isBlank(value)) {
                    if (!isBlank(lastSeen)) {
                        output[i][columnIndex] = lastSeen;
                    }
                } else {
                    lastSeen = value;
                }
            }
        } else if (operation.mode === 'below') {
            let nextSeen = '';
            for (let i = rowCount - 1; i >= 0; i--) {
                const value = String(output[i][columnIndex] || '');
                if (isBlank(value)) {
                    if (!isBlank(nextSeen)) {
                        output[i][columnIndex] = nextSeen;
                    }
                } else {
                    nextSeen = value;
                }
            }
        } else if (operation.mode === 'constant') {
            const fillValue = String(operation.value || '');
            for (let i = 0; i < rowCount; i++) {
                if (isBlank(output[i][columnIndex])) {
                    output[i][columnIndex] = fillValue;
                }
            }
        }
    });
    return normalizeTable(output);
}

function applyMove(table, operation) {
    if (operation.axis === 'rows') {
        return moveRows(table, operation.from, operation.to);
    }
    return moveColumns(table, operation.from, operation.to);
}

function moveRows(table, from, to) {
    const rowCount = table.length;
    if (from < 0 || from >= rowCount || to < 0 || to >= rowCount || from === to) {
        return table;
    }

    const rows = table.map((row) => row.slice());
    const row = rows.splice(from, 1)[0];
    rows.splice(to, 0, row);
    return normalizeTable(rows);
}

function moveColumns(table, from, to) {
    const columnCount = table[0] ? table[0].length : 0;
    if (from < 0 || from >= columnCount || to < 0 || to >= columnCount || from === to) {
        return table;
    }

    const output = table.map((row) => {
        const copy = row.slice();
        const cell = copy.splice(from, 1)[0];
        copy.splice(to, 0, cell);
        return copy;
    });
    return normalizeTable(output);
}

// Utilities

function compareStates(a, b) {
    if (Number(b.score || 0) !== Number(a.score || 0)) {
        return Number(b.score || 0) - Number(a.score || 0);
    }
    if (a.operations.length !== b.operations.length) {
        return a.operations.length - b.operations.length;
    }
    const aSig = programSignature(a.operations);
    const bSig = programSignature(b.operations);
    return aSig < bSig ? -1 : aSig > bSig ? 1 : 0;
}

function dedupeStatesByProgram(states) {
    const bySignature = Object.create(null);
    states.forEach((state) => {
        const signature = programSignature(state.operations);
        if (!bySignature[signature] || compareStates(state, bySignature[signature]) < 0) {
            bySignature[signature] = state;
        }
    });
    return Object.keys(bySignature).map((key) => bySignature[key]);
}

function hasRowGroup(operation) {
    const rowGroup = operation && operation.rowGroup;
    return (
        rowGroup && 
        Number.isInteger(rowGroup.start) && Number.isInteger(rowGroup.end) &&
        rowGroup.start >= 0 && rowGroup.end >= rowGroup.start
    );
}

function canUseRowGroup(operation) {
    if (!operation) { return false; }
    if (operation.type === 'split') { return true; }
    if (operation.type === 'fill') { return true; }
    return operation.type === 'delete' && operation.axis === 'columns';
}

function progressScore(leftTable, rightTable) {
    const leftRows = leftTable.length;
    const rightRows = rightTable.length;
    const leftColumns = leftTable[0] ? leftTable[0].length : 0;
    const rightColumns = rightTable[0] ? rightTable[0].length : 0;
    const overlapRows = Math.min(leftRows, rightRows);
    const overlapColumns = Math.min(leftColumns, rightColumns);
    
    let matchCount = 0;
    for (let r = 0; r < overlapRows; r++) {
        for (let c = 0; c < overlapColumns; c++) {
            if (String(leftTable[r][c]) === String(rightTable[r][c])) {
                matchCount++;
            }
        }
    }
    const shapePenalty = Math.abs(leftRows - rightRows) + Math.abs(leftColumns - rightColumns);
    return matchCount - shapePenalty * 0.5;
}

function tablesEqual(leftTable, rightTable) {
    const left = normalizeTable(leftTable);
    const right = normalizeTable(rightTable);

    if (left.length !== right.length) { return false; }
    if ((left[0] ? left[0].length : 0) !== (right[0] ? right[0].length : 0)) { return false; }

    for (let row = 0; row < left.length; row++) {
        for (let col = 0; col < left[row].length; col++) {
            if (String(left[row][col]) !== String(right[row][col])) {
                return false;
            }
        }
    }
    return true;
}

// Convert all cells to string, handles null/undefined by converting to ['']
function normalizeTable(cells) {
    const input = Array.isArray(cells) ? cells : [[]];
    if (!input.length) { return [['']]; }

    let maxColumns = 0;
    input.forEach((row) => { // split can allow for non-rectangular tables, so have to search every row for maxColumns
        const columns = Array.isArray(row) ? row.length : 0;
        if (columns > maxColumns) {
            maxColumns = columns;
        }
    });
    if (maxColumns === 0) { maxColumns = 1; }
    
    const output = input.map((row) => {
        const rowCells = Array.isArray(row) ? row : [];
        const normalized = [];
        for (let i = 0; i < maxColumns; i++) {
            normalized.push(String(rowCells[i] !== undefined && rowCells[i] !== null ? rowCells[i] : ''));
        }
        return normalized;
    });
    if (!output.length) { return [['']]; }
    return output;
}

function buildPreview(table, maxRows, maxColumns) {
    const totalRows = table.length;
    const totalColumns = table[0] ? table[0].length : 0;
    const rows = Math.min(maxRows, totalRows);
    const columns = Math.min(maxColumns, totalColumns);
    const values = [];

    for (let r = 0; r < rows; r++) {
        const row = [];
        for (let c = 0; c < columns; c++) {
            row.push(table[r][c]);
        }
        values.push(row);
    }

    return {
        values: values,
        totalRows: totalRows,
        totalColumns: totalColumns,
        rowTruncated: totalRows > rows,
        columnTruncated: totalColumns > columns
    };
}

function cellCount(table) {
    return table.length * (table[0] ? table[0].length : 0);
}

function tableKey(table) {
    return JSON.stringify(normalizeTable(table));
}

function programSignature(operations) {
    const normalized = Array.isArray(operations)
        ? operations
            .map((operation) => prepareOperation(operation))
            .filter((operation) => Boolean(operation))
        : [];
    return JSON.stringify(normalized);
}

function opKey(operation) {
    return JSON.stringify(prepareOperation(operation));
}

function combinations(values, size, maxCount) {
    const output = [];
    if (!values.length || size <= 0 || size > values.length) { return output; }

    const recurse = (startIndex, combo) => {
        if (output.length >= maxCount) { return; }

        if (combo.length === size) {
            output.push(combo.slice());
            return;
        }

        for (let i = startIndex; i < values.length; i++) {
            combo.push(values[i]);
            recurse(i + 1, combo);
            combo.pop();
            if (output.length >= maxCount) { return; }
        }
    };
    recurse(0, []);
    return output;
}

function isBlank(value) {
    return String(value === undefined || value === null ? '' : value).trim() === '';
}


// Operation Parsing + Validation

function parseRowGroup(operation) {
    const hasRowGroup = Object.prototype.hasOwnProperty.call(operation, 'rowGroup');
    if (!hasRowGroup) { return { ok: true, enabled: false }; }

    const rowGroup = operation.rowGroup;
    if (!rowGroup) { return { ok: false }; }

    const start = Number(rowGroup.start);
    const end = Number(rowGroup.end);
    if (
        !Number.isInteger(start) || !Number.isInteger(end) ||
        start < 0 || end < start
    ) {
        return { ok: false };
    }

    return {
        ok: true,
        enabled: true,
        rowGroup: {
            start: start,
            end: end
        }
    };
}

function attachRowGroup(operation, rowGroupInfo) {
    if (rowGroupInfo && rowGroupInfo.enabled) {
        operation.rowGroup = {
            start: rowGroupInfo.rowGroup.start,
            end: rowGroupInfo.rowGroup.end
        };
    }
    return operation;
}

function parseSplitTakeIndices(values) {
    if (!Array.isArray(values)) { return []; }

    const seen = Object.create(null);
    const parsed = [];
    values.forEach((value) => {
        const number = Number(value);
        if (!Number.isInteger(number)) { return; }

        const key = String(number);
        if (seen[key]) { return; }

        seen[key] = true;
        parsed.push(number);
    });
    return parsed;
}

function validateOperation(operation) {
    if (!operation) { return null; }
    
    const type = String(operation.type || '').toLowerCase();
    if (!type) { return null; }

    const rowGroupInfo = parseRowGroup(operation);
    if (!rowGroupInfo.ok) { return null; }

    return {
        source: operation,
        type: type,
        rowGroupInfo: rowGroupInfo
    };
}

function normalizeOperation(validatedOperation) {
    if (!validatedOperation) { return null; }

    const operation = validatedOperation.source || {};
    const type = String(validatedOperation.type || '').toLowerCase();
    const rowGroupInfo = validatedOperation.rowGroupInfo;
    if (!type || !rowGroupInfo) { return null; }

    if (type === 'split') {
        const column = Number(operation.column);
        const hasDelimiter = Object.prototype.hasOwnProperty.call(operation, 'delimiter');
        if (!Number.isInteger(column) || column < 0 || !hasDelimiter) { return null; }

        const delimiter = String(operation.delimiter);
        const normalizedOp = attachRowGroup(
            { type: 'split', column: column, delimiter: delimiter },
            rowGroupInfo
        );

        const take = parseSplitTakeIndices(operation.take);
        if (take.length) { normalizedOp.take = take; }

        const limit = Number(operation.limit);
        if (Number.isInteger(limit) && limit > 0) { normalizedOp.limit = limit; }

        return normalizedOp;
    }

    if (type === 'slice') {
        const column = Number(operation.column);
        const start = Number(operation.start);
        const end = Number(operation.end);
        if (
            !Number.isInteger(column) || column < 0 ||
            !Number.isInteger(start) || start < 0 ||
            !Number.isInteger(end) || end <= start
        ) {
            return null;
        }
        return attachRowGroup(
            {
                type: 'slice',
                column: column,
                start: start,
                end: end
            },
            rowGroupInfo
        );
    }

    if (type === 'affix') {
        const mode = String(operation.mode || '');
        const column = Number(operation.column);
        const value = String(operation.value || '');
        if (!Number.isInteger(column) || column < 0 || !value) { return null; }
        
        if (mode !== 'prefix' && mode !== 'suffix') { return null; }
        return attachRowGroup(
            {
                type: 'affix',
                mode: mode,
                column: column,
                value: value
            },
            rowGroupInfo
        );
    }

    if (type === 'replace') {
        const column = Number(operation.column);
        const from = String(operation.from || '');
        const to = String(operation.to || '');
        if (!Number.isInteger(column) || column < 0 || !from) { return null; }

        return attachRowGroup(
            {
                type: 'replace',
                column: column,
                from: from,
                to: to
            },
            rowGroupInfo
        );
    }

    if (type === 'merge') {
        const axis = String(operation.axis || 'columns');
        const indices = uniqueSortedIntegers(operation.indices);
        const delimiter = String(operation.delimiter || '');
        if (!indices.length || indices.length < 2) { return null; }

        if (axis !== 'columns' && axis !== 'rows') { return null; }
        return attachRowGroup({
            type: 'merge',
            axis: axis,
            indices: indices,
            delimiter: delimiter
        }, rowGroupInfo);
    }

    if (type === 'delete') {
        const axis = String(operation.axis || 'columns');
        const indices = uniqueSortedIntegers(operation.indices);
        if (!indices.length) { return null; }

        if (axis !== 'columns' && axis !== 'rows') { return null; }
        return attachRowGroup({
            type: 'delete',
            axis: axis,
            indices: indices
        }, rowGroupInfo);
    }

    if (type === 'fill') {
        const mode = String(operation.mode || '');
        const columns = uniqueSortedIntegers(operation.columns);
        if (!columns.length) { return null; }

        if (mode !== 'above' && mode !== 'below' && mode !== 'constant') { return null; }
        const normalizedOp = attachRowGroup({
            type: 'fill',
            mode: mode,
            columns: columns
        }, rowGroupInfo);

        if (mode === 'constant') {
            normalizedOp.value = String(operation.value || '');
        }
        return normalizedOp;
    }

    if (type === 'move') {
        const axis = String(operation.axis || 'columns');
        if (axis !== 'columns' && axis !== 'rows') { return null; }

        const from = Number(operation.from);
        const to = Number(operation.to);
        if (!Number.isInteger(from) || from < 0 || !Number.isInteger(to) || to < 0) { return null; }

        return attachRowGroup(
            {
                type: 'move',
                axis: axis,
                from: from,
                to: to
            },
            rowGroupInfo
        );
    }
    return null;
}

function enforceRowGroupPolicy(operation) {
    if (!operation) { return null; }
    if (!hasRowGroup(operation)) { return operation; }
    return canUseRowGroup(operation) ? operation : null;
}

function prepareOperation(operation) {
    const validatedOperation = validateOperation(operation);
    if (!validatedOperation) { return null; }

    const normalizedOperation = normalizeOperation(validatedOperation);
    if (!normalizedOperation) { return null; }

    return enforceRowGroupPolicy(normalizedOperation);
}

function uniqueSortedIntegers(values) {
    if (!Array.isArray(values)) { return []; }

    const seen = Object.create(null);
    const integers = [];
    values.forEach((value) => {
        const number = Number(value);
        if (Number.isInteger(number) && number >= 0 && !seen[number]) {
            seen[number] = true;
            integers.push(number);
        }
    });
    return integers.sort((a, b) => a - b);
}

// Operation Labels

function opToLabel(operation) {
    const op = prepareOperation(operation);
    if (!op) { return 'Invalid operation'; }

    const rowGroupSuffix = hasRowGroup(op) ? ' (rows ' + (op.rowGroup.start + 1) + '-' + (op.rowGroup.end + 1) + ')' : '';
    if (op.type === 'split') {
        let label = 'Split ' + columnLabel(op.column) + ' by "' + (op.delimiter === '' ? '<char>' : op.delimiter) + '"';
        if (Array.isArray(op.take) && op.take.length) {
            label += ' keep [' + op.take.map((index) => (index >= 0 ? String(index + 1) : String(index))).join(', ') + ']';
        }
        if (op.limit) {
            label += ' limit ' + op.limit;
        }
        return label + rowGroupSuffix;
    }

    if (op.type === 'slice') {
        return 'Slice ' + columnLabel(op.column) + ' [' + op.start + ':' + op.end + ')' + rowGroupSuffix;
    }

    if (op.type === 'affix') {
        return (op.mode === 'prefix' ? 'Prefix ' : 'Suffix ') + columnLabel(op.column) + ' with "' + op.value + '"' + rowGroupSuffix;
    }

    if (op.type === 'replace') {
        return 'Replace "' + op.from + '" -> "' + op.to + '" in ' + columnLabel(op.column) + rowGroupSuffix;
    }

    if (op.type === 'merge') {
        if (op.axis === 'columns') {
            return 'Merge columns ' + op.indices.map(columnLabel).join(', ') + ' with "' + op.delimiter + '"' + rowGroupSuffix;
        }
        return 'Merge rows ' + op.indices.map((index) => String(index + 1)).join(', ') + ' with "' + op.delimiter + '"';
    }

    if (op.type === 'delete') {
        if (op.axis === 'columns') {
            return 'Delete columns ' + op.indices.map(columnLabel).join(', ') + rowGroupSuffix;
        }
        return 'Delete rows ' + op.indices.map((index) => String(index + 1)).join(', ');
    }

    if (op.type === 'fill') {
        if (op.mode === 'constant') {
            return 'Fill blanks in ' + op.columns.map(columnLabel).join(', ') + ' with "' + String(op.value || '') + '"' + rowGroupSuffix;
        }
        return 'Fill blanks in ' + op.columns.map(columnLabel).join(', ') + ' from ' + op.mode + rowGroupSuffix;
    }

    if (op.type === 'move') {
        if (op.axis === 'rows') {
            return 'Move row ' + (op.from + 1) + ' to row ' + (op.to + 1);
        }
        return 'Move column ' + columnLabel(op.from) + ' to ' + columnLabel(op.to) + rowGroupSuffix;
    }

    return 'Operation';
}

function columnLabel(index) {
    let label = '';
    let value = index + 1;
    while (value > 0) {
        const modulo = (value - 1) % 26;
        label = String.fromCharCode(65 + modulo) + label;
        value = Math.floor((value - modulo) / 26);
    }
    return label;
}

// Find Substrings from Outputs

function collectSplitDelimiters(outputTable, inputTable) {
    const discovered = Object.create(null);
    const scanTable = (table) => {
        normalizeTable(table).forEach((row) => {
            row.forEach((cell) => {
                const value = String(cell || '');
                for (let i = 0; i < value.length; i++) {
                    const ch = value.charAt(i);
                    if (/\s/.test(ch) || /[^A-Za-z0-9]/.test(ch)) {
                        discovered[ch] = true;
                    }
                }
            });
        });
    };

    scanTable(outputTable);
    scanTable(inputTable);

    return Object.keys(discovered);
}

function collectAffixValues(inputTable, outputTable) {
    const input = normalizeTable(inputTable);
    const output = normalizeTable(outputTable);
    const values = [];
    const seen = Object.create(null);
    const add = (value) => {
        const text = String(value || '');
        if (!text || text.length > 3 || /^\s+$/.test(text) || seen[text]) {
            return;
        }
        seen[text] = true;
        values.push(text);
    };

    output.forEach((row) => {
        row.forEach((cell) => {
            const text = String(cell || '');
            for (let i = 0; i < text.length; i++) {
                const ch = text.charAt(i);
                if (/[^A-Za-z0-9\s]/.test(ch)) {
                    add(ch);
                }
            }
        });
    });

    const rows = Math.min(input.length, output.length);
    const columns = Math.min(input[0] ? input[0].length : 0, output[0] ? output[0].length : 0);
    for (let r = 0; r < rows; r++) {
        for (let c = 0; c < columns; c++) {
            const source = String((input[r] && input[r][c]) || '');
            const target = String((output[r] && output[r][c]) || '');
            if (!source || target.length <= source.length) {
                continue;
            }

            const sourceIndex = target.indexOf(source);
            if (sourceIndex === -1) {
                continue;
            }

            // Collect both leading and trailing additions around the source text.
            // This captures suffixes (source at start) and prefixes (source at end),
            // including alphanumeric examples like 123 -> u123.
            add(target.slice(0, sourceIndex));
            add(target.slice(sourceIndex + source.length));
        }
    }

    return values.slice(0, 6);
}

function findColumnReplacementsFromOutput(table, output, column, maxCount) {
    const input = normalizeTable(table);
    const target = normalizeTable(output);
    const rows = Math.min(input.length, target.length);
    const targetColumns = target[0] ? target[0].length : 0;
    const col = Number(column);
    const limit = Math.max(1, Number(maxCount || 3));
    if (!Number.isInteger(col) || col < 0 || col >= targetColumns || !rows) { return []; }

    const counts = Object.create(null);
    const examples = Object.create(null);
    for (let r = 0; r < rows; r++) {
        const source = String((input[r] && input[r][col]) || '');
        const desired = String((target[r] && target[r][col]) || '');
        if (source === desired) { continue; }

        let prefix = 0;
        const maxPrefix = Math.min(source.length, desired.length);
        while (prefix < maxPrefix && source.charAt(prefix) === desired.charAt(prefix)) {
            prefix++;
        }

        let suffix = 0;
        while (
            suffix < source.length - prefix &&
            suffix < desired.length - prefix &&
            source.charAt(source.length - 1 - suffix) === desired.charAt(desired.length - 1 - suffix)
        ) {
            suffix++;
        }

        const from = source.slice(prefix, source.length - suffix);
        const to = desired.slice(prefix, desired.length - suffix);
        if (!from || from.length > 6 || to.length > 3) { continue; }
        if (source.split(from).join(to) !== desired) { continue; }

        const key = from + '\u0001' + to;
        counts[key] = (counts[key] || 0) + 1;
        examples[key] = { from: from, to: to };
    }

    const minSupport = rows <= 2 ? 1 : Math.max(2, Math.ceil(rows * 0.6));
    return Object.keys(counts)
        .filter((key) => counts[key] >= minSupport)
        .sort((a, b) => counts[b] - counts[a])
        .slice(0, limit)
        .map((key) => examples[key]);
}

function findConstantFills(table, output, column) {
    const values = [];
    const seen = Object.create(null);
    const rows = Math.min(table.length, output.length);
    for (let r = 0; r < rows; r++) {
        const inputValue = table[r][column];
        const outputValue = output[r] && output[r][column] !== undefined ? output[r][column] : '';
        if (isBlank(inputValue) && !isBlank(outputValue)) {
            const normalized = String(outputValue);
            if (!seen[normalized]) {
                seen[normalized] = true;
                values.push(normalized);
            }
        }
    }
    return values.slice(0, 3);
}

function findColumnMergeDelimitersFromOutput(table, output, leftCol, rightCol, maxCount) {
    const input = normalizeTable(table);
    const target = normalizeTable(output);
    const rows = Math.min(input.length, target.length);
    const outputColumns = target[0] ? target[0].length : 0;
    const limit = Math.max(1, Number(maxCount || 4));
    if (!rows || !outputColumns) { return []; }

    const scores = Object.create(null);
    for (let outCol = 0; outCol < outputColumns; outCol++) {
        const counts = Object.create(null);
        for (let r = 0; r < rows; r++) {
            const left = String((input[r] && input[r][leftCol]) || '');
            const right = String((input[r] && input[r][rightCol]) || '');
            
            const targetValue = String((target[r] && target[r][outCol]) || '');
            const delimiter = findTwoPartJoinDelimiter(left, right, targetValue);
            if (delimiter === null || delimiter.length > 24) {
                continue;
            }

            counts[delimiter] = (counts[delimiter] || 0) + 1;
        }
        Object.keys(counts).forEach((delimiter) => {
            const support = counts[delimiter];
            const enoughSupport = rows <= 2 ? support >= 1 : support >= Math.max(2, Math.ceil(rows * 0.5));
            if (!enoughSupport) { return; }

            const proximityBonus = outCol === leftCol ? 0.2 : 0;
            const score = support + support / rows + proximityBonus;
            const previous = scores[delimiter] || 0;
            if (score > previous) {
                scores[delimiter] = score;
            }
        });
    }
    return Object.keys(scores)
        .sort((a, b) => scores[b] - scores[a])
        .slice(0, limit);
}

function findTwoPartJoinDelimiter(leftPart, rightPart, targetValue) {
    const left = String(leftPart || '');
    const right = String(rightPart || '');
    const target = String(targetValue || '');
    if (!left && !right) { return null; }

    const candidates = [];
    if (left.length) {
        let leftSearchStart = 0;
        while (leftSearchStart <= target.length - left.length) {
            const leftStart = target.indexOf(left, leftSearchStart);
            if (leftStart === -1) { break; }

            const delimiterStart = leftStart + left.length;
            if (right.length) {
                let rightSearchStart = delimiterStart;
                while (rightSearchStart <= target.length - right.length) {
                    const rightStart = target.indexOf(right, rightSearchStart);
                    if (rightStart === -1) { break; }

                    candidates.push(target.slice(delimiterStart, rightStart));
                    rightSearchStart = rightStart + 1;
                }
            } else {
                candidates.push(target.slice(delimiterStart));
            }
            leftSearchStart = leftStart + 1;
        }
    } else {
        let rightSearchStart = 0;
        while (rightSearchStart <= target.length - right.length) {
            const rightStart = target.indexOf(right, rightSearchStart);
            if (rightStart === -1) { break; }

            candidates.push(target.slice(0, rightStart));
            rightSearchStart = rightStart + 1;
        }
    }

    if (!candidates.length) { return null; }
    candidates.sort((a, b) => {
        if (a.length !== b.length) { return a.length - b.length; }
        return a.localeCompare(b);
    });
    return candidates[0];
}

function findAdjacentRowMergeDelimitersFromOutput(table, output, topRowIndex, maxCount) {
    const input = normalizeTable(table);
    const target = normalizeTable(output);
    const rows = input.length;
    const columns = Math.min(input[0] ? input[0].length : 0, target[0] ? target[0].length : 0);
    const limit = Math.max(1, Number(maxCount || 4));
    if (topRowIndex < 0 || topRowIndex + 1 >= rows || !columns || !target.length) { return []; }

    const scores = Object.create(null);
    for (let outputRow = 0; outputRow < target.length; outputRow++) {
        const counts = Object.create(null);
        for (let c = 0; c < columns; c++) {
            const top = String((input[topRowIndex] && input[topRowIndex][c]) || '');
            const bottom = String((input[topRowIndex + 1] && input[topRowIndex + 1][c]) || '');
            const targetValue = String((target[outputRow] && target[outputRow][c]) || '');
            const delimiter = findTwoPartJoinDelimiter(top, bottom, targetValue);
            if (delimiter === null || delimiter.length > 24) { continue; }

            counts[delimiter] = (counts[delimiter] || 0) + 1;
        }

        Object.keys(counts).forEach((delimiter) => {
            const support = counts[delimiter];
            const enoughSupport =
                columns <= 2
                    ? support >= 1
                    : support >= Math.max(2, Math.ceil(columns * 0.5));
            if (!enoughSupport) { return; }

            const proximityBonus = outputRow === topRowIndex ? 0.2 : 0;
            const score = support + support / Math.max(1, columns) + proximityBonus;
            const previous = scores[delimiter] || 0;
            if (score > previous) {
                scores[delimiter] = score;
            }
        });
    }
    return Object.keys(scores)
        .sort((a, b) => scores[b] - scores[a])
        .slice(0, limit);
}

function findAllRowMergeDelimitersFromOutput(table, output, rowIndices, maxCount) {
    const input = normalizeTable(table);
    const target = normalizeTable(output);
    const rows = Array.isArray(rowIndices) ? rowIndices.slice() : [];
    const limit = Math.max(1, Number(maxCount || 3));
    if (!rows.length || rows.length < 2 || !target.length) { return []; }

    const columns = Math.min(input[0] ? input[0].length : 0, target[0] ? target[0].length : 0);
    if (!columns) { return []; }

    const counts = Object.create(null);
    for (let c = 0; c < columns; c++) {
        const parts = rows.map((rowIndex) => String((input[rowIndex] && input[rowIndex][c]) || ''));
        const targetValue = String((target[0] && target[0][c]) || '');
        const delimiter = findRepeatedJoinDelimiter(parts, targetValue);
        if (delimiter === null || delimiter.length > 24) { continue; }

        counts[delimiter] = (counts[delimiter] || 0) + 1;
    }
    const minSupport =
        columns <= 2
            ? 1
            : Math.max(2, Math.ceil(columns * 0.5));
    return Object.keys(counts)
        .filter((delimiter) => counts[delimiter] >= minSupport)
        .sort((a, b) => counts[b] - counts[a])
        .slice(0, limit);
}

function findRepeatedJoinDelimiter(parts, targetValue) {
    if (!Array.isArray(parts) || parts.length < 2) { return null; }

    const normalizedParts = parts.map((value) => String(value || ''));
    const target = String(targetValue || '');
    const first = normalizedParts[0];
    const second = normalizedParts[1];
    if (target.slice(0, first.length) !== first) { return null; }

    let candidate = '';
    if (second.length) {
        const secondIndex = target.indexOf(second, first.length);
        if (secondIndex === -1) { return null; }

        candidate = target.slice(first.length, secondIndex);
    }
    return normalizedParts.join(candidate) === target ? candidate : null;
}

function splitTakePatternsForDelimiter(delimiter) {
    const patterns = [];
    if (delimiter === ' ') {
        patterns.push([0], [-1], [0, -1], [0, 1], [0, 999]);
    } else {
        patterns.push([0], [-1], [0, -1], [0, 999]);
    }
    return patterns;
}

function splitTakePatternIsViable(table, column, pattern) {
    if (!Array.isArray(pattern) || !pattern.length) { return false; }

    const nonNegative = pattern
        .map((value) => Number(value))
        .filter((value) => Number.isInteger(value) && value >= 0);
    if (!nonNegative.length) { return true; }

    const normalIndices = nonNegative.filter((value) => value < 900);
    if (!normalIndices.length) { return false; }

    let maxValue = -1;
    normalIndices.forEach((value) => {
        const number = Number(value);
        if (!Number.isInteger(number) || number < 0 || number <= maxValue) { return; }
        maxValue = number;
    });
    const threshold = Math.max(0, maxValue - 1);
    return table.some((row) => String(row[column] || '').length > threshold);
}
