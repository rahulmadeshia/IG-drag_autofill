/**
 * IG-drag_autofill.js  –  Excel-style Drag-to-Fill for Oracle APEX Interactive Grid
 * Version : 1.0.0
 * ─────────────────────────────────────────────────────────────────────────────
 * INSTALLATION  (3 steps)
 *
 *  1. Upload:  Shared Components ▶ Static Application Files ▶ Upload
 *
 *  2. Reference on your page:
 *       Page ▶ JavaScript ▶ File URLs
 *         #APP_FILES#ig_drag_fill.js
 *
 *  3. Set a Static ID on your Interactive Grid region (e.g. "EMP_GRID")
 *     then add to  Page ▶ Execute when Page Loads:
 *
 *       igDragFill.init({ regionStaticId: 'EMP_GRID' });
 *
 * ALL OPTIONS
 *   igDragFill.init({
 *       regionStaticId : 'EMP_GRID',               // REQUIRED
 *       handleColor    : '#0563C1',                 // square colour
 *       handleSize     : 8,                         // square px size
 *       highlightColor : 'rgba(5,99,193,0.18)',     // drag overlay
 *       autoSave       : false                      // save after fill?
 *   });
 */
var igDragFill = (function () {
    'use strict';

   
    function jq() {
        return (typeof apex !== 'undefined' && apex.jQuery)
            ? apex.jQuery
            : (window.jQuery || window.$);
    }

    
    var DEF = {
        handleColor    : '#0563C1',
        handleSize     : 8,
        highlightColor : 'rgba(5,99,193,0.18)',
        autoSave       : false
    };

    
    var _handle   = null;
    var _overlay  = null;
    var _domBuilt = false;

    
    var _dragging  = false;
    var _srcTd     = null;    
    var _srcValue  = '';
    var _srcColIdx = -1;    
    var _endTd     = null;
    var _regionId  = null;
    var _cfgMap    = {};

   
    function _buildDOM(cfg) {
        if (_domBuilt) return;
        _domBuilt = true;

        _handle = document.createElement('div');
        _handle.id = 'igdf-handle';
        _handle.title = 'Drag to fill';
        _handle.style.cssText =
            'position:fixed !important;' +
            'width:'   + cfg.handleSize + 'px;' +
            'height:'  + cfg.handleSize + 'px;' +
            'background:' + cfg.handleColor + ';' +
            'border:2px solid #fff;' +
            'box-shadow:0 0 0 1px ' + cfg.handleColor + ';' +
            'border-radius:1px;' +
            'cursor:crosshair;' +
            'z-index:2147483647;' +
            'display:none;' +
            'pointer-events:auto;' +
            'user-select:none;' +
            '-webkit-user-select:none;' +
            'box-sizing:border-box;';

        _handle.setAttribute('style',
            'position:fixed;' +
            'width:'   + cfg.handleSize + 'px;' +
            'height:'  + cfg.handleSize + 'px;' +
            'background:' + cfg.handleColor + ';' +
            'border:2px solid #fff;' +
            'box-shadow:0 0 0 1px ' + cfg.handleColor + ';' +
            'border-radius:1px;' +
            'cursor:crosshair;' +
            'z-index:2147483647;' +
            'display:none;' +
            'pointer-events:auto;' +
            'user-select:none;' +
            '-webkit-user-select:none;' +
            'box-sizing:border-box;'
        );
        document.body.appendChild(_handle);

        
        _overlay = document.createElement('div');
        _overlay.id = 'igdf-overlay';
        _overlay.setAttribute('style',
            'position:fixed;' +
            'background:' + cfg.highlightColor + ';' +
            'border:2px dashed ' + cfg.handleColor + ';' +
            'box-sizing:border-box;' +
            'pointer-events:none;' +   
            'z-index:2147483645;' +
            'display:none;'
        );
        document.body.appendChild(_overlay);

        
        _handle.addEventListener('mousedown', _onHandleMouseDown, false);
    }

  
    function _placeHandle(tdEl) {
        if (!_handle || !tdEl) return;
        var r  = tdEl.getBoundingClientRect();
        var sz = _cfg().handleSize;
        _handle.style.left    = (r.right  - sz / 2) + 'px';
        _handle.style.top     = (r.bottom - sz / 2) + 'px';
        _handle.style.display = 'block';
    }

    function _hideHandle() {
        if (_handle) _handle.style.display = 'none';
    }

    function _placeOverlay(tdFrom, tdTo) {
        if (!_overlay || !tdFrom || !tdTo) return;
        var ra = tdFrom.getBoundingClientRect();
        var rb = tdTo.getBoundingClientRect();
        var t = Math.min(ra.top,    rb.top);
        var l = Math.min(ra.left,   rb.left);
        var b = Math.max(ra.bottom, rb.bottom);
        var r = Math.max(ra.right,  rb.right);
        _overlay.style.top     = t + 'px';
        _overlay.style.left    = l + 'px';
        _overlay.style.width   = (r - l) + 'px';
        _overlay.style.height  = (b - t) + 'px';
        _overlay.style.display = 'block';
    }

    function _hideOverlay() {
        if (_overlay) _overlay.style.display = 'none';
    }

    function _cfg() {
        return (_regionId && _cfgMap[_regionId]) ? _cfgMap[_regionId] : DEF;
    }

    
    function _tdColIndex(tdEl) {
        
        return tdEl.cellIndex !== undefined ? tdEl.cellIndex : -1;
    }

    
    function _dataRows(regionId) {
        var tbody = _tbody(regionId);
        if (!tbody) return [];
        
        var rows = tbody.querySelectorAll('tr.a-GV-row');
        if (!rows.length) rows = tbody.querySelectorAll('tr');
        return Array.prototype.slice.call(rows);
    }

    function _tbody(regionId) {
        
        try {
            var view = apex.region(regionId).widget()
                           .interactiveGrid('getViews', 'grid');
            if (view && view.view$) {
                var tb = view.view$[0].querySelector('tbody');
                if (tb) return tb;
            }
        } catch (e) { /* fall through */ }
        
        var rgn = document.getElementById(regionId);
        if (!rgn) return null;
        return rgn.querySelector('tbody') || null;
    }

   
    function _readValue(tdEl) {
        
        var inp = tdEl.querySelector('input:not([type=hidden]),textarea,select');
        if (inp) return inp.value;
        
        var span = tdEl.querySelector('.a-GV-cellValue,.apex-item-display-only');
        if (span) return span.textContent.trim();
        return tdEl.textContent.trim();
    }

    function _writeValue(tdEl, value, regionId) {
        
        try {
            var ig    = apex.region(regionId).widget();
            var model = ig.interactiveGrid('getDataModel');
            var tr    = tdEl.parentElement;
            var recId = tr ? tr.getAttribute('data-id') : null;

            
            var col = tdEl.getAttribute('data-column-id') ||
                      tdEl.getAttribute('data-col-id')    ||
                      tdEl.getAttribute('data-field')     || '';

            if (!col) {
                
                try {
                    var view    = ig.interactiveGrid('getViews', 'grid');
                    var columns = view.model && view.model.getColumns
                                    ? view.model.getColumns()
                                    : (view.columns || []);
                    
                    var dataCols = columns.filter(function (c) {
                        return c.columnType !== 'ROW_SELECTOR' &&
                               c.columnType !== 'ROW_ACTION'  &&
                               c.property;
                    });
                    var ci = _tdColIndex(tdEl);
                    
                    var utilCount = columns.length - dataCols.length;
                    var dataIdx   = ci - utilCount;
                    if (dataIdx >= 0 && dataIdx < dataCols.length) {
                        col = dataCols[dataIdx].property || dataCols[dataIdx].name || '';
                    }
                } catch (ex) {  }
            }

            if (model && recId && col) {
                var rec = model.getRecord(recId);
                if (rec) {
                    model.setValue(rec, col, value);
                    return; 
                }
            }
        } catch (e) { /* fall through to DOM approach */ }

        
        var inp = tdEl.querySelector('input:not([type=hidden]),textarea,select');
        if (inp) {
            inp.value = value;
            
            ['input', 'change'].forEach(function (evName) {
                var ev;
                try   { ev = new Event(evName, { bubbles: true, cancelable: true }); }
                catch (ex) { ev = document.createEvent('Event'); ev.initEvent(evName, true, true); }
                inp.dispatchEvent(ev);
            });
            return;
        }

      
        return new Promise(function (resolve) {
            var $ = jq();
            var $td = $(tdEl);
            $td.trigger('click');   

            var waited = 0;
            var poll = setInterval(function () {
                waited += 30;
                var $inp = $td.find('input:not([type=hidden]),textarea,select').first();
                if ($inp.length) {
                    clearInterval(poll);
                    $inp.val(value).trigger('input').trigger('change');
                    resolve();
                } else if (waited >= 600) {
                    clearInterval(poll);
                    resolve(); 
                }
            }, 30);
        });
    }

    function _flash(tdEls) {
        tdEls.forEach(function (td) {
            td.style.transition      = 'none';
            td.style.backgroundColor = 'rgba(21,200,90,0.4)';
            setTimeout(function () {
                td.style.transition      = 'background-color 0.7s ease';
                td.style.backgroundColor = '';
                setTimeout(function () { td.style.transition = ''; }, 800);
            }, 180);
        });
    }

   
    function _onHandleMouseDown(e) {
        if (e.button !== 0) return;
        e.preventDefault();
        e.stopPropagation();

        
        if (_srcTd) _srcValue = _readValue(_srcTd);

        if (!_srcTd) return;

        _dragging  = true;
        _endTd     = null;

        
        _hideHandle();

        document.addEventListener('mousemove', _onMouseMove, true);
        document.addEventListener('mouseup',   _onMouseUp,   true);
    }

    function _onMouseMove(e) {
        if (!_dragging || !_srcTd) return;

       
        var el = document.elementFromPoint(e.clientX, e.clientY);
        if (!el) return;

        
        var td = el;
        while (td && td.tagName !== 'TD') {
            td = td.parentElement;
        }
        if (!td) return;

        
        if (_tdColIndex(td) !== _srcColIdx) return;

       
        if (!td.closest('tbody')) return;

        _endTd = td;

        
        var rows   = _dataRows(_regionId);
        var srcRow = _srcTd.parentElement;
        var endRow = td.parentElement;
        var srcRI  = rows.indexOf(srcRow);
        var endRI  = rows.indexOf(endRow);
        if (srcRI < 0 || endRI < 0) return;

        var lo = Math.min(srcRI, endRI);
        var hi = Math.max(srcRI, endRI);

        
        var ci     = _srcColIdx;
        var tdFrom = rows[lo].cells[ci];
        var tdTo   = rows[hi].cells[ci];
        if (tdFrom && tdTo) _placeOverlay(tdFrom, tdTo);
    }

    function _onMouseUp(e) {
        if (!_dragging) return;
        _dragging = false;
        document.removeEventListener('mousemove', _onMouseMove, true);
        document.removeEventListener('mouseup',   _onMouseUp,   true);

        _hideOverlay();

        
        if (_srcTd) _placeHandle(_srcTd);

        if (!_endTd || _endTd === _srcTd) return;

        var rows   = _dataRows(_regionId);
        var srcRI  = rows.indexOf(_srcTd.parentElement);
        var endRI  = rows.indexOf(_endTd.parentElement);
        if (srcRI < 0 || endRI < 0 || srcRI === endRI) return;

        var lo     = Math.min(srcRI, endRI);
        var hi     = Math.max(srcRI, endRI);
        var ci     = _srcColIdx;

        
        var targetRowIndices = [];
        for (var i = lo; i <= hi; i++) {
            if (i === srcRI) continue;
            targetRowIndices.push(i);
        }

        if (!targetRowIndices.length) return;

        var regionId = _regionId; 
        var srcValue = _srcValue;

        
        var chain = Promise.resolve();
        targetRowIndices.forEach(function (rowIdx) {
            chain = chain.then(function () {
                var freshRows = _dataRows(regionId);
                var freshTd   = freshRows[rowIdx] && freshRows[rowIdx].cells[ci];
                if (!freshTd) return Promise.resolve();
                return _writeValue(freshTd, srcValue, regionId) || Promise.resolve();
            });
        });
        chain.then(function () {
            
            var freshRows  = _dataRows(regionId);
            var flashedTds = [];
            targetRowIndices.forEach(function (rowIdx) {
                var td = freshRows[rowIdx] && freshRows[rowIdx].cells[ci];
                if (td) flashedTds.push(td);
            });
            _flash(flashedTds);

            
            if (_cfgMap[regionId] && _cfgMap[regionId].autoSave) {
                try {
                    apex.region(regionId).widget().interactiveGrid('saveChanges');
                } catch (e) { /* ignore */ }
            }
        });
    }

    
    function _wire(regionId) {
        var rgnEl = document.getElementById(regionId);
        if (!rgnEl) {
            console.warn('[igDragFill] No element with id="' + regionId +
                         '". Set the Static ID on the IG region.');
            return;
        }

        var $ = jq();

        
        rgnEl.addEventListener('click', function (e) {
            var td = _nearestBodyTd(e.target, rgnEl);
            if (td) _activateCell(td, regionId);
        }, false);

        
        rgnEl.addEventListener('focusin', function (e) {
            var td = _nearestBodyTd(e.target, rgnEl);
            if (td) _activateCell(td, regionId);
        }, false);

       
        $(rgnEl).on(
            'interactivegridviewchange gridcellselectchange ' +
            'interactivegridcellchange selectionchange',
            function () { _syncSelection(regionId); }
        );

        
        var scrollEls = rgnEl.querySelectorAll(
            '.a-GV-w-scrollX,.a-GV-scrollBody,.js-stickyTableBody'
        );
        Array.prototype.forEach.call(scrollEls, function (el) {
            el.addEventListener('scroll', function () {
                if (_regionId === regionId && _srcTd && !_dragging) {
                    _placeHandle(_srcTd);
                }
            }, false);
        });

        
        document.addEventListener('mousedown', function (e) {
            if (_dragging) return;
            if (e.target === _handle) return;
            if (rgnEl.contains(e.target)) return;
            _hideHandle();
            _srcTd = null;
        }, false);

        console.log('[igDragFill] v3.0 ready on region "' + regionId + '"');
    }

    function _nearestBodyTd(el, rootEl) {
        
        var td = el;
        while (td && td.tagName !== 'TD') td = td.parentElement;
        if (!td) return null;
        if (!td.closest('tbody')) return null;   
        if (!rootEl.contains(td)) return null;
        return td;
    }

    function _activateCell(tdEl, regionId) {
        _regionId  = regionId;
        _srcTd     = tdEl;
        _srcValue  = _readValue(tdEl);
        _srcColIdx = _tdColIndex(tdEl);
        _placeHandle(tdEl);
    }

    function _syncSelection(regionId) {
        try {
            var grid = apex.region(regionId).widget()
                           .interactiveGrid('getViews', 'grid');
            var $sel = grid.getSelectedCells && grid.getSelectedCells();
            if ($sel && $sel.length) {
                _activateCell($sel[$sel.length - 1], regionId);
                return;
            }
            var fc = grid.getFocusedCell && grid.getFocusedCell();
            if (fc && fc.length) _activateCell(fc[0], regionId);
        } catch (e) { /* API varies by APEX version */ }
    }

    
    function init(options) {
        if (!options || !options.regionStaticId) {
            console.error('[igDragFill] init() requires options.regionStaticId');
            return;
        }

        var $ = jq();
        var c = $.extend({}, DEF, options);
        _cfgMap[c.regionStaticId] = c;

        _buildDOM(c);

        
        var attempts = 0;
        var timer = setInterval(function () {
            attempts++;
            var ready = false;
            try { ready = !!(apex.region(c.regionStaticId).widget()); } catch (e) {}
            if (ready) {
                clearInterval(timer);
                _wire(c.regionStaticId);
            } else if (attempts >= 80) {
                clearInterval(timer);
                console.warn('[igDragFill] Timed out on region "' + c.regionStaticId +
                             '". Check the Static ID.');
            }
        }, 250);
    }

    return { init: init };

}());
