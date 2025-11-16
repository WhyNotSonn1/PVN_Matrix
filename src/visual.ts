"use strict";

import "core-js/stable";
import "./../style/visual.less";
import powerbi from "powerbi-visuals-api";

import IVisual = powerbi.extensibility.visual.IVisual;
import VisualConstructorOptions = powerbi.extensibility.visual.VisualConstructorOptions;
import VisualUpdateOptions = powerbi.extensibility.visual.VisualUpdateOptions;
import ISelectionManager = powerbi.extensibility.ISelectionManager;
import ISelectionId = powerbi.extensibility.ISelectionId;
import IVisualHost = powerbi.extensibility.visual.IVisualHost;
import VisualObjectInstanceEnumeration = powerbi.VisualObjectInstanceEnumeration;
import VisualObjectInstance = powerbi.VisualObjectInstance;
import EnumerateVisualObjectInstancesOptions = powerbi.EnumerateVisualObjectInstancesOptions;

import DataView = powerbi.DataView;
import DataViewMatrix = powerbi.DataViewMatrix;
import DataViewMatrixNode = powerbi.DataViewMatrixNode;
import DataViewMatrixNodeValue = powerbi.DataViewMatrixNodeValue;
import DataViewObjects = powerbi.DataViewObjects;

interface RowData {
  stepId: string;
  taskName: string;
  fullStepId?: string;
  rowPath?: string[];
  hierarchyLevel: number;
  parentStepId?: string;
}

interface SelectionData {
  selectionId: ISelectionId;
  stepId?: string;
  fullStepId?: string;
  taskName?: string;
  roleId?: string;
  values?: any;
  rowPath?: string[];
  hierarchyLevel?: number;
  parentStepId?: string;
  isEmpty?: boolean;
}

interface HierarchyNode {
  stepId: string;
  taskName: string;
  level: number;
  parentId?: string;
  children: Set<string>;
  matrixNode?: DataViewMatrixNode;
  rowData?: RowData;
}

interface VisualSettings {
  header: {
    backgroundColor: string;
    fontColor: string;
    fontFamily: string;
    fontSize: number;
    fontWeight: string;
    borderColor: string;
  };
  rows: {
    backgroundColor: string;
    alternateBackgroundColor: string;
    fontColor: string;
    fontFamily: string;
    fontSize: number;
    hoverColor: string;
  };
  selection: {
    backgroundColor: string;
    borderColor: string;
    fontWeight: string;
  };
  general: {
    borderRadius: number;
    shadowColor: string;
    shadowIntensity: number;
  };
  approval: {
    backgroundColor: string;
    fontColor: string;
    borderColor: string;
    fontWeight: string;
  };
  valueCell: {
    backgroundColor: string;
    fontColor: string;
    fontFamily: string;
    fontSize: number;
    fontWeight: string;
  };
  taskCell: {
    backgroundColor: string;
    fontColor: string;
    fontFamily: string;
    fontSize: number;
    fontWeight: string;
  };
}

export class Visual implements IVisual {
  private target: HTMLElement;
  private host: IVisualHost;
  private selectionManager: ISelectionManager;
  private selectionIds: Map<string, SelectionData> = new Map();
  private hierarchyMap: Map<string, HierarchyNode> = new Map();
  private currentMatrix: DataViewMatrix | undefined;
  private allRowNodes: DataViewMatrixNode[] = [];
  private visualSettings: VisualSettings;
  private taskNameCache: Map<string, string> = new Map();
  private fullRowCount: number = 0;
  private fullColCount: number = 0;

  constructor(options: VisualConstructorOptions) {
    this.target = options.element;
    this.host = options.host;
    this.selectionManager = options.host.createSelectionManager();

    // Initialize default settings
    this.visualSettings = this.getDefaultSettings();

    this.selectionManager.registerOnSelectCallback(() => {
      this.updateSelectionState();
    });
  }

  private getDefaultSettings(): VisualSettings {
    return {
      header: {
        backgroundColor: "#667eea",
        fontColor: "#ffffff",
        fontFamily: "Segoe UI, Tahoma, Geneva, Verdana, sans-serif",
        fontSize: 12,
        fontWeight: "600",
        borderColor: "rgba(255,255,255,0.2)"
      },
      rows: {
        backgroundColor: "#ffffff",
        alternateBackgroundColor: "#fafbff",
        fontColor: "#333333",
        fontFamily: "Segoe UI, Tahoma, Geneva, Verdana, sans-serif",
        fontSize: 12,
        hoverColor: "#f8f9ff"
      },
      selection: {
        backgroundColor: "rgba(102, 126, 234, 0.3)",
        borderColor: "#667eea",
        fontWeight: "bold"
      },
      general: {
        borderRadius: 6,
        shadowColor: "rgba(0,0,0,0.1)",
        shadowIntensity: 0.1
      },
      approval: {
        backgroundColor: "#d4edda",
        fontColor: "#155724",
        borderColor: "#28a745",
        fontWeight: "bold"
      },
      valueCell: {
        backgroundColor: "#e8f4f8",
        fontColor: "#2980b9",
        fontFamily: "Segoe UI, Tahoma, Geneva, Verdana, sans-serif",
        fontSize: 11,
        fontWeight: "600"
      },
      taskCell: {
        backgroundColor: "#ffffff",
        fontColor: "#333333",
        fontFamily: "Segoe UI, Tahoma, Geneva, Verdana, sans-serif",
        fontSize: 13,
        fontWeight: "normal"
      }
    };
  }

  public enumerateObjectInstances(options: EnumerateVisualObjectInstancesOptions): VisualObjectInstanceEnumeration {
    const settings: VisualObjectInstance[] = [];

    switch (options.objectName) {
      case "header":
        settings.push({
          objectName: "header",
          displayName: "Header",
          properties: {
            backgroundColor: {
              solid: { color: this.visualSettings.header.backgroundColor }
            },
            fontColor: {
              solid: { color: this.visualSettings.header.fontColor }
            },
            fontFamily: this.visualSettings.header.fontFamily,
            fontSize: this.visualSettings.header.fontSize,
            fontWeight: this.visualSettings.header.fontWeight,
            borderColor: {
              solid: { color: this.visualSettings.header.borderColor }
            }
          },
          selector: null
        });
        break;

      case "rows":
        settings.push({
          objectName: "rows",
          displayName: "Rows",
          properties: {
            backgroundColor: {
              solid: { color: this.visualSettings.rows.backgroundColor }
            },
            alternateBackgroundColor: {
              solid: { color: this.visualSettings.rows.alternateBackgroundColor }
            },
            fontColor: {
              solid: { color: this.visualSettings.rows.fontColor }
            },
            fontFamily: this.visualSettings.rows.fontFamily,
            fontSize: this.visualSettings.rows.fontSize,
            hoverColor: {
              solid: { color: this.visualSettings.rows.hoverColor }
            }
          },
          selector: null
        });
        break;

      case "selection":
        settings.push({
          objectName: "selection",
          displayName: "Selection",
          properties: {
            backgroundColor: {
              solid: { color: this.visualSettings.selection.backgroundColor }
            },
            borderColor: {
              solid: { color: this.visualSettings.selection.borderColor }
            },
            fontWeight: this.visualSettings.selection.fontWeight
          },
          selector: null
        });
        break;

      case "general":
        settings.push({
          objectName: "general",
          displayName: "General",
          properties: {
            borderRadius: this.visualSettings.general.borderRadius,
            shadowColor: {
              solid: { color: this.visualSettings.general.shadowColor }
            },
            shadowIntensity: this.visualSettings.general.shadowIntensity
          },
          selector: null
        });
        break;

      case "approval":
        settings.push({
          objectName: "approval",
          displayName: "Approval Highlighting",
          properties: {
            backgroundColor: {
              solid: { color: this.visualSettings.approval.backgroundColor }
            },
            fontColor: {
              solid: { color: this.visualSettings.approval.fontColor }
            },
            borderColor: {
              solid: { color: this.visualSettings.approval.borderColor }
            },
            fontWeight: this.visualSettings.approval.fontWeight
          },
          selector: null
        });
        break;

      case "valueCell":
        settings.push({
          objectName: "valueCell",
          displayName: "Value Cells",
          properties: {
            backgroundColor: {
              solid: { color: this.visualSettings.valueCell.backgroundColor }
            },
            fontColor: {
              solid: { color: this.visualSettings.valueCell.fontColor }
            },
            fontFamily: this.visualSettings.valueCell.fontFamily,
            fontSize: this.visualSettings.valueCell.fontSize,
            fontWeight: this.visualSettings.valueCell.fontWeight
          },
          selector: null
        });
        break;

      case "taskCell":
        settings.push({
          objectName: "taskCell",
          displayName: "Task Cells",
          properties: {
            backgroundColor: {
              solid: { color: this.visualSettings.taskCell.backgroundColor }
            },
            fontColor: {
              solid: { color: this.visualSettings.taskCell.fontColor }
            },
            fontFamily: this.visualSettings.taskCell.fontFamily,
            fontSize: this.visualSettings.taskCell.fontSize,
            fontWeight: this.visualSettings.taskCell.fontWeight
          },
          selector: null
        });
        break;
    }

    return settings;
  }

  private parseSettings(dataView: DataView): void {
    const objects: DataViewObjects = dataView.metadata?.objects || {};

    // Parse header settings
    if (objects.header) {
      this.visualSettings.header.backgroundColor = this.getColorValue(objects.header, "backgroundColor", this.visualSettings.header.backgroundColor);
      this.visualSettings.header.fontColor = this.getColorValue(objects.header, "fontColor", this.visualSettings.header.fontColor);
      this.visualSettings.header.fontFamily = this.getStringValue(objects.header, "fontFamily", this.visualSettings.header.fontFamily);
      this.visualSettings.header.fontSize = this.getNumberValue(objects.header, "fontSize", this.visualSettings.header.fontSize);
      this.visualSettings.header.fontWeight = this.getStringValue(objects.header, "fontWeight", this.visualSettings.header.fontWeight);
      this.visualSettings.header.borderColor = this.getColorValue(objects.header, "borderColor", this.visualSettings.header.borderColor);
    }

    // Parse row settings
    if (objects.rows) {
      this.visualSettings.rows.backgroundColor = this.getColorValue(objects.rows, "backgroundColor", this.visualSettings.rows.backgroundColor);
      this.visualSettings.rows.alternateBackgroundColor = this.getColorValue(objects.rows, "alternateBackgroundColor", this.visualSettings.rows.alternateBackgroundColor);
      this.visualSettings.rows.fontColor = this.getColorValue(objects.rows, "fontColor", this.visualSettings.rows.fontColor);
      this.visualSettings.rows.fontFamily = this.getStringValue(objects.rows, "fontFamily", this.visualSettings.rows.fontFamily);
      this.visualSettings.rows.fontSize = this.getNumberValue(objects.rows, "fontSize", this.visualSettings.rows.fontSize);
      this.visualSettings.rows.hoverColor = this.getColorValue(objects.rows, "hoverColor", this.visualSettings.rows.hoverColor);
    }

    // Parse selection settings
    if (objects.selection) {
      this.visualSettings.selection.backgroundColor = this.getColorValue(objects.selection, "backgroundColor", this.visualSettings.selection.backgroundColor);
      this.visualSettings.selection.borderColor = this.getColorValue(objects.selection, "borderColor", this.visualSettings.selection.borderColor);
      this.visualSettings.selection.fontWeight = this.getStringValue(objects.selection, "fontWeight", this.visualSettings.selection.fontWeight);
    }

    // Parse general settings
    if (objects.general) {
      this.visualSettings.general.borderRadius = this.getNumberValue(objects.general, "borderRadius", this.visualSettings.general.borderRadius);
      this.visualSettings.general.shadowColor = this.getColorValue(objects.general, "shadowColor", this.visualSettings.general.shadowColor);
      this.visualSettings.general.shadowIntensity = this.getNumberValue(objects.general, "shadowIntensity", this.visualSettings.general.shadowIntensity);
    }

    // Parse approval settings
    if (objects.approval) {
      this.visualSettings.approval.backgroundColor = this.getColorValue(objects.approval, "backgroundColor", this.visualSettings.approval.backgroundColor);
      this.visualSettings.approval.fontColor = this.getColorValue(objects.approval, "fontColor", this.visualSettings.approval.fontColor);
      this.visualSettings.approval.borderColor = this.getColorValue(objects.approval, "borderColor", this.visualSettings.approval.borderColor);
      this.visualSettings.approval.fontWeight = this.getStringValue(objects.approval, "fontWeight", this.visualSettings.approval.fontWeight);
    }

    // Parse value cell settings
    if (objects.valueCell) {
      this.visualSettings.valueCell.backgroundColor = this.getColorValue(objects.valueCell, "backgroundColor", this.visualSettings.valueCell.backgroundColor);
      this.visualSettings.valueCell.fontColor = this.getColorValue(objects.valueCell, "fontColor", this.visualSettings.valueCell.fontColor);
      this.visualSettings.valueCell.fontFamily = this.getStringValue(objects.valueCell, "fontFamily", this.visualSettings.valueCell.fontFamily);
      this.visualSettings.valueCell.fontSize = this.getNumberValue(objects.valueCell, "fontSize", this.visualSettings.valueCell.fontSize);
      this.visualSettings.valueCell.fontWeight = this.getStringValue(objects.valueCell, "fontWeight", this.visualSettings.valueCell.fontWeight);
    }

    // Parse task cell settings
    if (objects.taskCell) {
      this.visualSettings.taskCell.backgroundColor = this.getColorValue(objects.taskCell, "backgroundColor", this.visualSettings.taskCell.backgroundColor);
      this.visualSettings.taskCell.fontColor = this.getColorValue(objects.taskCell, "fontColor", this.visualSettings.taskCell.fontColor);
      this.visualSettings.taskCell.fontFamily = this.getStringValue(objects.taskCell, "fontFamily", this.visualSettings.taskCell.fontFamily);
      this.visualSettings.taskCell.fontSize = this.getNumberValue(objects.taskCell, "fontSize", this.visualSettings.taskCell.fontSize);
      this.visualSettings.taskCell.fontWeight = this.getStringValue(objects.taskCell, "fontWeight", this.visualSettings.taskCell.fontWeight);
    }
  }

  private getColorValue(object: any, propertyName: string, defaultValue: string): string {
    if (object && object[propertyName] && object[propertyName].solid) {
      return object[propertyName].solid.color;
    }
    return defaultValue;
  }

  private getStringValue(object: any, propertyName: string, defaultValue: string): string {
    if (object && object[propertyName] !== undefined) {
      return object[propertyName];
    }
    return defaultValue;
  }

  private getNumberValue(object: any, propertyName: string, defaultValue: number): number {
    if (object && object[propertyName] !== undefined) {
      return object[propertyName];
    }
    return defaultValue;
  }

  // Hàm kiểm tra giá trị có phải là approval value không
  private isApprovalValue(value: string): boolean {
    if (!value) return false;
    const trimmedValue = value.trim();
    return trimmedValue === "Phê duyệt" || trimmedValue === "P.duyệt";
  }

  public update(options: VisualUpdateOptions): void {
    this.target.innerHTML = "";
    this.selectionIds.clear();
    this.hierarchyMap.clear();
    this.allRowNodes = [];

    const dv: DataView | undefined = options.dataViews && options.dataViews[0];
    if (!dv || !dv.matrix) {
      this.target.innerHTML = `<div class="html-matrix">No matrix data.</div>`;
      return;
    }

    // Parse settings from PowerBI
    this.parseSettings(dv);

    const matrix: DataViewMatrix = dv.matrix;
    this.currentMatrix = matrix;

    const allColLeaves = this.getColumnLeavesWithIndex(matrix.columns?.root);
    const displayCols = allColLeaves.filter((d) => !this.isNullishHeader(d.header));

    const rowLeaves = this.getRowLeaves(matrix.rows?.root);
    
    this.allRowNodes = this.getAllRowNodes(matrix.rows?.root);
    this.buildCompleteHierarchy(rowLeaves);
    
    const currentRowCount = rowLeaves.length;
    this.fullRowCount = Math.max(this.fullRowCount, currentRowCount);

    const currentColCount = displayCols.length;
    this.fullColCount = Math.max(this.fullColCount, currentColCount);

    const isFiltered = currentRowCount < this.fullRowCount || currentColCount < this.fullColCount;
    
    const rowByStep = new Map<string, DataViewMatrixNode>();
    const stepToTaskName = new Map<string, string>();
    const visibleNodes = new Set<string>();

    for (const rn of rowLeaves) {
      const rowData = this.extractRowDataWithPath(rn);
      if (!rowData.stepId) continue;

      const fullStepId = rowData.stepId;
      const uniqueRowKey = this.createUniqueRowKey(rowData);

      this.markNodeAndAncestorsVisible(fullStepId, visibleNodes);

      rowByStep.set(fullStepId, rn);
      stepToTaskName.set(fullStepId, rowData.taskName);

      if (this.hierarchyMap.has(fullStepId)) {
        const hierarchyNode = this.hierarchyMap.get(fullStepId)!;
        hierarchyNode.matrixNode = rn;
        hierarchyNode.rowData = rowData;
        hierarchyNode.taskName = rowData.taskName || hierarchyNode.taskName;
      }

      const selectionKey = `step_${uniqueRowKey}`;
      if (!this.selectionIds.has(selectionKey)) {
        let selectionBuilder = this.host.createSelectionIdBuilder();
        selectionBuilder = this.buildHierarchicalSelection(selectionBuilder, rn, matrix.rows?.levels);
        const stepSel = selectionBuilder.createSelectionId();

        this.selectionIds.set(selectionKey, {
          selectionId: stepSel,
          stepId: fullStepId,
          fullStepId: fullStepId,
          taskName: rowData.taskName,
          rowPath: rowData.rowPath,
          hierarchyLevel: rowData.hierarchyLevel,
          parentStepId: rowData.parentStepId,
        });
      }

      for (const col of displayCols) {
        if (!col.node) continue;
        const valueKey = `val_${uniqueRowKey}_${col.header}`;
        if (this.selectionIds.has(valueKey)) continue;

        const cellValue = this.getCellValue(rn, col.leafIndex);
        const isEmpty = this.isValueEmpty(cellValue);

        let valueSelectionBuilder = this.host.createSelectionIdBuilder();
        valueSelectionBuilder = this.buildHierarchicalSelection(valueSelectionBuilder, rn, matrix.rows?.levels);
        
        if (col.node.identity && matrix.columns?.levels) {
          valueSelectionBuilder = valueSelectionBuilder.withMatrixNode(col.node, matrix.columns.levels);
        }

        if (isEmpty) {
          valueSelectionBuilder = this.buildEmptyValueSelection(valueSelectionBuilder, rn, col.node, matrix);
        }

        const valSel = valueSelectionBuilder.createSelectionId();

        this.selectionIds.set(valueKey, {
          selectionId: valSel,
          stepId: fullStepId,
          fullStepId: fullStepId,
          roleId: col.header,
          taskName: rowData.taskName,
          rowPath: rowData.rowPath,
          hierarchyLevel: rowData.hierarchyLevel,
          parentStepId: rowData.parentStepId,
          isEmpty: isEmpty
        });
      }
    }

    // Add from allRowNodes
    for (const rn of this.allRowNodes) {
      const rowData = this.extractRowDataWithPath(rn);
      if (!rowData.stepId) continue;
      
      const value = this.toStr(rn.value);
      if (value.trim() !== "" && !this.isStepIdLike(value)) {
        stepToTaskName.set(rowData.stepId, value);
      }
    }

    // Update cache
    for (const [stepId, taskName] of stepToTaskName.entries()) {
      if (taskName.trim() !== "" && !this.isStepIdLike(taskName) && taskName !== stepId) {
        if (!this.taskNameCache.has(stepId)) {
          this.taskNameCache.set(stepId, taskName);
        }
      }
    }

    this.ensureParentTaskNames(visibleNodes, stepToTaskName);

    const allSteps = Array.from(visibleNodes);
    const stepTreeRoots = this.buildStepTreeWithHierarchy(allSteps, stepToTaskName, visibleNodes);

    const totalLeafCount = allColLeaves.length;
    const valuesMemo = new Map<string, string[]>();

    const getAggValues = (stepId: string): string[] => {
      if (valuesMemo.has(stepId)) return valuesMemo.get(stepId)!;

      let acc = this.emptyStringArray(totalLeafCount);
      const rowNode = rowByStep.get(stepId);
      if (rowNode) {
        const rowVals = this.extractStringValues(rowNode, totalLeafCount);
        acc = this.combineStringArrays(acc, rowVals);
      }

      valuesMemo.set(stepId, acc);
      return acc;
    };

    const root = document.createElement("div");
    root.className = "html-matrix";

    const scrollContainer = document.createElement("div");
    scrollContainer.className = "scroll-container";

    const table = document.createElement("table");
    table.className = "matrix-table";

    const thead = document.createElement("thead");
    thead.className = "matrix-header sticky-header";
    const hr = document.createElement("tr");

    const thStep = document.createElement("th");
    thStep.textContent = "Step";
    thStep.className = "header-step";
    hr.appendChild(thStep);

    const thTaskName = document.createElement("th");
    thTaskName.textContent = "Task Name";
    thTaskName.className = "header-task";
    hr.appendChild(thTaskName);

    for (const d of displayCols) {
      const th = document.createElement("th");
      th.textContent = d.header;
      th.className = "header-role";
      hr.appendChild(th);
    }

    thead.appendChild(hr);
    table.appendChild(thead);

    const tbody = document.createElement("tbody");
    tbody.className = "matrix-body";

    let autoId = 0;
    const renderNode = (node: StepNode, depth: number, parentId: string | null) => {
      const rowId = `r${autoId++}`;
      const values = getAggValues(node.id);
      const hasActualData = rowByStep.has(node.id);

      const tr = document.createElement("tr");
      tr.setAttribute("data-id", rowId);
      tr.setAttribute("data-step-id", node.id);
      tr.className = `matrix-row depth-${depth} ${hasActualData ? 'has-data' : 'hierarchy-only'}`;
      if (parentId) {
        tr.setAttribute("data-parent", parentId);
        tr.classList.add("child-row");
      } else {
        tr.classList.add("root-row");
      }

      const tdStep = document.createElement("td");
      tdStep.className = "step-cell";
      const wrap = document.createElement("div");
      wrap.className = "step-wrapper";
      wrap.style.paddingLeft = `${depth * 20}px`;

      if (node.children.length > 0) {
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = "expand-btn";
        btn.innerHTML = "▶";
        btn.setAttribute("aria-expanded", "false");
        btn.addEventListener("click", (e) => {
          e.stopPropagation();
          this.toggle(rowId, tbody, btn);
        });
        wrap.appendChild(btn);
      } else {
        const spacer = document.createElement("span");
        spacer.className = "expand-spacer";
        wrap.appendChild(spacer);
      }

      const label = document.createElement("span");
      label.className = "step-label";
      label.textContent = node.label;
      wrap.appendChild(label);

      tdStep.appendChild(wrap);
      tr.appendChild(tdStep);

      const tdTaskName = document.createElement("td");
      tdTaskName.className = `task-cell ${hasActualData ? 'selectable-task' : 'hierarchy-task'}`;
      tdTaskName.textContent = node.taskName || "";
      
      if (hasActualData) {
        tdTaskName.addEventListener("click", (e) => {
          e.stopPropagation();
          this.selectTask(node.id, node.taskName);
        });
      }
      tr.appendChild(tdTaskName);

      for (let i = 0; i < displayCols.length; i++) {
        const d = displayCols[i];
        const td = document.createElement("td");
        td.className = `value-cell ${hasActualData ? 'selectable-value' : 'hierarchy-value'}`;
        td.setAttribute("data-role-header", d.header);
        td.setAttribute("data-step-id", node.id);

        const v = values[d.leafIndex];
        const isEmpty = this.isValueEmpty(v);
        const isApproval = this.isApprovalValue(v);
        
        if (isEmpty) {
          td.textContent = "";
          td.classList.add("empty-value", "blank-cell");
          td.setAttribute("data-is-blank", "true");
        } else {
          td.textContent = this.formatString(v);
          td.classList.add("has-value");
          td.setAttribute("data-is-blank", "false");
          
          // Thêm class cho approval values
          if (isApproval) {
            td.classList.add("approval-value");
            td.setAttribute("data-is-approval", "true");
          } else {
            td.setAttribute("data-is-approval", "false");
          }
        }

        if (hasActualData) {
          td.addEventListener("click", (e) => {
            e.stopPropagation();
            if (isEmpty) {
              this.selectBlankValue(node.id, node.taskName, d.header);
            } else {
              this.selectValue(node.id, node.taskName, d.header, v);
            }
          });
        }

        tr.appendChild(td);
      }

      tbody.appendChild(tr);

      for (const ch of node.children) {
        renderNode(ch, depth + 1, rowId);
      }
    };

    for (const r of stepTreeRoots.sort(this.stepComparator)) {
      renderNode(r, 0, null);
    }

    table.appendChild(tbody);
    scrollContainer.appendChild(table);
    root.appendChild(scrollContainer);

    this.addStyles(root);
    this.target.appendChild(root);
    if (isFiltered) {
      this.expandAll(tbody);
    } else {
      this.collapseAll(tbody);
    }
    this.updateSelectionState();
  }

  private getAllRowNodes(root?: DataViewMatrixNode | null): DataViewMatrixNode[] {
    if (!root) return [];
    const out: DataViewMatrixNode[] = [];
    const walk = (n: DataViewMatrixNode, parent?: DataViewMatrixNode) => {
      (n as any).parent = parent;
      out.push(n);

      if (n.children && n.children.length) {
        for (const c of n.children) walk(c, n);
      }
    };
    if (root.children) for (const c of root.children) walk(c, root);
    return out;
  }

  private findTaskNameForStep(stepId: string): string {
    if (this.taskNameCache.has(stepId)) {
      return this.taskNameCache.get(stepId)!;
    }

    if (this.hierarchyMap.has(stepId)) {
      const node = this.hierarchyMap.get(stepId)!;
      if (node.taskName && node.taskName !== stepId) {
        return node.taskName;
      }
    }

    for (const rowNode of this.allRowNodes) {
      const rowData = this.extractRowDataWithPath(rowNode);
      if (rowData.stepId === stepId && rowData.taskName) {
        return rowData.taskName;
      }
    }

    const stepParts = stepId.split('.');
    if (stepParts.length > 1) {
      for (let i = stepParts.length - 1; i >= 0; i--) {
        const parentStepId = stepParts.slice(0, i + 1).join('.');
        for (const rowNode of this.allRowNodes) {
          const rowData = this.extractRowDataWithPath(rowNode);
          if (rowData.stepId === parentStepId && rowData.taskName) {
            return rowData.taskName + ` (${stepId})`;
          }
        }
      }
    }

    return stepId;
  }

  private getCellValue(rowNode: DataViewMatrixNode, leafIndex: number): any {
    if (!rowNode.values) return null;
    
    const values = rowNode.values as any;
    if (Array.isArray(values)) {
      return values[leafIndex]?.value;
    } else {
      const v: DataViewMatrixNodeValue | undefined = values[leafIndex];
      return v?.value;
    }
  }

  private isValueEmpty(value: any): boolean {
    return value === null || 
           value === undefined || 
           value === "" || 
           (typeof value === "string" && value.trim() === "");
  }

  private buildEmptyValueSelection(
    selectionBuilder: any, 
    rowNode: DataViewMatrixNode, 
    colNode: DataViewMatrixNode,
    matrix: DataViewMatrix
  ): any {
    selectionBuilder = this.buildHierarchicalSelection(selectionBuilder, rowNode, matrix.rows?.levels);
    return selectionBuilder;
  }

  private selectBlankValue(stepId: string, taskName: string, roleId: string): void {
    console.log(`Selecting blank value: ${stepId}, ${roleId}`);
    
    let targetSelection: SelectionData | undefined;
    
    for (const [key, selectionData] of this.selectionIds.entries()) {
      if (key.startsWith("val_") && 
          selectionData.stepId === stepId && 
          selectionData.taskName === taskName &&
          selectionData.roleId === roleId &&
          selectionData.isEmpty === true) {
        targetSelection = selectionData;
        break;
      }
    }

    if (targetSelection) {
      console.log(`Found blank value selection for step ${stepId}, role ${roleId}`, targetSelection);
      this.selectionManager.select(targetSelection.selectionId, false).then(() => {
        console.log("Blank value selection applied successfully");
        this.updateSelectionState();
      }).catch((error) => {
        console.error("Blank value selection failed:", error);
      });
    } else {
      console.warn(`No blank value selection found for step ${stepId}, role ${roleId}`);
      this.createRestrictiveBlankSelection(stepId, taskName, roleId);
    }
  }

  private createRestrictiveBlankSelection(stepId: string, taskName: string, roleId: string): void {
    try {
      let rowNode: DataViewMatrixNode | undefined;
      for (const [key, selectionData] of this.selectionIds.entries()) {
        if (key.startsWith("step_") && selectionData.stepId === stepId) {
          const hierarchyNode = this.hierarchyMap.get(stepId);
          if (hierarchyNode?.matrixNode) {
            rowNode = hierarchyNode.matrixNode;
            break;
          }
        }
      }

      if (rowNode && this.currentMatrix) {
        let selectionBuilder = this.host.createSelectionIdBuilder();
        selectionBuilder = this.buildHierarchicalSelection(selectionBuilder, rowNode, this.currentMatrix.rows?.levels);
        
        const blankSelection = selectionBuilder.createSelectionId();
        
        this.selectionManager.select(blankSelection, false).then(() => {
          console.log("Restrictive blank selection applied");
          this.updateSelectionState();
        });
      }
    } catch (error) {
      console.error("Failed to create restrictive blank selection:", error);
    }
  }

  private buildCompleteHierarchy(rowLeaves: DataViewMatrixNode[]): void {
    const stepToTaskNameMap = new Map<string, string>();
    
    for (const rn of rowLeaves) {
      const rowData = this.extractRowDataWithPath(rn);
      if (!rowData.stepId) continue;
      
      if (rowData.taskName && rowData.taskName.trim() !== "" && !this.isStepIdLike(rowData.taskName)) {
        stepToTaskNameMap.set(rowData.stepId, rowData.taskName);
      }
      
      if (rowData.rowPath && rowData.rowPath.length >= 2) {
        const pathStepId = rowData.rowPath[0];
        const pathTaskName = rowData.rowPath[1];
        if (pathStepId && pathTaskName && pathTaskName.trim() !== "" && !this.isStepIdLike(pathTaskName)) {
          stepToTaskNameMap.set(pathStepId, pathTaskName);
        }
        
        for (let i = 2; i < rowData.rowPath.length; i += 2) {
          const levelStepId = rowData.rowPath[i];
          const levelTaskName = rowData.rowPath[i + 1];
          if (levelStepId && levelTaskName && levelTaskName.trim() !== "" && !this.isStepIdLike(levelTaskName)) {
            const fullStepId = rowData.rowPath.slice(0, i + 1).filter((_, idx) => idx % 2 === 0).join('.');
            stepToTaskNameMap.set(fullStepId, levelTaskName);
          }
        }
      }
    }

    // Additional from all nodes
    for (const rn of this.allRowNodes) {
      const rowData = this.extractRowDataWithPath(rn);
      if (!rowData.stepId) continue;
      
      const value = this.toStr(rn.value);
      if (value.trim() !== "" && !this.isStepIdLike(value)) {
        stepToTaskNameMap.set(rowData.stepId, value);
      }
    }

    // Update cache with new or uncached task names
    for (const [stepId, taskName] of stepToTaskNameMap.entries()) {
      if (taskName.trim() !== "" && taskName !== stepId && !this.isStepIdLike(taskName)) {
        if (!this.taskNameCache.has(stepId)) {
          this.taskNameCache.set(stepId, taskName);
        }
      }
    }

    for (const rn of rowLeaves) {
      const rowData = this.extractRowDataWithPath(rn);
      if (!rowData.stepId) continue;

      const stepParts = rowData.stepId.split('.');
      for (let i = 0; i < stepParts.length; i++) {
        const currentStepId = stepParts.slice(0, i + 1).join('.');
        const parentStepId = i > 0 ? stepParts.slice(0, i).join('.') : undefined;
        
        if (!this.hierarchyMap.has(currentStepId)) {
          let taskName = stepToTaskNameMap.get(currentStepId);
          if (!taskName || taskName === currentStepId) {
            taskName = this.findBestTaskNameForStep(currentStepId, stepToTaskNameMap);
          }
          
          this.hierarchyMap.set(currentStepId, {
            stepId: currentStepId,
            taskName: taskName || currentStepId,
            level: i,
            parentId: parentStepId,
            children: new Set<string>(),
          });
        }

        if (parentStepId && this.hierarchyMap.has(parentStepId)) {
          this.hierarchyMap.get(parentStepId)!.children.add(currentStepId);
        }
      }
    }
  }

  private findBestTaskNameForStep(stepId: string, stepToTaskNameMap: Map<string, string>): string {
    if (this.taskNameCache.has(stepId)) {
      return this.taskNameCache.get(stepId)!;
    }

    if (stepToTaskNameMap.has(stepId)) {
      const taskName = stepToTaskNameMap.get(stepId)!;
      if (taskName && taskName !== stepId && !this.isStepIdLike(taskName)) {
        return taskName;
      }
    }

    for (const rowNode of this.allRowNodes) {
      const rowData = this.extractRowDataWithPath(rowNode);
      
      if (rowData.rowPath) {
        for (let i = 0; i < rowData.rowPath.length - 1; i += 2) {
          const pathStepId = rowData.rowPath[i];
          const pathTaskName = rowData.rowPath[i + 1];
          
          if (pathStepId === stepId && pathTaskName && pathTaskName.trim() !== "" && !this.isStepIdLike(pathTaskName)) {
            return pathTaskName;
          }
        }
      }
      
      if (rowData.stepId === stepId && rowData.taskName && rowData.taskName.trim() !== "" && !this.isStepIdLike(rowData.taskName)) {
        return rowData.taskName;
      }
    }

    const childSteps = Array.from(stepToTaskNameMap.keys()).filter(id => id.startsWith(stepId + '.'));
    if (childSteps.length > 0) {
      for (const childStepId of childSteps) {
        const childTaskName = stepToTaskNameMap.get(childStepId);
        if (childTaskName && childTaskName.trim() !== "" && !this.isStepIdLike(childTaskName)) {
          for (const rowNode of this.allRowNodes) {
            const rowData = this.extractRowDataWithPath(rowNode);
            if (rowData.stepId === childStepId && rowData.rowPath && rowData.rowPath.length >= 2) {
              const stepParts = stepId.split('.');
              const targetLevel = stepParts.length;
              if (rowData.rowPath.length >= targetLevel * 2) {
                const parentTaskName = rowData.rowPath[(targetLevel - 1) * 2 + 1];
                if (parentTaskName && parentTaskName.trim() !== "" && !this.isStepIdLike(parentTaskName)) {
                  return parentTaskName;
                }
              }
            }
          }
        }
      }
    }

    return stepId;
  }

  private markNodeAndAncestorsVisible(stepId: string, visibleNodes: Set<string>): void {
    const parts = stepId.split('.');
    for (let i = 1; i <= parts.length; i++) {
      const ancestorId = parts.slice(0, i).join('.');
      visibleNodes.add(ancestorId);
    }
  }

  private ensureParentTaskNames(visibleNodes: Set<string>, stepToTaskName: Map<string, string>): void {
    for (const stepId of visibleNodes) {
      if (!stepToTaskName.has(stepId) || stepToTaskName.get(stepId) === stepId) {
        const taskName = this.taskNameCache.get(stepId) || this.findTaskNameForStep(stepId);
        stepToTaskName.set(stepId, taskName);
        
        if (this.hierarchyMap.has(stepId)) {
          this.hierarchyMap.get(stepId)!.taskName = taskName;
        }
      }
    }
  }

  private extractRowDataWithPath(rowNode: DataViewMatrixNode): RowData {
    let stepId = "";
    let taskName = "";
    const rowPath: string[] = [];
    let hierarchyLevel = 0;
    let parentStepId: string | undefined;

    let currentNode: DataViewMatrixNode | undefined = rowNode;
    const pathValues: string[] = [];

    while (currentNode) {
      if (currentNode.value !== undefined) {
        pathValues.unshift(this.toStr(currentNode.value));
      }
      currentNode = (currentNode as any).parent;
    }

    rowPath.push(...pathValues);
    hierarchyLevel = pathValues.length - 1;

    if (pathValues.length >= 2) {
      stepId = pathValues[0];
      taskName = pathValues[1];
      
      const stepParts = [pathValues[0]];
      for (let i = 2; i < pathValues.length; i++) {
        if (this.isStepIdLike(pathValues[i])) {
          stepParts.push(pathValues[i]);
        }
      }
      
      if (stepParts.length > 1) {
        stepId = stepParts.join('.');
        parentStepId = stepParts.slice(0, -1).join('.');
      }
    } else if (pathValues.length === 1) {
      stepId = pathValues[0];
      taskName = "";
    }

    return {
      stepId: stepId,
      taskName: taskName,
      fullStepId: stepId,
      rowPath: rowPath,
      hierarchyLevel: hierarchyLevel,
      parentStepId: parentStepId
    };
  }

  private isStepIdLike(value: string): boolean {
    return /^\d+(\.\d+)*$/.test(value.trim());
  }

  private buildStepTreeWithHierarchy(stepIds: string[], stepToTaskName: Map<string, string>, visibleNodes: Set<string>): StepNode[] {
    const uniq = Array.from(new Set(stepIds)).sort(this.stepComparator);
    const map = new Map<string, StepNode>();
    const roots: StepNode[] = [];

    const ensure = (id: string): StepNode => {
      let n = map.get(id);
      if (!n) {
        let taskName = this.taskNameCache.get(id) || stepToTaskName.get(id) || "";
        if (!taskName || taskName === id) {
          taskName = this.findTaskNameForStep(id);
        }
        
        n = {
          id,
          label: id,
          children: [],
          taskName: taskName,
        };
        map.set(id, n);
      }
      return n;
    };

    for (const id of uniq) {
      if (!id) continue;
      ensure(id);
    }

    for (const id of uniq) {
      if (!id) continue;
      const parts = id.split(".");
      const node = ensure(id);
      
      if (parts.length === 1) {
        if (!roots.some(r => r.id === id)) {
          roots.push(node);
        }
      } else {
        const parentId = parts.slice(0, -1).join(".");
        if (visibleNodes.has(parentId) || stepToTaskName.has(parentId)) {
          const parent = ensure(parentId);
          if (!parent.children.some(c => c.id === id)) {
            parent.children.push(node);
          }
          
          if (parts.length === 2 && !roots.some(r => r.id === parentId)) {
            roots.push(parent);
          }
        } else {
          if (!roots.some(r => r.id === id)) {
            roots.push(node);
          }
        }
      }
    }

    const sortRec = (n: StepNode) => {
      n.children.sort(this.stepComparator);
      for (const c of n.children) sortRec(c);
    };
    
    for (const r of roots) sortRec(r);
    return roots.sort(this.stepComparator);
  }

  private createUniqueRowKey(rowData: RowData): string {
    if (rowData.rowPath && rowData.rowPath.length > 0) {
      return rowData.rowPath.join("_");
    }
    return rowData.stepId;
  }

  private buildHierarchicalSelection(
    selectionBuilder: any, 
    leafNode: DataViewMatrixNode, 
    levels?: any[]
  ): any {
    const hierarchy: DataViewMatrixNode[] = [];
    let currentNode: DataViewMatrixNode | undefined = leafNode;
    
    while (currentNode) {
      hierarchy.unshift(currentNode);
      currentNode = (currentNode as any).parent;
    }

    for (let i = 0; i < hierarchy.length; i++) {
      const node = hierarchy[i];
      if (node.identity && levels) {
        const nodeLevel = levels[Math.min(i, levels.length - 1)];
        selectionBuilder = selectionBuilder.withMatrixNode(node, [nodeLevel]);
      }
    }

    if (leafNode.identity && levels) {
      selectionBuilder = selectionBuilder.withMatrixNode(leafNode, levels);
    }

    return selectionBuilder;
  }

  private selectTask(stepId: string, taskName: string): void {
    console.log(`Selecting task: ${stepId}, ${taskName}`);
    
    let targetSelection: SelectionData | undefined;
    
    for (const [key, selectionData] of this.selectionIds.entries()) {
      if (key.startsWith("step_") && 
          selectionData.stepId === stepId && 
          selectionData.taskName === taskName) {
        targetSelection = selectionData;
        break;
      }
    }

    if (targetSelection) {
      console.log(`Found unique selection data for step ${stepId}`, targetSelection);
      this.selectionManager.select(targetSelection.selectionId, false).then(() => {
        console.log("Selection applied successfully");
        this.updateSelectionState();
      }).catch((error) => {
        console.error("Selection failed:", error);
      });
    } else {
      console.warn(`No unique selection data found for step ${stepId} with task ${taskName}`);
      
      const fallbackKey = Array.from(this.selectionIds.keys()).find(key => 
        key.startsWith("step_") && key.includes(stepId)
      );
      
      if (fallbackKey) {
        const fallbackSelection = this.selectionIds.get(fallbackKey);
        if (fallbackSelection) {
          console.log("Using fallback selection");
          this.selectionManager.select(fallbackSelection.selectionId, false);
          this.updateSelectionState();
        }
      }
    }
  }

  private selectValue(stepId: string, taskName: string, roleId: string, value: string): void {
    console.log(`Selecting value: ${stepId}, ${roleId}, ${value}`);
    
    let targetSelection: SelectionData | undefined;
    
    for (const [key, selectionData] of this.selectionIds.entries()) {
      if (key.startsWith("val_") && 
          selectionData.stepId === stepId && 
          selectionData.taskName === taskName &&
          selectionData.roleId === roleId &&
          selectionData.isEmpty !== true) {
        targetSelection = selectionData;
        break;
      }
    }

    if (targetSelection) {
      console.log(`Found unique value selection for step ${stepId}, role ${roleId}`, targetSelection);
      this.selectionManager.select(targetSelection.selectionId, false);
      this.updateSelectionState();
    } else {
      console.warn(`No unique value selection found for step ${stepId}, task ${taskName}, role ${roleId}`);
    }
  }

  private updateSelectionState(): void {
    const selectedIds = this.selectionManager.getSelectionIds();
    console.log("Updating selection state, selected IDs count:", selectedIds?.length || 0);

    this.target.querySelectorAll(".selected").forEach((el) => {
      el.classList.remove("selected");
    });

    if (selectedIds && selectedIds.length > 0) {
      this.selectionIds.forEach((selectionData, key) => {
        const isSelected = selectedIds.some(selectedId => 
          this.isSelectionIdEqual(selectedId, selectionData.selectionId)
        );

        if (!isSelected) return;

        console.log(`Highlighting selection: ${key}`, selectionData);

        if (key.startsWith("step_")) {
          const stepId = selectionData.fullStepId || selectionData.stepId;
          const taskCells = this.target.querySelectorAll(
            `tr[data-step-id="${stepId}"] .task-cell`
          );
          taskCells.forEach((cell) => {
            const cellText = cell.textContent?.trim();
            if (cellText === selectionData.taskName) {
              cell.classList.add("selected");
              console.log("Selected task cell:", cell);
            }
          });
        } else if (key.startsWith("val_")) {
          const stepId = selectionData.fullStepId || selectionData.stepId;
          const roleHeader = selectionData.roleId!;
          const valueCells = this.target.querySelectorAll(
            `tr[data-step-id="${stepId}"] td.value-cell[data-role-header="${roleHeader}"]`
          );
          valueCells.forEach((cell) => {
            cell.classList.add("selected");
            console.log("Selected value cell:", cell);
          });
        }
      });
    }
  }

  private isSelectionIdEqual(id1: ISelectionId, id2: ISelectionId): boolean {
    if (id1 === id2) return true;
    
    try {
      const id1Str = JSON.stringify(id1);
      const id2Str = JSON.stringify(id2);
      return id1Str === id2Str;
    } catch {
      try {
        return this.compareSelectionProperties(id1, id2);
      } catch {
        return false;
      }
    }
  }

  private compareSelectionProperties(id1: any, id2: any): boolean {
    if (!id1 || !id2) return false;
    
    const props = ['key', 'selector', 'identity', 'expr'];
    
    for (const prop of props) {
      if (id1[prop] !== undefined && id2[prop] !== undefined) {
        if (JSON.stringify(id1[prop]) !== JSON.stringify(id2[prop])) {
          return false;
        }
      }
    }
    
    return true;
  }

  private addStyles(container: HTMLElement): void {
    const existingStyle = container.querySelector("style");
    if (existingStyle) {
      existingStyle.remove();
    }

    const style = document.createElement("style");
    style.textContent = `
      .html-matrix {
        font-family: ${this.visualSettings.rows.fontFamily};
        font-size: ${this.visualSettings.rows.fontSize}px;
        line-height: 1.4;
        color: ${this.visualSettings.rows.fontColor};
        background: #fafafa;
        padding: 8px;
        border-radius: ${this.visualSettings.general.borderRadius}px;
        box-shadow: 0 2px 8px ${this.visualSettings.general.shadowColor};
        height: 100%;
        display: flex;
        flex-direction: column;
      }

      .scroll-container {
        flex: 1;
        overflow: auto;
        max-height: 100%;
        position: relative;
        background: ${this.visualSettings.rows.backgroundColor};
        border-radius: ${this.visualSettings.general.borderRadius}px;
        box-shadow: 0 1px 3px ${this.visualSettings.general.shadowColor};
      }

      .matrix-table {
        width: 100%;
        border-collapse: collapse;
        background: ${this.visualSettings.rows.backgroundColor};
        position: relative;
      }

      .matrix-header {
        background: ${this.visualSettings.header.backgroundColor};
        color: ${this.visualSettings.header.fontColor};
        z-index: 20;
      }

      .sticky-header {
        position: sticky;
        top: 0;
        z-index: 20;
      }

      .matrix-header th {
        padding: 12px 8px;
        font-weight: ${this.visualSettings.header.fontWeight};
        font-family: ${this.visualSettings.header.fontFamily};
        font-size: ${this.visualSettings.header.fontSize}px;
        text-align: left;
        border-right: 1px solid ${this.visualSettings.header.borderColor};
        position: relative;
        background: inherit;
      }

      .matrix-header th:last-child {
        border-right: none;
      }

      .header-step {
        min-width: 120px;
        background: rgba(255,255,255,0.1);
      }

      .header-task {
        min-width: 200px;
        background: rgba(255,255,255,0.05);
      }

      .header-role {
        min-width: 80px;
        text-align: center;
        font-size: ${Math.max(this.visualSettings.header.fontSize - 1, 10)}px;
      }

      .matrix-body {
        background: ${this.visualSettings.rows.backgroundColor};
      }

      .matrix-row {
        transition: all 0.2s ease;
        border-bottom: 1px solid #f0f0f0;
      }

      .matrix-row:hover {
        background-color: ${this.visualSettings.rows.hoverColor};
        transform: translateX(2px);
      }

      .matrix-row.has-data {
        font-weight: normal;
      }

      .matrix-row.hierarchy-only {
        background: ${this.visualSettings.rows.alternateBackgroundColor};
        font-style: italic;
        opacity: 0.8;
      }

      .root-row {
        background: ${this.visualSettings.rows.alternateBackgroundColor};
        border-left: 3px solid ${this.visualSettings.header.backgroundColor};
      }

      .root-row:hover {
        background: ${this.visualSettings.rows.hoverColor};
        border-left-color: ${this.visualSettings.selection.borderColor};
      }

      .child-row {
        background: ${this.visualSettings.rows.backgroundColor};
        border-left: 3px solid transparent;
      }

      .depth-1 { background: ${this.addOpacityToColor(this.visualSettings.header.backgroundColor, 0.02)}; }
      .depth-2 { background: ${this.addOpacityToColor(this.visualSettings.header.backgroundColor, 0.04)}; }
      .depth-3 { background: ${this.addOpacityToColor(this.visualSettings.header.backgroundColor, 0.06)}; }

      .step-cell {
        padding: 8px 4px;
        border-right: 1px solid #e8e8e8;
        vertical-align: middle;
        min-width: 120px;
        font-family: ${this.visualSettings.rows.fontFamily};
        font-size: ${this.visualSettings.rows.fontSize}px;
        color: ${this.visualSettings.rows.fontColor};
      }

      .step-wrapper { display: flex; align-items: center; gap: 6px; }

      .expand-btn {
        width: 18px; height: 18px; border: none;
        background: ${this.visualSettings.header.backgroundColor}; 
        color: ${this.visualSettings.header.fontColor}; 
        border-radius: 3px;
        cursor: pointer; display: flex; align-items: center; justify-content: center;
        font-size: 10px; transition: all 0.2s ease; flex-shrink: 0;
      }
      .expand-btn:hover { 
        background: ${this.darkenColor(this.visualSettings.header.backgroundColor, 0.1)}; 
        transform: scale(1.1); 
      }
      .expand-btn.expanded { 
        background: #28a745; 
        transform: rotate(90deg); 
      }

      .expand-spacer { width: 18px; height: 18px; flex-shrink: 0; }

      .step-label { 
        font-weight: 500; 
        color: ${this.visualSettings.rows.fontColor}; 
        user-select: none; 
      }

      .task-cell {
        padding: 8px 12px;
        border-right: 1px solid #e8e8e8;
        vertical-align: middle;
        max-width: 300px;
        word-wrap: break-word;
        color: ${this.visualSettings.rows.fontColor};
        font-family: ${this.visualSettings.rows.fontFamily};
        font-size: ${Math.max(this.visualSettings.rows.fontSize + 1, 13)}px;
        line-height: 1.3;
      }

      .selectable-task { 
        cursor: pointer; 
        transition: all 0.2s ease; 
      }
      .selectable-task:hover { 
        background-color: ${this.addOpacityToColor(this.visualSettings.header.backgroundColor, 0.1)}; 
        transform: scale(1.02); 
      }

      .hierarchy-task { 
        color: #7f8c8d; 
        font-style: italic; 
        cursor: default;
      }

      .selectable-value { 
        cursor: pointer; 
        transition: all 0.2s ease; 
        position: relative; 
      }
      .selectable-value:hover { 
        background-color: ${this.addOpacityToColor(this.visualSettings.header.backgroundColor, 0.1)}; 
        transform: scale(1.05); 
      }

      .hierarchy-value { 
        color: #bdc3c7; 
        cursor: default;
      }

      .selected {
        background-color: ${this.visualSettings.selection.backgroundColor} !important;
        border: 2px solid ${this.visualSettings.selection.borderColor} !important;
        font-weight: ${this.visualSettings.selection.fontWeight} !important;
        box-shadow: 0 2px 4px ${this.addOpacityToColor(this.visualSettings.selection.borderColor, 0.3)} !important;
      }

      .value-cell {
        padding: 6px 8px; text-align: center;
        border-right: 1px solid #f0f0f0; vertical-align: middle;
        min-width: 60px; 
        font-size: ${Math.max(this.visualSettings.rows.fontSize - 1, 11)}px;
        font-family: ${this.visualSettings.rows.fontFamily};
        color: ${this.visualSettings.rows.fontColor};
      }
      .value-cell:last-child { border-right: none; }

      .has-value {
        background: linear-gradient(135deg, #e8f4f8 0%, #f0f8ff 100%);
        font-weight: 600; color: #2980b9; border-radius: 3px; position: relative;
      }
      .has-value::before {
        content: ''; position: absolute; top: 0; left: 0; right: 0; height: 2px;
        background: linear-gradient(90deg, #3498db, #2ecc71); border-radius: 3px 3px 0 0;
      }

      /* Styles cho approval values */
      .approval-value {
        background: ${this.visualSettings.approval.backgroundColor} !important;
        color: ${this.visualSettings.approval.fontColor} !important;
        font-weight: ${this.visualSettings.approval.fontWeight} !important;
        border: 2px solid ${this.visualSettings.approval.borderColor} !important;
        border-radius: 4px;
        position: relative;
        animation: approvalPulse 2s ease-in-out infinite;
      }

      .approval-value:hover {
        background-color: ${this.darkenColor(this.visualSettings.approval.backgroundColor, 0.1)} !important;
        transform: scale(1.08) !important;
        box-shadow: 0 4px 12px ${this.addOpacityToColor(this.visualSettings.approval.borderColor, 0.4)} !important;
      }

      @keyframes approvalPulse {
        0%, 100% {
          box-shadow: 0 2px 4px ${this.addOpacityToColor(this.visualSettings.approval.borderColor, 0.3)};
        }
        50% {
          box-shadow: 0 4px 8px ${this.addOpacityToColor(this.visualSettings.approval.borderColor, 0.5)},
                      0 0 0 2px ${this.addOpacityToColor(this.visualSettings.approval.borderColor, 0.2)};
        }
      }

      .empty-value { 
        color: #bdc3c7; 
        font-style: italic;
      }

      .selectable-task::after {
        content: '🔗'; opacity: 0; transition: opacity 0.2s ease; margin-left: 8px; font-size: 10px;
      }
      .selectable-task:hover::after { opacity: 0.6; }

      .selectable-value::after {
        content: '📊'; opacity: 0; transition: opacity 0.2s ease; position: absolute; font-size: 8px; top: 2px; right: 2px;
      }
      .selectable-value:hover::after { opacity: 0.6; }

      /* Override cho approval values để không bị che bởi ::after */
      .approval-value.selectable-value::after {
        display: none;
      }

      @media (max-width: 768px) {
        .html-matrix { font-size: ${Math.max(this.visualSettings.rows.fontSize - 1, 11)}px; padding: 4px; }
        .matrix-header th { padding: 8px 6px; font-size: ${Math.max(this.visualSettings.header.fontSize - 1, 11)}px; }
        .step-cell, .task-cell { padding: 6px 4px; }
        .task-cell { max-width: 200px; }
      }

      .matrix-row { opacity: 1; transform: translateY(0); }
      .matrix-row[style*="display: none"] { opacity: 0; transform: translateY(-10px); }

      .scroll-container::-webkit-scrollbar { width: 6px; height: 6px; }
      .scroll-container::-webkit-scrollbar-track { background: #f1f1f1; border-radius: 3px; }
      .scroll-container::-webkit-scrollbar-thumb { background: #c1c1c1; border-radius: 3px; }
      .scroll-container::-webkit-scrollbar-thumb:hover { background: #a8a8a8; }
    `;

    container.appendChild(style);
  }

  // Helper methods for color manipulation
  private addOpacityToColor(color: string, opacity: number): string {
    // Convert hex to rgba
    if (color.startsWith('#')) {
      const hex = color.slice(1);
      const r = parseInt(hex.substr(0, 2), 16);
      const g = parseInt(hex.substr(2, 2), 16);
      const b = parseInt(hex.substr(4, 2), 16);
      return `rgba(${r}, ${g}, ${b}, ${opacity})`;
    }
    return color;
  }

  private darkenColor(color: string, amount: number): string {
    if (color.startsWith('#')) {
      const hex = color.slice(1);
      const num = parseInt(hex, 16);
      const amt = Math.round(2.55 * amount * 100);
      const R = (num >> 16) - amt;
      const G = (num >> 8 & 0x00FF) - amt;
      const B = (num & 0x0000FF) - amt;
      return "#" + (0x1000000 + (R < 255 ? R < 1 ? 0 : R : 255) * 0x10000 +
        (G < 255 ? G < 1 ? 0 : G : 255) * 0x100 +
        (B < 255 ? B < 1 ? 0 : B : 255)).toString(16).slice(1);
    }
    return color;
  }

  private toggle(rowId: string, tbody: HTMLElement, btn: HTMLButtonElement) {
    const expanded = btn.getAttribute("aria-expanded") === "true";
    btn.innerHTML = expanded ? "▶" : "▼";
    btn.setAttribute("aria-expanded", expanded ? "false" : "true");
    btn.classList.toggle("expanded", !expanded);

    const rows = Array.from(tbody.querySelectorAll<HTMLTableRowElement>("tr"));
    for (const r of rows) {
      const p = r.getAttribute("data-parent");
      if (p === rowId) {
        (r as HTMLElement).style.display = expanded ? "none" : "table-row";
        if (expanded) {
          this.hideSubtree(r.getAttribute("data-id")!, tbody);
        }
      }
    }
  }

  private hideSubtree(id: string, tbody: HTMLElement) {
    const rows = Array.from(tbody.querySelectorAll<HTMLTableRowElement>("tr"));
    for (const r of rows) {
      const p = r.getAttribute("data-parent");
      if (p === id) {
        (r as HTMLElement).style.display = "none";
        const childId = r.getAttribute("data-id")!;
        const btn = r.querySelector<HTMLButtonElement>("button[aria-expanded]");
        if (btn) {
          btn.innerHTML = "▶";
          btn.setAttribute("aria-expanded", "false");
          btn.classList.remove("expanded");
        }
        this.hideSubtree(childId, tbody);
      }
    }
  }

  private collapseAll(tbody: HTMLElement) {
    const rows = Array.from(tbody.querySelectorAll<HTMLTableRowElement>("tr[data-parent]"));
    for (const r of rows) (r as HTMLElement).style.display = "none";
  }

  private expandAll(tbody: HTMLElement) {
    const rows = tbody.querySelectorAll('tr[data-parent]');
    rows.forEach(row => {
      (row as HTMLElement).style.display = 'table-row';
    });

    const buttons = tbody.querySelectorAll('button.expand-btn');
    buttons.forEach(btn => {
      const button = btn as HTMLButtonElement;
      button.innerHTML = '▼';
      button.setAttribute('aria-expanded', 'true');
      button.classList.add('expanded');
    });
  }

  private getRowLeaves(root?: DataViewMatrixNode | null): DataViewMatrixNode[] {
    if (!root) return [];
    const out: DataViewMatrixNode[] = [];
    const walk = (n: DataViewMatrixNode, parent?: DataViewMatrixNode) => {
      (n as any).parent = parent;

      if (n.children && n.children.length) {
        for (const c of n.children) walk(c, n);
      } else {
        out.push(n);
      }
    };
    if (root.children) for (const c of root.children) walk(c, root);
    return out;
  }

  private getColumnLeavesWithIndex(root?: DataViewMatrixNode | null): {
    leafIndex: number;
    header: string;
    node?: DataViewMatrixNode;
  }[] {
    const out: { leafIndex: number; header: string; node?: DataViewMatrixNode }[] = [];
    if (!root) return out;
    let idx = 0;
    const walk = (n: DataViewMatrixNode) => {
      if (n.children && n.children.length) {
        for (const c of n.children) walk(c);
      } else {
        out.push({ leafIndex: idx++, header: this.toStr(n.value), node: n });
      }
    };
    if (root.children) for (const c of root.children) walk(c);
    return out;
  }

  private extractStringValues(rowNode: DataViewMatrixNode, totalLeaves: number): string[] {
    const arr = this.emptyStringArray(totalLeaves);
    if (!rowNode.values) return arr;

    const raw: any = rowNode.values as any;

    if (Array.isArray(raw)) {
      for (let i = 0; i < Math.min(totalLeaves, raw.length); i++) {
        arr[i] = this.toStr(raw[i]?.value);
      }
    } else {
      for (let i = 0; i < totalLeaves; i++) {
        const v: DataViewMatrixNodeValue | undefined = raw[i];
        arr[i] = this.toStr(v?.value);
      }
    }

    return arr;
  }

  private stepComparator = (a: StepNode | string, b: StepNode | string): number => {
    const as = typeof a === "string" ? a : a.id;
    const bs = typeof b === "string" ? b : b.id;
    const ap = as.split(".").map((x) => parseInt(x, 10));
    const bp = bs.split(".").map((x) => parseInt(x, 10));
    const len = Math.max(ap.length, bp.length);
    for (let i = 0; i < len; i++) {
      const ai = ap[i] ?? -1;
      const bi = bp[i] ?? -1;
      if (ai !== bi) return ai - bi;
    }
    return 0;
  };

  private isNullishHeader(s: string): boolean {
    const t = (s || "").trim();
    return t === "" || t.toLowerCase() === "null";
  }

  private toStr(v: any): string {
    if (v === null || v === undefined) return "";
    return String(v);
  }

  private emptyStringArray(n: number): string[] {
    return Array.from({ length: n }, () => "");
  }

  private combineStringArrays(a: string[], b: string[]): string[] {
    return a.map((x, i) => x || b[i] || "");
  }

  private formatString(s: string): string {
    return s || "";
  }
}

interface StepNode {
  id: string;
  label: string;
  children: StepNode[];
  taskName: string;
}