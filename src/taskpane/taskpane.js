

// 页面加载完成后执行
Office.onReady(() => {
    console.log("Office.js 已加载");
    // 扫描文档按钮点击事件
    // document.getElementById('scan-document').addEventListener('click', scanDocument);          
    // 删除空行按钮点击事件
    // document.getElementById('remove-empty-lines').addEventListener('click', removeEmptyLines);
    //设置外部引用样式库
    // document.getElementById('apply-line-spacing').addEventListener("click",formatSelectedText)

    //设置全局默认首行缩进
//    document.getElementById('set-globaFirst-btn').addEventListener("click",getFirstLineIndent)

//    document.getElementById('set-exactLine-btn').addEventListener("click",setExactLineSpacing)

//    document.getElementById('delete-comments-btn').addEventListener("click",deleteCommentsFromSelectedParagraph)

    //根据选择的省份进行格式变换        
    document.getElementById('applyFormat').addEventListener("click",applyFormat)

    //查询是否符合默认的格式
    document.getElementById('check-seleceDocment-btn').addEventListener("click",selectAllWordDOcument)

    //重置
    document.getElementById("resetForm").onclick = resetForm;

    //查询省份模板
    document.getElementById("provinceSelect").onchange = loadProvinceFormat;
    // 初始化省份格式预设
    initProvinceFormats();
            
});


// 中文字号和磅值对应表
const fontSizeMap = {
  "初号": 42,
  "小初": 36,
  "一号": 26,
  "小一": 24,
  "二号": 22,
  "小二": 18,
  "三号": 16,
  "小三": 15,
  "四号": 14,
  "小四": 12,
  "五号": 10.5,
  "小五": 9,
  "六号": 7.5,
  "小六": 6.5,
  "七号": 5.5,
  "八号": 5
};


// 省份格式预设
const provinceFormats = {
    "beijing": { fontSize: 16, fontName: "宋体", indentation: 2, lineSpacing: 1.5 },
    "shanghai": { fontSize: 14, fontName: "微软雅黑", indentation: 0, lineSpacing: 1.8 },
    "hebei": { fontSize: 14, fontName: "宋体", indentation: 2, lineSpacing: 1.5 }
    
};

function initProvinceFormats() {
    // 可以在这里添加更复杂的初始化逻辑
    console.log("格式设置工具已初始化1");
}
// 加载省份对应的格式设置
function loadProvinceFormat() {
    const provinceSelect = document.getElementById("provinceSelect");
    const selectedProvince = provinceSelect.value;
    
    if (selectedProvince && provinceFormats[selectedProvince]) {
        const format = provinceFormats[selectedProvince];
        
        document.getElementById("fontSize").value = format.fontSize;
        document.getElementById("fontName").value = format.fontName;
        document.getElementById("indentation").value = format.indentation;
        document.getElementById("lineSpacing").value = format.lineSpacing;
    } else {
        // 清空或重置表单
        resetForm();
    }
}


// 应用格式到Word文档set-globaFirst-btn
async function applyFormat() {
    // try {
        showStatus('正在应用...', 'success');
        addLog("开始应用选定格式整改文档...", "info");


         //获取多选框的值
        let checkValues =  getSelectedValues();

        //修改title
        applyFormatByTitle(checkValues.title)

        applyFormatByTxt(checkValues.txt)

        applyFormatByTable(checkValues.table)


        //检查是否勾选附加功能
       const utlisSelectAll =  getSelectedUtilsValues()

       utlisSelectAll.forEach(item=>{
          if(item === 'deleteSpace'){
              removeSpaces()
          }

           if(item === 'deleteBlank'){
              removeEmptyLines()
          }
       })

       //删除所有批注


        
}


/**
 * 检查各个段落是否存在不符合数据
 */
async function selectAllWordDOcument() {

    showStatus('正在应用...', 'success');

     //获取多选框的值
    let checkValues =  getSelectedValues();

    selectAllWordByTitle(checkValues.title);

    selectAllWordByTxt(checkValues.txt);

    selectAllWordByTable(checkValues.table);
 
}


/**
 * 整改选择多选框的所有属性
 * @param {Array} titleArrey 
 */

async function applyFormatByTitle(titleArrey) {

        showStatus('正在应用...', 'success');
        addLog("开始应用选定格式整改文档...", "info");
        
        await Word.run(async (context) => {

        // 获取当前选区
        const paragraphs = context.document.body.paragraphs;

        paragraphs.load("items/styleBuiltIn,tableNestingLevel");

        await context.sync();  
        
        //设置一个固定值 为3
        for(const item of titleArrey){
            let pInt = 0;
            console.log(item)
            const itemValue = document.getElementById(item).value

            for (const p of paragraphs.items) {

                addLog(`整改第${pInt + 1}段落标题开始...`, "info");
                const styleBuiltIn = p.styleBuiltIn || "";
                 // 跳过内置标题（Heading1/Heading2/...）
                if (typeof styleBuiltIn === "string" && styleBuiltIn.indexOf("Heading") === 0) {
                                    
                    if(item === 'fontSizeByTitle'){
                        addLog(`整改第${pInt + 1}段落标题字号为【${itemValue}】磅`, "info");
                        p.font.size = toPoints(itemValue) == null ? parseInt(itemValue) : toPoints(itemValue);
                    }

                    if(item === 'fontNameByTitle'){
                         addLog(`整改第${pInt + 1}段落标题字体为【${itemValue}】`, "info");
                        p.font.name = itemValue;
                    }

                    if(item === 'lineSpacingByTitle'){
                         addLog(`整改第${pInt + 1}段落标题行间距为【${itemValue * 12}】磅`, "info");
                        p.lineSpacing = itemValue * 12;
                    }

                    if(item === 'indentationByTitle'){
                        const fontSize = document.getElementById('fontSizeByTitle').value
                        addLog(`整改第${pInt + 1}段落标题首行缩进为【${toPoints(fontSize) == null ? fontSize * 2 : toPoints(fontSize) * 2}】磅`, "info");
                        p.firstLineIndent = toPoints(fontSize) == null ? fontSize * 2 : toPoints(fontSize) * 2;
                    }

                    if(item === 'spaceBeforeByTitle'){
                         addLog(`整改第${pInt + 1}段落标题段前为【${itemValue}】磅`, "info");
                        p.spaceBefore = parseInt(itemValue);
                    }

                    if(item === 'spaceAfterByTitle'){
                         addLog(`整改第${pInt + 1}段落标题段后为【${itemValue}】磅`, "info");
                        p.spaceAfter = parseInt(itemValue);
                    }
                };

                //删除批注


                addLog(`整改第${pInt + 1}段落标题完成`, "info");
                pInt++;
            } 
            await context.sync();
        }

        
        showStatus(`✅ 文档格式调整完成`, 'success');
      }).catch(function (error) {
            console.error("Error: " + error);
            if (error instanceof OfficeExtension.Error) {
                console.log("Debug info: " + JSON.stringify(error.debugInfo));
                showStatus(`❌ 文档格式调整失败: ${JSON.stringify(error.debugInfo)}`, 'error');
                addLog(`整改第${pInt + 1}段落失败：${JSON.stringify(error.debugInfo)}`, "error");
            }
        });
}

/**
 * 检查选择都多选框的所有属性
 * @param {Array} titleArrey 
 */
async function selectAllWordByTitle(titleArrey) {

  showStatus('正在应用...', 'success');

  await Word.run(async (context) => {

    // 获取当前文档的所有段落
      const paragraphs = context.document.body.paragraphs;
      paragraphs.load("items"); // 先加载 items 列表结构

      await context.sync();

      if (!paragraphs.items || paragraphs.items.length === 0) {
        console.log("文档没有段落");
        return;
      }

      // 2) 为所有段落一次性 load 需要的子属性（font 与 paragraphFormat）
      paragraphs.items.forEach(p => p.load(["font", "paragraphFormat"]));
      await context.sync();

      for(const item of titleArrey){
        let pInt = 0;
        const itemValue = document.getElementById(item).value
        // 4) 遍历检查并在不合格处添加注释
        for (const p of paragraphs.items) {
            addLog(`检查第${pInt + 1}段落开始...`, "info");
            //读取该字段的样式
            // 保护性读取（防止 undefined）
            const font = p.font || {};
            const fontName = font.name || "";
            const fontSize = font.size || 0;
            // 如果 firstLineIndent/lineSpacing 为 undefined，给默认值 0
            const firstLineIndent = (typeof p.firstLineIndent === "number") ? p.firstLineIndent : 0;
            const lineSpacing = (typeof p.lineSpacing === "number") ? p.lineSpacing : 0;

            const issues = [];

            const styleBuiltIn = p.styleBuiltIn || "";

             // 跳过内置标题（Heading1/Heading2/...）
            if (typeof styleBuiltIn === "string" && styleBuiltIn.indexOf("Heading") === 0) {
              const fontSizeUpdate = toPoints(itemValue) == null ? parseInt(itemValue) : toPoints(itemValue);
                if(item === 'fontSizeByTitle'){
                    if (Math.abs(fontSize - fontSizeUpdate) > 0.5) {
                        addLog(`检查第${pInt + 1}段落字号错误,字号应为 ${itemValue} 磅（当前：${fontSize}`, "error");
                        issues.push(`字号应为 ${itemValue} 磅（当前：${fontSize}）`);
                    }        
                }
                
                if(item === 'fontNameByTitle'){
                      if (fontName !== itemValue) {
                          addLog(`检查第${pInt + 1}段落字体错误,字体应为 ${itemValue} （当前：${fontName || "未读到"}`, "error");
                          issues.push(`字体应为 ${itemValue}（当前：${fontName || "未读到"}）`);
                    }
                }

                if(item === 'lineSpacingByTitle'){
                      if (Math.abs(lineSpacing - itemValue) > 0) {
                            addLog(`检查第${pInt + 1}段落行间距错误,行间距应为 ${Math.round(itemValue)} 磅（当前：${Math.round(lineSpacing)}`, "error");
                            issues.push(`行间距应约为 ${Math.round(itemValue)} 磅（当前：${Math.round(lineSpacing)})`);
                    }
                }

                if(item === 'indentationByTitle'){
                      // 获取不到暂时不支持
                      // 允许一定误差
                      if (Math.abs(firstLineIndent - itemValue) > 0) {
                          addLog(`检查第${pInt + 1}段落缩进错误,缩进应为 ${Math.round(itemValue)} 磅（当前：${Math.round(firstLineIndent)}`, "error");
                          issues.push(`首行缩进应约为 ${Math.round(itemValue)} 磅（当前：${Math.round(firstLineIndent)})`);
                    }
                }

               if (issues.length > 0) {
                  // 用段落的 Range 插入批注（更稳妥）
                  const r = p.getRange();
                  r.insertComment("格式检查不通过：\n" + issues.join("；\n"));
                } 
            };
          addLog(`整改第${pInt + 1}段落标题完成`, "info");
          pInt++;  
        }
      }
      await context.sync();
  }).catch(function (error) {
        console.error("Error: " + error);
        if (error instanceof OfficeExtension.Error) {
            showStatus(`❌ 文档格式调整失败: ${JSON.stringify(error.debugInfo)}`, 'error');
            addLog(`整改第${pInt + 1}段落失败：${JSON.stringify(error.debugInfo)}`, "error");
        }
    });
}



/**
 * 整改选择多选框的所有属性
 * @param {Array} txtArrey 
 */

async function applyFormatByTxt(txtArrey) {

        showStatus('正在应用...', 'success');
        
        await Word.run(async (context) => {

        // 获取当前选区
        const paragraphs = context.document.body.paragraphs;

        paragraphs.load("items/styleBuiltIn,tableNestingLevel");

        await context.sync();  
        
        //设置一个固定值 为3
        for(const item of txtArrey){
            let pInt = 0;
            console.log(item)
            const itemValue = document.getElementById(item).value
            console.log(itemValue)
            for (const p of paragraphs.items) {

                addLog(`整改第${pInt + 1}段落正文开始...`, "info");
                const styleBuiltIn = p.styleBuiltIn || "";
                const inTable = (p.tableNestingLevel ?? 0) > 0;

                if(inTable) continue;
                 // 跳过内置标题（Heading1/Heading2/...）
                if (typeof styleBuiltIn === "string" && styleBuiltIn.indexOf("Heading") === 0) continue;
                                    
                    if(item === 'fontSizeByTxt'){
                        addLog(`整改第${pInt + 1}段落正文字号为【${itemValue}】磅`, "info");
                        p.font.size = toPoints(itemValue) == null ? parseInt(itemValue) : toPoints(itemValue);
                    }

                    if(item === 'fontNameByTxt'){
                         addLog(`整改第${pInt + 1}段落正文字体为【${itemValue}】`, "info");
                        p.font.name = itemValue;
                    }

                    if(item === 'lineSpacingByTxt'){
                         addLog(`整改第${pInt + 1}段落正文行间距为【${itemValue * 12}】磅`, "info");
                        p.lineSpacing = itemValue * 12;
                    }

                    if(item === 'indentationByTxt'){
                        const fontSize = document.getElementById('fontSizeByTxt').value
                        addLog(`整改第${pInt + 1}段落正文首行缩进为【${toPoints(fontSize) == null ? fontSize * 2 : toPoints(fontSize) * 2}】磅`, "info");
                        p.firstLineIndent = toPoints(fontSize) == null ? fontSize * 2 : toPoints(fontSize) * 2;
                    }

                    if(item === 'spaceBeforeByTxt'){
                        

                         addLog(`整改第${pInt + 1}段落正文段前为【${itemValue}】磅`, "info");
                        p.spaceBefore = parseInt(itemValue);
                    }

                    if(item === 'spaceAfterByTxt'){
                         addLog(`整改第${pInt + 1}段落正文段后为【${itemValue}】磅`, "info");
                        p.spaceAfter = parseInt(itemValue);
                    }
                

                addLog(`整改第${pInt + 1}段落正文完成`, "info");
                pInt++;
            } 
            await context.sync();
        }

        
        showStatus(`✅ 文档格式调整完成`, 'success');
      }).catch(function (error) {
            console.error("Error: " + error);
            if (error instanceof OfficeExtension.Error) {
                console.log("Debug info: " + JSON.stringify(error.debugInfo));
                showStatus(`❌ 文档格式调整失败: ${JSON.stringify(error.debugInfo)}`, 'error');
                // addLog(`整改第${pInt + 1}段落失败：${JSON.stringify(error.debugInfo)}`, "error");
            }
        });
}

/**
 * 检查选择都多选框的所有属性
 * @param {Array} txtleArrey 
 */
async function selectAllWordByTxt(txtleArrey) {

  showStatus('正在应用...', 'success');

  await Word.run(async (context) => {

    // 获取当前文档的所有段落
      const paragraphs = context.document.body.paragraphs;
      paragraphs.load("items"); // 先加载 items 列表结构

      await context.sync();

      if (!paragraphs.items || paragraphs.items.length === 0) {
        console.log("文档没有段落");
        return;
      }

      // 2) 为所有段落一次性 load 需要的子属性（font 与 paragraphFormat）
      paragraphs.items.forEach(p => p.load(["font", "paragraphFormat"]));
      await context.sync();

      for(const item of txtleArrey){
        let pInt = 0;
        const itemValue = document.getElementById(item).value
        // 4) 遍历检查并在不合格处添加注释
        for (const p of paragraphs.items) {
            addLog(`检查第${pInt + 1}段落正文开始...`, "info");
            //读取该字段的样式
            // 保护性读取（防止 undefined）
            const font = p.font || {};
            const fontName = font.name || "";
            const fontSize = font.size || 0;
            // 如果 firstLineIndent/lineSpacing 为 undefined，给默认值 0
            const firstLineIndent = (typeof p.firstLineIndent === "number") ? p.firstLineIndent : 0;
            const lineSpacing = (typeof p.lineSpacing === "number") ? p.lineSpacing : 0;

            const spaceBefore = (typeof p.spaceBefore === "number") ? p.spaceBefore : 0;
            const spaceAfter = (typeof p.spaceAfter === "number") ? p.spaceAfter : 0;

            const issues = [];

            const styleBuiltIn = p.styleBuiltIn || "";
            const inTable = (p.tableNestingLevel ?? 0) > 0;

            if(inTable) continue;

             // 跳过内置标题（Heading1/Heading2/...）
            if (typeof styleBuiltIn === "string" && styleBuiltIn.indexOf("Heading") === 0) continue;
                if(item === 'fontSizeByTxt'){
                     const fontSizeUpdate = toPoints(itemValue) == null ? parseInt(itemValue) : toPoints(itemValue);
                    if (Math.abs(fontSize - fontSizeUpdate) > 0.5) {
                        addLog(`检查第${pInt + 1}段落字号错误,字号应为 ${itemValue} 磅（当前：${fontSize}`, "error");
                        issues.push(`字号应为 ${itemValue} 磅（当前：${fontSize}）`);
                    }        
                }
                
                if(item === 'fontNameByTxt'){
                      if (fontName !== itemValue) {
                          addLog(`检查第${pInt + 1}段落字体错误,字体应为 ${itemValue} （当前：${fontName || "未读到"}`, "error");
                          issues.push(`字体应为 ${itemValue}（当前：${fontName || "未读到"}）`);
                    }
                }

                if(item === 'lineSpacingByTxt'){
                      if (Math.abs(lineSpacing - itemValue) > 0) {
                            addLog(`检查第${pInt + 1}段落行间距错误,行间距应为 ${Math.round(itemValue)} 磅（当前：${Math.round(lineSpacing)}`, "error");
                            issues.push(`行间距应约为 ${Math.round(itemValue)} 磅（当前：${Math.round(lineSpacing)})`);
                    }
                }

                if(item === 'indentationByTxt'){
                      // 获取不到暂时不支持
                      // 允许一定误差
                      if (Math.abs(firstLineIndent - itemValue) > 0) {
                          addLog(`检查第${pInt + 1}段落缩进错误,缩进应为 ${Math.round(itemValue)} 磅（当前：${Math.round(firstLineIndent)}`, "error");
                          issues.push(`首行缩进应约为 ${Math.round(itemValue)} 磅（当前：${Math.round(firstLineIndent)})`);
                    }
                }

                 if(item === 'spaceBeforeByTxt'){
                      // 获取不到暂时不支持
                      // 允许一定误差
                      if (Math.abs(spaceBefore - itemValue) > 0) {
                          addLog(`检查第${pInt + 1}段落段前错误,段前应为 ${Math.round(itemValue)} 磅（当前：${Math.round(spaceBefore)}`, "error");
                          issues.push(`段前应约为 ${Math.round(itemValue)} 磅（当前：${Math.round(spaceBefore)})`);
                    }
                }

                 if(item === 'spaceAfterByTxt'){
                      // 获取不到暂时不支持
                      // 允许一定误差
                      if (Math.abs(spaceAfter - itemValue) > 0) {
                          addLog(`检查第${pInt + 1}段落段后错误,段后应为 ${Math.round(itemValue)} 磅（当前：${Math.round(spaceAfter)}`, "error");
                          issues.push(`段后应约为 ${Math.round(itemValue)} 磅（当前：${Math.round(spaceAfter)})`);
                    }
                }

               if (issues.length > 0) {
                  // 用段落的 Range 插入批注（更稳妥）
                  const r = p.getRange();
                  r.insertComment("格式检查不通过：\n" + issues.join("；\n"));
                } 
            
          addLog(`整改第${pInt + 1}段落正文完成`, "info");
          pInt++;  
        }
      }
      await context.sync();
  }).catch(function (error) {
        console.error("Error: " + error);
        if (error instanceof OfficeExtension.Error) {
            showStatus(`❌ 文档格式调整失败: ${JSON.stringify(error.debugInfo)}`, 'error');
            addLog(`整改第${pInt + 1}段落失败：${JSON.stringify(error.debugInfo)}`, "error");
        }
    });
}



/**
 * 整改选择多选框的所有属性
 * @param {Array} tableArrey 
 */

async function applyFormatByTable(tableArrey) {

        showStatus('正在应用...', 'success');
        
        await Word.run(async (context) => {

        // 获取当前选区
        const paragraphs = context.document.body.paragraphs;

        paragraphs.load("items/styleBuiltIn,tableNestingLevel");

        await context.sync();  
        
        //设置一个固定值 为3
        for(const item of tableArrey){
            let pInt = 0;
            console.log(item)
            const itemValue = document.getElementById(item).value

            for (const p of paragraphs.items) {

              const inTable = (p.tableNestingLevel ?? 0) > 0;

                addLog(`整改第${pInt + 1}段落表格开始...`, "info");
                 // 跳过内置标题（Heading1/Heading2/...）
                if (inTable) {
                                    
                    if(item === 'fontSizeByTable'){
                        addLog(`整改第${pInt + 1}段落表格字号为【${itemValue}】磅`, "info");
                        p.font.size = toPoints(itemValue) == null ? parseInt(itemValue) : toPoints(itemValue);
                    }

                    if(item === 'fontNameByTable'){
                         addLog(`整改第${pInt + 1}段落表格字体为【${itemValue}】`, "info");
                        p.font.name = itemValue;
                    }

                    if(item === 'lineSpacingByTable'){
                         addLog(`整改第${pInt + 1}段落表格行间距为【${itemValue * 12}】磅`, "info");
                        p.lineSpacing = itemValue * 12;
                    }

                    if(item === 'indentationByTable'){
                        const fontSize = document.getElementById('fontSizeByTable').value
                        addLog(`整改第${pInt + 1}段落表格首行缩进为【${toPoints(fontSize) == null ? fontSize * 2 : toPoints(fontSize) * 2}】磅`, "info");
                        p.firstLineIndent = toPoints(fontSize) == null ? fontSize * 2 : toPoints(fontSize) * 2;
                    }

                    if(item === 'spaceBeforeByTable'){
                         addLog(`整改第${pInt + 1}段落表格段前为【${itemValue}】磅`, "info");
                        p.spaceBefore = parseInt(itemValue);
                    }

                    if(item === 'spaceAfterByTable'){
                         addLog(`整改第${pInt + 1}段落表格段后为【${itemValue}】磅`, "info");
                        p.spaceAfter = parseInt(itemValue);
                    }
                };

                addLog(`整改第${pInt + 1}段落表格完成`, "info");
                pInt++;
            } 
            await context.sync();
        }

        
        showStatus(`✅ 文档格式调整完成`, 'success');
      }).catch(function (error) {
            console.error("Error: " + error);
            if (error instanceof OfficeExtension.Error) {
                console.log("Debug info: " + JSON.stringify(error.debugInfo));
                showStatus(`❌ 文档格式调整失败: ${JSON.stringify(error.debugInfo)}`, 'error');

            }
        });
}

/**
 * 检查选择都多选框的所有属性
 * @param {Array} tableArrey 
 */
async function selectAllWordByTable(tableArrey) {

  showStatus('正在应用...', 'success');

  await Word.run(async (context) => {

    // 获取当前文档的所有段落
      const paragraphs = context.document.body.paragraphs;
      paragraphs.load("items"); // 先加载 items 列表结构

      await context.sync();

      if (!paragraphs.items || paragraphs.items.length === 0) {
        console.log("文档没有段落");
        return;
      }

      // 2) 为所有段落一次性 load 需要的子属性（font 与 paragraphFormat）
      paragraphs.items.forEach(p => p.load(["font", "paragraphFormat"]));
      await context.sync();

      for(const item of tableArrey){
        let pInt = 0;
        const itemValue = document.getElementById(item).value
        // 4) 遍历检查并在不合格处添加注释
        for (const p of paragraphs.items) {
            addLog(`检查第${pInt + 1}段落开始...`, "info");
            //读取该字段的样式
            // 保护性读取（防止 undefined）
            const font = p.font || {};
            const fontName = font.name || "";
            const fontSize = font.size || 0;
            // 如果 firstLineIndent/lineSpacing 为 undefined，给默认值 0
            const firstLineIndent = (typeof p.firstLineIndent === "number") ? p.firstLineIndent : 0;
            const lineSpacing = (typeof p.lineSpacing === "number") ? p.lineSpacing : 0;

            const issues = [];

            const inTable = (p.tableNestingLevel ?? 0) > 0;

             // 跳过内置标题（Heading1/Heading2/...）
            if (inTable) {
                if(item === 'fontSizeByTable'){ 
                    const fontSizeUpdate = toPoints(itemValue) == null ? parseInt(itemValue) : toPoints(itemValue);
                    if (Math.abs(fontSize - fontSizeUpdate) > 0.5) {
                        addLog(`检查第${pInt + 1}段落字号错误,字号应为 ${itemValue} 磅（当前：${fontSize}`, "error");
                        issues.push(`字号应为 ${itemValue} 磅（当前：${fontSize}）`);
                    }        
                }
                
                if(item === 'fontNameByTable'){
                      if (fontName !== itemValue) {
                          addLog(`检查第${pInt + 1}段落字体错误,字体应为 ${itemValue} （当前：${fontName || "未读到"}`, "error");
                          issues.push(`字体应为 ${itemValue}（当前：${fontName || "未读到"}）`);
                    }
                }

                if(item === 'lineSpacingByTable'){
                      if (Math.abs(lineSpacing - itemValue) > 0) {
                            addLog(`检查第${pInt + 1}段落行间距错误,行间距应为 ${Math.round(itemValue)} 磅（当前：${Math.round(lineSpacing)}`, "error");
                            issues.push(`行间距应约为 ${Math.round(itemValue)} 磅（当前：${Math.round(lineSpacing)})`);
                    }
                }

                if(item === 'indentationByTable'){
                      // 获取不到暂时不支持
                      // 允许一定误差
                      if (Math.abs(firstLineIndent - itemValue) > 0) {
                          addLog(`检查第${pInt + 1}段落缩进错误,缩进应为 ${Math.round(itemValue)} 磅（当前：${Math.round(firstLineIndent)}`, "error");
                          issues.push(`首行缩进应约为 ${Math.round(itemValue)} 磅（当前：${Math.round(firstLineIndent)})`);
                    }
                }

               if (issues.length > 0) {
                  // 用段落的 Range 插入批注（更稳妥）
                  const r = p.getRange();
                  r.insertComment("格式检查不通过：\n" + issues.join("；\n"));
                } 
            };
          addLog(`整改第${pInt + 1}段落标题完成`, "info");
          pInt++;  
        }
      }
      await context.sync();
  }).catch(function (error) {
        console.error("Error: " + error);
        if (error instanceof OfficeExtension.Error) {
            showStatus(`❌ 文档格式调整失败: ${JSON.stringify(error.debugInfo)}`, 'error');
        }
    });
}



// 删除空行和空段落
async function removeEmptyLines() {
            showStatus('正在删除空行...', 'success');
            try {
                await Word.run(async (context) => {
                    const paragraphs = context.document.body.paragraphs;
                    paragraphs.load('items');
                    await context.sync();
                    
                    let emptyLinesRemoved = 0;
                    
                    // 倒序遍历以避免删除时索引变化
                    for (let i = paragraphs.items.length - 1; i >= 0; i--) {
                        const paragraph = paragraphs.items[i];
                        const text = paragraph.text.trim();
                        
                        if (text === '' || text === '\r' || text === '\n' || text === '\r\n' || !text || text.trim().length === 0) {
                            paragraph.delete();
                            emptyLinesRemoved++;
                        }
                    }
                    
                    await context.sync();
                    showStatus(`已删除 ${emptyLinesRemoved} 个空行和空段落`, 'success');
                    
                });
            } catch (error) {
                console.error('删除空行时出错:', error);
                showStatus('删除空行时出错: ' + error.message, 'error');
            }
}

//删除空格
async function removeSpaces() {
    showStatus('正在删除段落中的空格...', 'success');
    try {
        await Word.run(async (context) => {
            const paragraphs = context.document.body.paragraphs;
            paragraphs.load('items');
            await context.sync();

            let spacesRemoved = 0;

            for (let i = 0; i < paragraphs.items.length; i++) {
                const paragraph = paragraphs.items[i];
                const text = paragraph.text;

                if (text.includes(' ')) {
                    // 把所有空格去掉
                    const newText = text.replace(/\s+/g, '');
                    paragraph.insertText(newText, Word.InsertLocation.replace);
                    spacesRemoved++;
                }
            }

            await context.sync();
            showStatus(`已删除 ${spacesRemoved} 个段落中的空格`, 'success');
        });
    } catch (error) {
        console.error('删除空格时出错:', error);
        showStatus('删除空格时出错: ' + error.message, 'error');
    }
}


/**
 * 为选中段落设置孤行控制
 * @param {boolean} enable true = 开启, false = 关闭
 */
async function setWidowControl(enable = true) {
  await Word.run(async (context) => {
    const paras = context.document.getSelection().paragraphs;
    paras.load("items");
    await context.sync();

    const val = enable ? "1" : "0";

    for (const p of paras.items) {
      // 1. 获取段落的 OOXML
      const ooxmlResult = p.getOoxml();
      await context.sync();

      let xml = ooxmlResult.value;

      // 2. 插入/替换 <w:widowControl>
      if (/<w:widowControl\b[^>]*\/>/.test(xml)) {
        // 已有 widowControl 节点 → 替换
        xml = xml.replace(/<w:widowControl\b[^>]*\/>/g, `<w:widowControl w:val="${val}"/>`);
      } else if (/<w:pPr\b[^>]*>/.test(xml)) {
        // 有 pPr，但没 widowControl → 插到 pPr 内
        xml = xml.replace(/(<w:pPr\b[^>]*>)/, `$1<w:widowControl w:val="${val}"/>`);
      } else {
        // 没有 pPr → 插入一个新的 pPr
        xml = xml.replace(/(<w:p\b[^>]*>)/, `$1<w:pPr><w:widowControl w:val="${val}"/></w:pPr>`);
      }

      // 3. 替换回 Word
      p.insertOoxml(xml, Word.InsertLocation.replace);
      await context.sync();
    }

    console.log(`已为 ${paras.items.length} 个段落设置孤行控制 = ${enable}`);
  });
}


// 删除选中段落上的批注
async function deleteCommentsFromSelectedParagraph() {
    await Word.run(async (context) => {
        // 获取当前选中的段落
        const paragraphs = context.document.body.paragraphs;

        paragraphs.load("items");
        await context.sync();

        for(const item of paragraphs){
            
        }

        // 加载所有批注
        const comments = context.document.comments;
        comments.load("items");
        await context.sync();

        // 遍历批注，找到锚定到目标段落的批注并删除
        for (let i = 0; i < comments.items.length; i++) {
            const comment = comments.items[i];

            // comment.reference 是 Range
            comment.reference.load("text");
        }
        await context.sync();

        for (let i = 0; i < comments.items.length; i++) {
            const comment = comments.items[i];
            const refText = comment.reference.text;

            // 简单判断：批注锚定的内容包含在段落文本里
            if (targetParagraph.text.includes(refText)) {
                comment.delete();
            }
        }

        await context.sync();
        console.log("批注删除完成");
    });
}




// 重置表单
function resetForm() {
    document.getElementById("fontSizeByTitle").value = "14";
    document.getElementById("fontNameByTitle").value = "宋体";
    document.getElementById("indentationByTitle").value = "2";
    document.getElementById("lineSpacingByTitle").value = "1.5";
    document.getElementById("provinceSelectByTitle").value = "";

    document.getElementById("fontSizeByTxt").value = "14";
    document.getElementById("fontNameByTxt").value = "宋体";
    document.getElementById("indentationByTxt").value = "2";
    document.getElementById("lineSpacingByTxt").value = "1.5";
    document.getElementById("provinceSelectByTxt").value = "";

    document.getElementById("fontSizeByTable").value = "14";
    document.getElementById("fontNameByTable").value = "宋体";
    document.getElementById("indentationByTable").value = "2";
    document.getElementById("lineSpacingByTable").value = "1.5";
    document.getElementById("provinceSelectByTable").value = "";
}

/**
 * 
 * @returns 获取chebox框的数据
 */
function getSelectedValues() {
  const checkboxes = document.querySelectorAll(".selector");
  const results = {
    title: [],
    txt: [],
    table: []
  };

  checkboxes.forEach(cb => {
    if (cb.checked) {
      const inputId = cb.getAttribute("data-target");
       // 根据 id 名字里的关键字分组
      if (inputId.toLowerCase().includes("title")) {
        results.title.push(inputId);
      } else if (inputId.toLowerCase().includes("txt")) {
        results.txt.push(inputId);
      } else if (inputId.toLowerCase().includes("table")) {
        results.table.push(inputId);
      }
    }
  });

  return results;
}

/**
 * 
 * @returns 单独获取下面功能选项按钮
 */
function getSelectedUtilsValues() {
  const checkboxes = document.querySelectorAll(".selectorByUtils");
  const results = []

  checkboxes.forEach(cb => {
    if (cb.checked) {
      const inputId = cb.getAttribute("data-target");
       // 根据 id 名字里的关键字分组
      results.push(inputId);
    }
  });

  return results;
}


/**
   * 中文字号转磅值
   * @param {string} name 中文字号（如 "四号"）
   * @returns {number|null} 磅值（pt）
   */
function toPoints(name){
    console.log(name)
    return fontSizeMap[name] || null;
}

function addLog(message, type = "info") {
  const logElement = document.getElementById("log");
  const entry = document.createElement("div");
  entry.className = type;
  entry.textContent = `[${new Date().toLocaleTimeString()}] ${message}`;
  logElement.appendChild(entry);

  // 自动滚动到底部
  logElement.scrollTop = logElement.scrollHeight;
}


// 显示状态消息
function showStatus(message, type) {
            const statusElement = document.getElementById('status');
            statusElement.textContent = message;
            statusElement.className = 'status ' + type;
            statusElement.style.display = 'block';

            //同步到日志
            addLog(message,type)
            
            // 5秒后隐藏状态消息
            setTimeout(() => {
                statusElement.style.display = 'none';
            }, 5000);
}


//自定义外部样式
async function formatSelectedText() {
    showStatus('正在应用...', 'success');
        try {
            await Word.run(async (context) => {
                const paragraphs = context.document.body.paragraphs;
                // 载入需要的属性（包括 style 的 name）
                paragraphs.load("items/style/name,items/firstLineIndent,items/isInTable,items/font");
                        
                await context.sync();

                // 为每个段落设置格式
                paragraphs.items.forEach(paragraph => {
                // 跳过表格内的段落
                if (paragraph.isInTable) return;
                // 跳过标题段落（兼容中英文）
                if (paragraph.style && /^(Heading|标题)\s?\d$/i.test(paragraph.style.name)) return;
                // 设置外部自定义样式
                    paragraph.style = "myDivStyle";
                });

                await context.sync();
                showStatus(`✅ 文档格式调整完成`, 'success');
            });
            } catch (error) {
                console.error("❌ 格式设置失败:", error);
                if (error instanceof OfficeExtension.Error) {
                    console.error("调试信息:", JSON.stringify(error.debugInfo));
                }
         }
}



// 扫描文档并添加标记
async function scanDocument() {
            const keywordElements = document.querySelectorAll('.keyword-item');
            const annotationText = document.getElementById('annotation-text').value || '需要检查';
            // const selectedColor = document.querySelector('.color-option.selected').dataset.color;
            // const selectedFeature = document.querySelector('.toggle-btn.active').dataset.feature;
            
            if (keywordElements.length === 0) {
                showStatus('请先添加至少一个关键字', 'error');
                return;
            }
            
            // 提取关键字文本
            const keywords = Array.from(keywordElements).map(el => el.textContent);
            
            showStatus('正在扫描文档...', 'success');
            
            try {
                await Word.run(async (context) => {

                    // 获取当前活动文档
                    var document = context.document;
                
                    // 开启修订模式
                    document.trackRevisions = true;

                    let marksAdded = 0;
                    
                    for (const keyword of keywords) {
                        // 搜索文档中的关键字
                        const searchResults = context.document.body.search(keyword, {
                            matchCase: false,
                            matchWholeWord: false
                        });
                        
                        context.load(searchResults);
                        await context.sync();
                        
                        // 为每个找到的关键字添加标记
                        for (const result of searchResults.items) {
                            try {
                                // 文本高亮
                                // result.font.highlightColor = selectedColor;
                                // result.insertText(" 【批注：这是一个模拟批注】", Word.InsertLocation.after);
                                 result.insertComment("这是一个批注！");
                                 marksAdded++;       
                            } catch (error) {
                                console.warn('添加标记时出错:', error);
                            }
                        }
                    }
                    
                    await context.sync();
                    showStatus(`扫描完成！已添加 ${marksAdded} 个标记`, 'success');
                    
                });
            } catch (error) {
                console.error('Error:', error);
                showStatus('处理文档时出错: ' + error.message, 'error');
            }
}