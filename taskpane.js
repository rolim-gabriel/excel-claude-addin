Office.onReady((info) => {
    if (info.host === Office.HostType.Excel) {
        document.getElementById("solveBtn").onclick = solveWithClaude;
        
        // Load saved API key if exists
        const savedKey = localStorage.getItem('claudeApiKey');
        if (savedKey) {
            document.getElementById('apiKey').value = savedKey;
            document.getElementById('apiSaved').style.display = 'block';
        }
        
        // Save API key when changed
        document.getElementById('apiKey').addEventListener('change', function() {
            const key = this.value.trim();
            if (key) {
                localStorage.setItem('claudeApiKey', key);
                document.getElementById('apiSaved').style.display = 'block';
            }
        });
    }
});

function showStatus(message, type) {
    const statusDiv = document.getElementById('status');
    statusDiv.textContent = message;
    statusDiv.className = 'status ' + type;
    statusDiv.style.display = 'block';
}

function hideStatus() {
    document.getElementById('status').style.display = 'none';
}

async function solveWithClaude() {
    const apiKey = document.getElementById('apiKey').value.trim();
    
    if (!apiKey) {
        showStatus('Please enter your Claude API key first', 'error');
        return;
    }
    
    const btn = document.getElementById('solveBtn');
    btn.disabled = true;
    btn.textContent = 'Thinking...';
    hideStatus();
    
    try {
        await Excel.run(async (context) => {
            // Get the selected range
            const range = context.workbook.getSelectedRange();
            range.load("address, values");
            await context.sync();
            
            const cellAddress = range.address;
            const question = range.values[0][0];
            
            if (!question || question === '') {
                showStatus('Please select a cell with a question first', 'error');
                return;
            }
            
            showStatus('Asking Claude...', 'info');
            
            // Call Claude API
            const response = await callClaudeAPI(apiKey, question, cellAddress);
            
            if (response.error) {
                showStatus('Error: ' + response.error, 'error');
                return;
            }
            
            // Parse Claude's response and write formulas
            await writeFormulasToExcel(context, response.formulas);
            
            showStatus('✓ Done! Formulas written to Excel', 'success');
        });
        
    } catch (error) {
        console.error('Error:', error);
        showStatus('Error: ' + error.message, 'error');
    } finally {
        btn.disabled = false;
        btn.textContent = 'Solve with Claude';
    }
}

async function callClaudeAPI(apiKey, question, cellAddress) {
    const prompt = `You are helping solve an Excel problem. The user has selected a cell with this question:

"${question}"

The selected cell is at: ${cellAddress}

Please analyze this question and return ONLY a valid JSON array with this exact format:
[
  {
    "cell": "B2",
    "formula": "=A2*1.2",
    "label": "Price with 20% markup"
  },
  {
    "cell": "B3",
    "formula": "=SUM(A1:A10)",
    "label": "Total sum"
  }
]

CRITICAL RULES:
1. Return ONLY the JSON array, no other text
2. Use Excel formula syntax (formulas must start with =)
3. Use cell references like A1, B2, etc.
4. The "cell" field is where to write the formula
5. Put formulas near the question cell (within 5 rows/columns)
6. Generate 1-10 formulas depending on complexity
7. No markdown, no backticks, no explanations - JUST the JSON array

Example if question is "Calculate 15% tax on column A":
[
  {"cell": "B1", "formula": "=A1*0.15", "label": "Tax amount"},
  {"cell": "C1", "formula": "=A1+B1", "label": "Total with tax"}
]`;

    try {
        const response = await fetch('https://api.anthropic.com/v1/messages', {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json',
                'x-api-key': apiKey,
                'anthropic-version': '2023-06-01'
            },
            body: JSON.stringify({
                model: 'claude-sonnet-4-20250514',
                max_tokens: 2000,
                messages: [{
                    role: 'user',
                    content: prompt
                }]
            })
        });
        
        if (!response.ok) {
            const errorData = await response.json();
            return { error: errorData.error?.message || 'API request failed' };
        }
        
        const data = await response.json();
        const rawContent = data.content[0].text;
        
        // Extract JSON from response (handle potential markdown wrapping)
        let jsonText = rawContent.trim();
        
        // Remove markdown code blocks if present
        if (jsonText.startsWith('```')) {
            jsonText = jsonText.replace(/```json\n?/g, '').replace(/```\n?/g, '');
        }
        
        // Parse the JSON
        const formulas = JSON.parse(jsonText);
        
        if (!Array.isArray(formulas)) {
            return { error: 'Claude did not return a valid formula array' };
        }
        
        return { formulas: formulas };
        
    } catch (error) {
        return { error: error.message };
    }
}

async function writeFormulasToExcel(context, formulas) {
    for (const item of formulas) {
        try {
            const targetRange = context.workbook.worksheets.getActiveWorksheet().getRange(item.cell);
            
            // Write the formula
            targetRange.formulas = [[item.formula]];
            
            // Optional: Add a comment with the label
            if (item.label) {
                const comment = targetRange.getComment();
                comment.content = item.label;
            }
            
        } catch (error) {
            console.error(`Error writing to ${item.cell}:`, error);
        }
    }
    
    await context.sync();
}
