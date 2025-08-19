// Crossword Game Application
class CrosswordGame {
    constructor() {
        // Game data
        this.crosswordData = {
            answers: {
                1: { word: "PASSWORD", direction: "down", startRow: 1, startCol: 4, length: 8 },
                2: { word: "FIREWALL", direction: "down", startRow: 5, startCol: 8, length: 8 },
                3: { word: "VIRUS", direction: "across", startRow: 4, startCol: 0, length: 5 },
                4: { word: "DATA", direction: "down", startRow: 0, startCol: 5, length: 4 },
                5: { word: "PHISHING", direction: "down", startRow: 7, startCol: 6, length: 8 },
                6: { word: "ENCRYPT", direction: "across", startRow: 7, startCol: 1, length: 7 },
                7: { word: "PATCH", direction: "across", startRow: 2, startCol: 3, length: 5 },
                8: { word: "VPN", direction: "down", startRow: 1, startCol: 3, length: 3 },
                9: { word: "SPAM", direction: "across", startRow: 10, startCol: 6, length: 4 },
                
                
            }
        };

        this.crosswordData.grid =
            [
                [0, 0, 0, 0, 0, 4, 0, 0, 0, 0, 0],
                [0, 0, 0, 8, 1, 4, 0, 0, 0, 0, 0],
                [0, 0, 0, 7, 7, 7, 7, 7, 0, 0, 0],
                [0, 0, 0, 8, 1, 4, 0, 0, 0, 0, 0],
                [3, 3, 3, 3, 3, 0, 0, 0, 0, 0, 0],
                [0, 0, 0, 0, 1, 0, 0, 0, 2, 0, 0],
                [0, 0, 0, 0, 1, 0, 0, 0, 2, 0, 0],
                [0, 6, 6, 6, 1, 6, 5, 6, 2, 0, 0],
                [0, 0, 0, 0, 1, 0, 5, 0, 2, 0, 0],
                [0, 0, 0, 0, 0, 0, 5, 0, 2, 0, 0],
                [0, 0, 0, 0, 0, 0, 9, 9, 9, 9, 0],
                [0, 0, 0, 0, 0, 0, 5, 0, 2, 0, 0],
                [0, 0, 0, 0, 0, 0, 5, 0, 2, 0, 0],
                [0, 0, 0, 0, 0, 0, 5, 0, 0, 0, 0],
                [0, 0, 0, 0, 0, 0, 5, 0, 0, 0, 0]

            ];

        // Game state
        this.currentSection = 1;
        this.userName = '';
        this.userEmail = '';
        this.startTime = null;
        this.endTime = null;
        this.timerInterval = null;
        this.isPaused = false;
        this.currentAnswers = {};
        this.activeCell = null;

        // SharePoint configuration - Update these values
        this.sharePointConfig = {
            siteUrl: 'https://experiontechnologies.sharepoint.com/sites/SECCON2025',
            listName: 'SECCON2025'
        };

        this.init();
    }

    init() {
        this.setupEventListeners();
        this.showSection(1);
        this.tryGetUserFromSharePoint();
    }

    setupEventListeners() {
        // User form submission
        document.getElementById('userForm').addEventListener('submit', (e) => {
            e.preventDefault();
            this.startGame();
        });

        // Control buttons
        document.getElementById('resetBtn').addEventListener('click', () => this.resetGame());
        document.getElementById('submitBtn').addEventListener('click', () => this.showSubmitModal());
        document.getElementById('playAgainBtn').addEventListener('click', () => this.playAgain());

        // Modal buttons
        document.getElementById('cancelSubmit').addEventListener('click', () => this.hideSubmitModal());
        document.getElementById('confirmSubmit').addEventListener('click', () => this.submitGame());

        // Clues tab switching
        document.querySelectorAll('.clues-tab').forEach(tab => {
            tab.addEventListener('click', (e) => {
                const direction = e.target.closest('.clues-tab').dataset.direction;
                this.switchCluesTab(direction);
            });
        });

        // Expand/collapse button
        document.getElementById('expandClues').addEventListener('click', () => {
            this.toggleCluesExpansion();
        });

        // Clue click handlers
        document.addEventListener('click', (e) => {
            if (e.target.classList.contains('clue')) {
                const number = parseInt(e.target.dataset.number);
                const direction = e.target.dataset.direction;
                this.highlightWord(number, direction);
            }
        });

        // Keyboard navigation
        document.addEventListener('keydown', (e) => {
            if (this.currentSection === 2) {
                this.handleKeyPress(e);
            }
        });
    }

    async tryGetUserFromSharePoint() {
        try {
            // Try to get current user from SharePoint
            const response = await fetch(`${this.sharePointConfig.siteUrl}/_api/web/currentuser`, {
                method: 'GET',
                headers: {
                    'Accept': 'application/json;odata=verbose'
                }
            });

            if (response.ok) {
                const data = await response.json();
                if (data.d && data.d.Email) {
                    document.getElementById('userEmail').value = data.d.Email;
                    if (data.d.Title) {
                        document.getElementById('userName').value = data.d.Title;
                    }
                }
            }
        } catch (error) {
            console.log('Could not retrieve user from SharePoint:', error);
        }
    }

    startGame() {
        this.userName = document.getElementById('userName').value.trim();
        this.userEmail = document.getElementById('userEmail').value.trim();

        if (!this.userEmail) {
            alert('Please enter your email address');
            return;
        }

        // Enable scrolling for game section
        document.body.classList.add('game-active');

        this.showSection(2);
        this.generateCrosswordGrid();
        this.startTimer();
    }

    showSection(sectionNumber) {
        // Hide all sections
        document.querySelectorAll('.section').forEach(section => {
            section.classList.remove('active');
        });

        // Show target section
        const targetSection = document.getElementById(this.getSectionId(sectionNumber));
        if (targetSection) {
            targetSection.classList.add('active');
            this.currentSection = sectionNumber;
            

            // Manage scrolling based on section
            if (sectionNumber === 2) {
                document.body.classList.add('game-active');
            } else {
                document.body.classList.remove('game-active');
            }
        }
    }

    switchCluesTab(direction) {
        // Update tab appearance
        document.querySelectorAll('.clues-tab').forEach(tab => {
            tab.classList.remove('active');
        });
        document.querySelector(`[data-direction="${direction}"]`).classList.add('active');

        // Update content visibility
        document.querySelectorAll('.clues-section').forEach(section => {
            section.classList.remove('active');
        });

        const targetSection = direction === 'across' ? 'acrossSection' : 'downSection';
        document.getElementById(targetSection).classList.add('active');
    }

    toggleCluesExpansion() {
        const content = document.querySelector('.clues-content');
        const button = document.getElementById('expandClues');
        const crossword = document.querySelector('.crossword-area');

        content.classList.toggle('collapsed');
        crossword.classList.toggle('collapsed');

        const isCollapsedcontent = content.classList.contains('collapsed');
        const isCollapsedcrossword = content.classList.contains('collapsed');
        button.innerHTML = `
        <span class="expand-icon">
            ${isCollapsedcontent
                        ? `<svg width="16" height="16" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M4 19H20V21H4V19ZM4 3H20V5H4V3ZM4 11H20V13H4V11Z" fill="currentColor"/>
                </svg>`
                        : `<svg width="16" height="16" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M12 4.5C7 4.5 2.73 8.11 1 12C2.73 15.89 7 19.5 12 19.5C17 19.5 21.27 15.89 23 12C21.27 8.11 17 4.5 12 4.5ZM12 17C9.24 17 7 14.76 7 12C7 9.24 9.24 7 12 7C14.76 7 17 9.24 17 12C17 14.76 14.76 17 12 17Z" fill="currentColor"/>
                <circle cx="12" cy="12" r="2" fill="white"/>
                </svg>`}
        </span>`;
        button.title = isCollapsedcontent && isCollapsedcrossword ? 'Expand Clues' : 'Collapse Clues';

    }

    getSectionId(number) {
        switch (number) {
            case 1: return 'userSection';
            case 2: return 'gameSection';
            case 3: return 'thankYouSection';
            default: return 'userSection';
        }
    }

    generateCrosswordGrid() {
        const grid = document.getElementById('crosswordGrid');
        grid.innerHTML = '';

        for (let row = 0; row < 15; row++) {
            for (let col = 0; col < 11; col++) {
                const cellValue = this.crosswordData.grid[row][col];

                const wrapper = document.createElement('div');
                wrapper.className = 'grid-cell-wrapper';
                wrapper.style.position = "relative";

                grid.style.gridTemplateColumns = 'repeat(11, 30px)';
                grid.style.gridTemplateRows = 'repeat(15, 30px)';
                const cell = document.createElement('input');
                cell.type = 'text';
                cell.maxLength = 1;
                cell.className = 'grid-cell';
                cell.dataset.row = row;
                cell.dataset.col = col;

                if (cellValue !== 0) {
                    cell.classList.add('active');
                    cell.addEventListener('input', (e) => this.handleCellInput(e));
                    cell.addEventListener('focus', (e) => this.handleCellFocus(e));

                    // ✅ Append number span to wrapper, not input
                    if (this.isStartOfWord(row, col, cellValue)) {
                        const numberSpan = document.createElement('span');
                        numberSpan.className = 'cell-number';
                        numberSpan.textContent = cellValue;
                        wrapper.appendChild(numberSpan);
                        const result = wrapper.appendChild(numberSpan);
                        console.log("Appended:", result === numberSpan ? "Success" : "Failed", result);
                    }
                } else {
                    cell.disabled = true;
                    cell.classList.add('inactive');
                }

                wrapper.appendChild(cell);
                grid.appendChild(wrapper);
            }
        }

    }

    isStartOfWord(row, col, number) {
        return Object.values(this.crosswordData.answers).some(answer =>
            answer.startRow === row && answer.startCol === col &&
            parseInt(Object.keys(this.crosswordData.answers).find(key =>
                this.crosswordData.answers[key] === answer
            )) === number
        );
    }

    handleCellInput(e) {
        const cell = e.target;
        const value = e.target.value.toUpperCase();

        if (value && /[A-Z]/.test(value)) {
            cell.value = value;
            this.updateAnswers();
            this.updateProgress();
            this.moveToNextCell(cell);
        } else {
            cell.value = '';
        }
    }

    handleCellFocus(e) {
        this.activeCell = e.target;
        this.highlightCurrentWord(e.target);
    }

    handleKeyPress(e) {
        if (!this.activeCell) return;

        const row = parseInt(this.activeCell.dataset.row);
        const col = parseInt(this.activeCell.dataset.col);

        switch (e.key) {
            case 'ArrowUp':
                e.preventDefault();
                this.moveCell(row - 1, col);
                break;
            case 'ArrowDown':
                e.preventDefault();
                this.moveCell(row + 1, col);
                break;
            case 'ArrowLeft':
                e.preventDefault();
                this.moveCell(row, col - 1);
                break;
            case 'ArrowRight':
                e.preventDefault();
                this.moveCell(row, col + 1);
                break;
            case 'Backspace':
                if (!this.activeCell.value) {
                    this.moveToPreviousCell(this.activeCell);
                }
                break;
        }
    }

    moveCell(row, col) {
        if (row >= 0 && row < 15 && col >= 0 && col < 11) {
            const targetCell = document.querySelector(`[data-row="${row}"][data-col="${col}"]`);
            if (targetCell && targetCell.classList.contains('active')) {
                targetCell.focus();
            }
        }
    }

    moveToNextCell(currentCell) {
        const row = parseInt(currentCell.dataset.row);
        const col = parseInt(currentCell.dataset.col);

        // Try right first, then down
        this.moveCell(row, col + 1) || this.moveCell(row + 1, col);
    }

    moveToPreviousCell(currentCell) {
        const row = parseInt(currentCell.dataset.row);
        const col = parseInt(currentCell.dataset.col);

        // Try left first, then up
        const leftCell = document.querySelector(`[data-row="${row}"][data-col="${col - 1}"]`);
        if (leftCell && leftCell.classList.contains('active')) {
            leftCell.focus();
            leftCell.value = '';
        } else {
            const upCell = document.querySelector(`[data-row="${row - 1}"][data-col="${col}"]`);
            if (upCell && upCell.classList.contains('active')) {
                upCell.focus();
                upCell.value = '';
            }
        }
    }

    highlightCurrentWord(cell) {
        const row = parseInt(cell.dataset.row);
        const col = parseInt(cell.dataset.col);

        // Find which word this cell belongs to and determine the direction
        let foundDirection = null;
        let foundNumber = null;

        Object.entries(this.crosswordData.answers).forEach(([number, answer]) => {
            if (this.isCellInWord(row, col, answer)) {
                foundDirection = answer.direction;
                foundNumber = number;

                // Auto-switch to the correct tab
                this.switchCluesTab(foundDirection);

                // Clear all clue highlights
                document.querySelectorAll('.clue').forEach(clue => clue.classList.remove('active'));

                // Highlight the specific clue
                const clue = document.querySelector(`[data-number="${number}"][data-direction="${foundDirection}"]`);
                if (clue) {
                    clue.classList.add('active');

                    // Scroll the clue into view within the clues container
                    clue.scrollIntoView({
                        behavior: 'smooth',
                        block: 'nearest'
                    });
                }
            }
        });
    }

    highlightWord(number, direction) {
        const answer = this.crosswordData.answers[number];
        if (!answer) return;

        // Switch to the correct tab
        this.switchCluesTab(direction);

        // Clear previous highlights
        document.querySelectorAll('.clue').forEach(clue => clue.classList.remove('active'));

        // Highlight the clicked clue
        const clue = document.querySelector(`[data-number="${number}"][data-direction="${direction}"]`);
        if (clue) {
            clue.classList.add('active');
        }

        // Focus on the first cell of the word
        const firstCell = document.querySelector(`[data-row="${answer.startRow}"][data-col="${answer.startCol}"]`);
        if (firstCell) {
            firstCell.focus();
        }
    }

    isCellInWord(row, col, answer) {
        const { startRow, startCol, length, direction } = answer;

        if (direction === 'across') {
            return row === startRow && col >= startCol && col < startCol + length;
        } else {
            return col === startCol && row >= startRow && row < startRow + length;
        }
    }

    updateAnswers() {
        Object.entries(this.crosswordData.answers).forEach(([number, answer]) => {
            const { startRow, startCol, length, direction, word } = answer;
            let currentWord = '';

            for (let i = 0; i < length; i++) {
                let cellRow = startRow;
                let cellCol = startCol;

                if (direction === 'across') {
                    cellCol += i;
                } else {
                    cellRow += i;
                }

                const cell = document.querySelector(`[data-row="${cellRow}"][data-col="${cellCol}"]`);
                if (cell) {
                    currentWord += cell.value || ' ';
                }
            }

            this.currentAnswers[number] = currentWord.trim();
        });
    }

    updateProgress() {
        let filledCells = 0;
        let totalCells = 0;
        let correctAnswers = 0;

        // Count filled cells and correct answers
        document.querySelectorAll('.grid-cell.active').forEach(cell => {
            totalCells++;
            if (cell.value) {
                filledCells++;
            }
        });

        // Check correct answers
        Object.entries(this.crosswordData.answers).forEach(([number, answer]) => {
            if (this.currentAnswers[number] &&
                this.currentAnswers[number].replace(/\s/g, '') === answer.word) {
                correctAnswers++;
            }
        });

        const progressPercentage = Math.round((filledCells / totalCells) * 100);

        document.getElementById('progressFill').style.width = progressPercentage + '%';
        document.getElementById('progressText').textContent = progressPercentage + '% Complete';

        // Store current stats
        this.currentStats = {
            progressPercentage,
            correctAnswers,
            totalAnswers: Object.keys(this.crosswordData.answers).length,
            filledCells,
            totalCells
        };
    }

    startTimer() {
        this.startTime = new Date();
        this.timerInterval = setInterval(() => {
            if (!this.isPaused) {
                this.updateTimerDisplay();
            }
        }, 1000);
    }

    stopTimer() {
        this.endTime = new Date();
        if (this.timerInterval) {
            clearInterval(this.timerInterval);
        }
    }

    pauseTimer() {
        this.isPaused = true;
    }

    resumeTimer() {
        this.isPaused = false;
    }

    updateTimerDisplay() {
        if (!this.startTime) return;

        const now = new Date();
        const elapsed = Math.floor((now - this.startTime) / 1000);
        const minutes = Math.floor(elapsed / 60);
        const seconds = elapsed % 60;

        document.getElementById('timerDisplay').textContent =
            `${minutes.toString().padStart(2, '0')}:${seconds.toString().padStart(2, '0')}`;
    }

    getTimeTaken() {
        if (!this.startTime || !this.endTime) return 0;
        return Math.floor((this.endTime - this.startTime) / 1000);
    }

    resetGame() {
        if (confirm('Are you sure you want to reset the crossword? All progress will be lost.')) {
            document.querySelectorAll('.grid-cell.active').forEach(cell => {
                cell.value = '';
                cell.classList.remove('filled', 'correct', 'incorrect');
            });

            this.currentAnswers = {};
            this.updateProgress();

            // Reset timer
            this.stopTimer();
            this.startTimer();
        }
    }

    showSubmitModal() {
        this.pauseTimer();
        document.getElementById('submitModal').classList.add('active');
    }

    hideSubmitModal() {
        this.resumeTimer();
        document.getElementById('submitModal').classList.remove('active');
    }

    async submitGame() {
        this.hideSubmitModal();
        this.stopTimer();

        // Calculate final stats
        this.updateAnswers();
        this.updateProgress();

        const submissionData = {
            Name: this.userName || 'Anonymous',
            Email: this.userEmail,
            TimeTaken: this.getTimeTaken(),
            SubmissionTime: new Date().toISOString(),
            CompletionPercentage: this.currentStats.progressPercentage,
            CorrectAnswers: this.currentStats.correctAnswers,
            TotalAnswers: this.currentStats.totalAnswers,
            UserAnswers: JSON.stringify(this.currentAnswers)
        };

        console.log("submit",submissionData)

        try {
            await this.submitToSharePoint(submissionData);
            this.showThankYouPage(submissionData);
        } catch (error) {
            console.error('Submission failed:', error);
            alert('There was an error submitting your crossword. Please try again.');
            this.resumeTimer();
        }
    }

    async submitToSharePoint(data) {
        try {
            // Get form digest for SharePoint
            const digestResponse = await fetch(`${this.sharePointConfig.siteUrl}/_api/contextinfo`, {
                method: 'POST',
                headers: {
                    'Accept': 'application/json;odata=verbose',
                    'Content-Type': 'application/json;odata=verbose'
                }
            });

            const digestData = await digestResponse.json();
            const formDigest = digestData.d.GetContextWebInformation.FormDigestValue;

            // Submit data to SharePoint list
            const submitResponse = await fetch(
                `${this.sharePointConfig.siteUrl}/_api/web/lists/getbytitle('${this.sharePointConfig.listName}')/items`,
                {
                    method: 'POST',
                    headers: {
                        'Accept': 'application/json;odata=verbose',
                        'Content-Type': 'application/json;odata=verbose',
                        'X-RequestDigest': formDigest
                    },
                    body: JSON.stringify({
                        '__metadata': { 'type': 'SP.Data.SECCON2025ListItem' },
                        'Title': data.Email,
                        'Name': data.Name,
                        'Email': data.Email,
                        'TimeTaken': data.TimeTaken,
                        'SubmissionTime': data.SubmissionTime,
                        'CompletionPercentage': data.CompletionPercentage,
                        'CorrectAnswers': data.CorrectAnswers,
                        'TotalAnswers': data.TotalAnswers,
                        'UserAnswers': data.UserAnswers
                    })
                }
            );

            if (!submitResponse.ok) {
                throw new Error('Failed to submit to SharePoint');
            }

            return await submitResponse.json();
        } catch (error) {
            // Fallback: log to console for development
            console.log('Crossword Submission Data:', data);
            console.error('SharePoint submission failed:', error);

            // For development/testing, we'll still show success
            // In production, you might want to handle this differently
            return data;
        }
    }

    showThankYouPage(data) {
        const statsContainer = document.getElementById('completionStats');
        const timeTaken = data.TimeTaken;
        const minutes = Math.floor(timeTaken / 60);
        const seconds = timeTaken % 60;

        statsContainer.innerHTML = `
            <div><strong>Name:</strong> ${data.Name}</div>
            <div><strong>Email:</strong> ${data.Email}</div>
            <div><strong>Time Taken:</strong> ${minutes}m ${seconds}s</div>
            <div><strong>Completion:</strong> ${data.CompletionPercentage}%</div>
            <div><strong>Correct Answers:</strong> ${data.CorrectAnswers}/${data.TotalAnswers}</div>
            <div><strong>Submitted:</strong> ${new Date(data.SubmissionTime).toLocaleString()}</div>
        `;

        this.showSection(3);
    }

    playAgain() {
        // Reset all game state
        this.currentAnswers = {};
        this.activeCell = null;
        this.startTime = null;
        this.endTime = null;
        this.isPaused = false;

        if (this.timerInterval) {
            clearInterval(this.timerInterval);
        }

        // Clear form
        document.getElementById('userName').value = '';
        document.getElementById('userEmail').value = '';

        // Reset scrolling
        document.body.classList.remove('game-active');

        // Show first section
        this.showSection(1);

        // Try to get user info again
        this.tryGetUserFromSharePoint();
    }
}

// Initialize the game when DOM is loaded
document.addEventListener('DOMContentLoaded', () => {
    new CrosswordGame();
});

// Additional utility functions for SharePoint integration
function updateSharePointConfig(siteUrl, listName) {
    if (window.crosswordGame) {
        window.crosswordGame.sharePointConfig = {
            siteUrl: siteUrl,
            listName: listName
        };
    }
}

// Export for global access if needed
window.CrosswordGame = CrosswordGame;