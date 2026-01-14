/**
 * Poll UI Components Module
 * SharePoint On-Premises 2019 / Subscription Edition Compatible
 * 
 * This module provides reusable UI components for the Poll solution.
 * Uses plain JavaScript DOM manipulation with Tailwind CSS classes.
 * 
 * @version 1.0.0
 * @license MIT
 */

var SPPoll = SPPoll || {};

(function(namespace) {
    'use strict';

    /**
     * UI Components Factory
     * Creates and manages all visual components for the poll
     */
    namespace.Components = (function() {

        /**
         * Create the poll header component
         * @param {Object} options - Header options
         * @returns {HTMLElement} Header element
         */
        function createHeader(options) {
            options = options || {};
            var isRTL = namespace.isRTL();
            var direction = namespace.getDirection();

            var header = document.createElement('div');
            header.className = 'sp-poll-header flex items-center justify-between p-4 border-b border-gray-200 bg-white rounded-t-lg';
            header.setAttribute('dir', direction);

            // Title section
            var titleSection = document.createElement('div');
            titleSection.className = 'flex items-center gap-2';

            // Poll icon
            var icon = document.createElement('span');
            icon.className = 'text-2xl';
            icon.innerHTML = '📊';
            titleSection.appendChild(icon);

            // Title text
            var title = document.createElement('h2');
            title.className = 'text-xl font-bold text-gray-800 m-0';
            title.textContent = namespace.getText(namespace.TextConfig.webPartTitle);
            titleSection.appendChild(title);

            header.appendChild(titleSection);

            // Language toggle button (if enabled)
            if (options.showLanguageToggle !== false) {
                var langToggle = document.createElement('button');
                langToggle.className = 'sp-lang-toggle px-3 py-1 text-sm font-medium rounded-md ' +
                    'bg-gray-100 hover:bg-gray-200 text-gray-700 transition-colors duration-200 ' +
                    'focus:outline-none focus:ring-2 focus:ring-blue-500';
                langToggle.textContent = isRTL ? 'English' : 'العربية';
                langToggle.setAttribute('type', 'button');
                langToggle.setAttribute('aria-label', 'Toggle language');
                langToggle.onclick = function() {
                    namespace.toggleLanguage();
                };
                header.appendChild(langToggle);
            }

            return header;
        }

        /**
         * Create the loading spinner component
         * @returns {HTMLElement} Loader element
         */
        function createLoader() {
            var isRTL = namespace.isRTL();
            var direction = namespace.getDirection();

            var loader = document.createElement('div');
            loader.className = 'sp-poll-loader flex flex-col items-center justify-center p-8';
            loader.setAttribute('dir', direction);

            // Spinner animation
            var spinner = document.createElement('div');
            spinner.className = 'animate-spin rounded-full h-12 w-12 border-4 border-gray-200 border-t-blue-600 mb-4';
            loader.appendChild(spinner);

            // Loading text
            var text = document.createElement('p');
            text.className = 'text-gray-600 text-sm';
            text.textContent = namespace.getText(namespace.TextConfig.loadingMessage);
            loader.appendChild(text);

            return loader;
        }

        /**
         * Create shimmer loader (skeleton loading effect)
         * @returns {HTMLElement} Shimmer loader element
         */
        function createShimmerLoader() {
            var shimmer = document.createElement('div');
            shimmer.className = 'sp-shimmer-loader p-4 space-y-4';

            // Question shimmer
            var questionShimmer = document.createElement('div');
            questionShimmer.className = 'animate-pulse bg-gray-200 h-6 w-3/4 rounded';
            shimmer.appendChild(questionShimmer);

            // Options shimmer
            for (var i = 0; i < 4; i++) {
                var optionShimmer = document.createElement('div');
                optionShimmer.className = 'flex items-center gap-3 mt-3';

                var radio = document.createElement('div');
                radio.className = 'animate-pulse bg-gray-200 h-5 w-5 rounded-full';
                optionShimmer.appendChild(radio);

                var label = document.createElement('div');
                label.className = 'animate-pulse bg-gray-200 h-4 rounded';
                label.style.width = (60 + Math.random() * 30) + '%';
                optionShimmer.appendChild(label);

                shimmer.appendChild(optionShimmer);
            }

            // Button shimmer
            var buttonShimmer = document.createElement('div');
            buttonShimmer.className = 'animate-pulse bg-gray-200 h-10 w-24 rounded mt-4';
            shimmer.appendChild(buttonShimmer);

            return shimmer;
        }

        /**
         * Create the "no questions" message component
         * @returns {HTMLElement} No questions message element
         */
        function createNoQuestionsMessage() {
            var isRTL = namespace.isRTL();
            var direction = namespace.getDirection();

            var container = document.createElement('div');
            container.className = 'sp-no-questions flex flex-col items-center justify-center p-8 text-center';
            container.setAttribute('dir', direction);

            // Icon
            var icon = document.createElement('span');
            icon.className = 'text-5xl mb-4 opacity-50';
            icon.innerHTML = '📭';
            container.appendChild(icon);

            // Message
            var message = document.createElement('p');
            message.className = 'text-gray-500 text-lg';
            message.textContent = namespace.getText(namespace.TextConfig.noQuestionsMessage);
            container.appendChild(message);

            return container;
        }

        /**
         * Create a poll question component with options
         * @param {Object} question - Question data object
         * @param {Function} onSubmit - Callback when vote is submitted
         * @returns {HTMLElement} Question element
         */
        function createQuestionForm(question, onSubmit) {
            var isRTL = namespace.isRTL();
            var direction = namespace.getDirection();

            var form = document.createElement('div');
            form.className = 'sp-poll-question p-4';
            form.setAttribute('dir', direction);
            form.setAttribute('data-question-id', question.id);

            // Question text
            var questionText = document.createElement('h3');
            questionText.className = 'text-lg font-semibold text-gray-800 mb-4 ' + (isRTL ? 'text-right' : 'text-left');
            questionText.textContent = question.question;
            form.appendChild(questionText);

            // Options container
            var optionsContainer = document.createElement('div');
            optionsContainer.className = 'space-y-3 mb-4';

            // Create radio options
            question.options.forEach(function(option, index) {
                if (!option) return;

                var optionWrapper = document.createElement('label');
                optionWrapper.className = 'sp-poll-option flex items-center gap-3 p-3 rounded-lg border border-gray-200 ' +
                    'cursor-pointer transition-all duration-200 hover:bg-blue-50 hover:border-blue-300 ' +
                    (isRTL ? 'flex-row-reverse' : '');

                // Radio input
                var radio = document.createElement('input');
                radio.type = 'radio';
                radio.name = 'poll-option-' + question.id;
                radio.value = option.key;
                radio.className = 'w-5 h-5 text-blue-600 border-gray-300 focus:ring-blue-500';
                radio.setAttribute('data-option-key', option.key);

                // Option text
                var optionText = document.createElement('span');
                optionText.className = 'text-gray-700 flex-1 ' + (isRTL ? 'text-right' : 'text-left');
                optionText.textContent = option.text;

                optionWrapper.appendChild(radio);
                optionWrapper.appendChild(optionText);
                optionsContainer.appendChild(optionWrapper);

                // Handle selection change
                radio.onchange = function() {
                    // Update visual state for all options
                    var allOptions = optionsContainer.querySelectorAll('.sp-poll-option');
                    allOptions.forEach(function(opt) {
                        opt.classList.remove('bg-blue-50', 'border-blue-500');
                        opt.classList.add('border-gray-200');
                    });
                    optionWrapper.classList.remove('border-gray-200');
                    optionWrapper.classList.add('bg-blue-50', 'border-blue-500');
                };
            });

            form.appendChild(optionsContainer);

            // Error message container (hidden by default)
            var errorContainer = document.createElement('div');
            errorContainer.className = 'sp-error-message hidden text-red-600 text-sm mb-3 ' + (isRTL ? 'text-right' : 'text-left');
            form.appendChild(errorContainer);

            // Submit button
            var submitBtn = document.createElement('button');
            submitBtn.type = 'button';
            submitBtn.className = 'sp-submit-btn w-full sm:w-auto px-6 py-2.5 bg-blue-600 text-white font-medium ' +
                'rounded-lg hover:bg-blue-700 focus:outline-none focus:ring-2 focus:ring-blue-500 focus:ring-offset-2 ' +
                'transition-colors duration-200 disabled:opacity-50 disabled:cursor-not-allowed';
            submitBtn.textContent = namespace.getText(namespace.TextConfig.submitButtonText);

            submitBtn.onclick = function() {
                var selectedRadio = form.querySelector('input[type="radio"]:checked');
                
                if (!selectedRadio) {
                    // Show error message
                    errorContainer.textContent = namespace.getText(namespace.TextConfig.selectOptionMessage);
                    errorContainer.classList.remove('hidden');
                    return;
                }

                // Hide error message
                errorContainer.classList.add('hidden');

                // Disable button and show loading state
                submitBtn.disabled = true;
                submitBtn.innerHTML = '<span class="inline-block animate-spin mr-2">⏳</span>' +
                    namespace.getText(namespace.TextConfig.submitButtonText);

                // Call submit callback
                if (typeof onSubmit === 'function') {
                    onSubmit(question.id, selectedRadio.value);
                }
            };

            form.appendChild(submitBtn);

            return form;
        }

        /**
         * Create poll results component with bar chart
         * @param {Object} question - Question data with answers
         * @returns {HTMLElement} Results element
         */
        function createResultsView(question) {
            var isRTL = namespace.isRTL();
            var direction = namespace.getDirection();
            var answer = question.answer;
            var totalVotes = answer.totalVotes || answer.allAnswers.reduce(function(a, b) { return a + b; }, 0);

            var container = document.createElement('div');
            container.className = 'sp-poll-results p-4';
            container.setAttribute('dir', direction);

            // Results title
            var resultsTitle = document.createElement('div');
            resultsTitle.className = 'text-sm font-medium text-blue-600 mb-2 ' + (isRTL ? 'text-right' : 'text-left');
            resultsTitle.textContent = namespace.getText(namespace.TextConfig.resultsTitle);
            container.appendChild(resultsTitle);

            // Question text
            var questionText = document.createElement('h3');
            questionText.className = 'text-lg font-semibold text-gray-800 mb-4 ' + (isRTL ? 'text-right' : 'text-left');
            questionText.textContent = question.question;
            container.appendChild(questionText);

            // Results bars
            var resultsContainer = document.createElement('div');
            resultsContainer.className = 'space-y-3 mb-4';

            var colors = namespace.ThemeConfig.chartColors;

            question.options.forEach(function(option, index) {
                if (!option) return;

                var votes = answer.allAnswers[index] || 0;
                var percentage = totalVotes > 0 ? Math.round((votes / totalVotes) * 100) : 0;

                var optionResult = document.createElement('div');
                optionResult.className = 'sp-result-item';

                // Option label row
                var labelRow = document.createElement('div');
                labelRow.className = 'flex justify-between items-center mb-1 ' + (isRTL ? 'flex-row-reverse' : '');

                var optionLabel = document.createElement('span');
                optionLabel.className = 'text-gray-700 text-sm font-medium';
                optionLabel.textContent = option.text;

                var voteInfo = document.createElement('span');
                voteInfo.className = 'text-gray-500 text-sm';
                voteInfo.textContent = votes + ' ' + namespace.getText(namespace.TextConfig.votesLabel) + ' (' + percentage + '%)';

                labelRow.appendChild(optionLabel);
                labelRow.appendChild(voteInfo);
                optionResult.appendChild(labelRow);

                // Progress bar
                var progressContainer = document.createElement('div');
                progressContainer.className = 'w-full bg-gray-200 rounded-full h-3 overflow-hidden';

                var progressBar = document.createElement('div');
                progressBar.className = 'h-full rounded-full transition-all duration-500';
                progressBar.style.width = percentage + '%';
                progressBar.style.backgroundColor = colors[index % colors.length];

                // Animate the progress bar
                if (namespace.AppSettings.enableAnimations) {
                    progressBar.style.width = '0%';
                    setTimeout(function() {
                        progressBar.style.width = percentage + '%';
                    }, 100);
                }

                progressContainer.appendChild(progressBar);
                optionResult.appendChild(progressContainer);

                resultsContainer.appendChild(optionResult);
            });

            container.appendChild(resultsContainer);

            // Total votes
            var totalVotesDiv = document.createElement('div');
            totalVotesDiv.className = 'text-sm text-gray-500 pt-3 border-t border-gray-200 ' + (isRTL ? 'text-right' : 'text-left');
            totalVotesDiv.textContent = namespace.getText(namespace.TextConfig.totalVotesLabel) + ': ' + totalVotes;
            container.appendChild(totalVotesDiv);

            // Already voted message
            var votedMessage = document.createElement('div');
            votedMessage.className = 'mt-3 p-3 bg-blue-50 text-blue-700 rounded-lg text-sm ' + (isRTL ? 'text-right' : 'text-left');
            votedMessage.innerHTML = '✓ ' + namespace.getText(namespace.TextConfig.alreadyVotedMessage);
            container.appendChild(votedMessage);

            return container;
        }

        /**
         * Create thank you message component
         * @returns {HTMLElement} Thank you message element
         */
        function createThankYouMessage() {
            var isRTL = namespace.isRTL();
            var direction = namespace.getDirection();

            var container = document.createElement('div');
            container.className = 'sp-thank-you flex flex-col items-center justify-center p-8 text-center';
            container.setAttribute('dir', direction);

            // Success icon
            var icon = document.createElement('span');
            icon.className = 'text-5xl mb-4 animate-bounce';
            icon.innerHTML = '🎉';
            container.appendChild(icon);

            // Message
            var message = document.createElement('p');
            message.className = 'text-green-600 text-lg font-medium';
            message.textContent = namespace.getText(namespace.TextConfig.thankYouMessage);
            container.appendChild(message);

            return container;
        }

        /**
         * Create error message component
         * @param {string} errorType - Type of error (loadError, submitError, permissionError)
         * @returns {HTMLElement} Error message element
         */
        function createErrorMessage(errorType) {
            var isRTL = namespace.isRTL();
            var direction = namespace.getDirection();
            var errorMessages = namespace.TextConfig.errorMessages;
            var message = errorMessages[errorType] || errorMessages.loadError;

            var container = document.createElement('div');
            container.className = 'sp-error flex flex-col items-center justify-center p-8 text-center';
            container.setAttribute('dir', direction);

            // Error icon
            var icon = document.createElement('span');
            icon.className = 'text-5xl mb-4';
            icon.innerHTML = '⚠️';
            container.appendChild(icon);

            // Message
            var messageText = document.createElement('p');
            messageText.className = 'text-red-600 text-lg';
            messageText.textContent = namespace.getText(message);
            container.appendChild(messageText);

            // Retry button
            var retryBtn = document.createElement('button');
            retryBtn.type = 'button';
            retryBtn.className = 'mt-4 px-4 py-2 bg-blue-600 text-white rounded-lg hover:bg-blue-700 transition-colors';
            retryBtn.textContent = isRTL ? 'إعادة المحاولة' : 'Retry';
            retryBtn.onclick = function() {
                // Dispatch retry event
                var event = new CustomEvent('spPollRetry');
                document.dispatchEvent(event);
            };
            container.appendChild(retryBtn);

            return container;
        }

        /**
         * Create the poll footer component
         * @returns {HTMLElement} Footer element
         */
        function createFooter() {
            var footer = document.createElement('div');
            footer.className = 'sp-poll-footer p-3 border-t border-gray-200 bg-gray-50 rounded-b-lg text-center text-xs text-gray-400';
            footer.textContent = 'SharePoint Poll Solution';
            return footer;
        }

        /**
         * Create the main poll container
         * @returns {HTMLElement} Container element
         */
        function createContainer() {
            var container = document.createElement('div');
            container.className = 'sp-poll-container max-w-2xl mx-auto bg-white rounded-lg shadow-lg overflow-hidden';
            container.id = namespace.AppSettings.containerId;
            return container;
        }

        // Public API
        return {
            createHeader: createHeader,
            createLoader: createLoader,
            createShimmerLoader: createShimmerLoader,
            createNoQuestionsMessage: createNoQuestionsMessage,
            createQuestionForm: createQuestionForm,
            createResultsView: createResultsView,
            createThankYouMessage: createThankYouMessage,
            createErrorMessage: createErrorMessage,
            createFooter: createFooter,
            createContainer: createContainer
        };

    })();

})(SPPoll);
