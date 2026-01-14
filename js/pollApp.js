/**
 * Poll Application Main Module
 * SharePoint On-Premises 2019 / Subscription Edition Compatible
 * 
 * This module orchestrates all poll components and manages the application lifecycle.
 * Entry point for the Poll solution.
 * 
 * @version 1.0.0
 * @version 1.0.0
 * @license MIT
 */

var SPPoll = SPPoll || {};

(function(namespace) {
    'use strict';

    /**
     * Main Poll Application
     * Coordinates all modules and manages state
     */
    namespace.App = (function() {

        // Private state
        var _container = null;
        var _contentArea = null;
        var _currentQuestions = [];
        var _isInitialized = false;
        var _autoRefreshTimer = null;

        /**
         * Initialize the Poll application
         * @param {Object} options - Configuration options
         * @param {string} options.containerId - Target container element ID
         * @param {string} options.language - Initial language ('en' or 'ar')
         * @param {Object} options.customTexts - Custom text configuration
         * @param {Object} options.customTheme - Custom theme configuration
         * @param {boolean} options.showLanguageToggle - Show language toggle button
         */
        function init(options) {
            options = options || {};

            namespace.debug('Initializing Poll Application', options);

            // Validate SharePoint context
            if (!validateContext()) {
                console.error('[SPPoll] SharePoint context not found. Ensure this is running within SharePoint.');
                return;
            }

            // Apply custom configurations
            if (options.language) {
                namespace.setLanguage(options.language);
            }
            if (options.customTexts) {
                namespace.updateTextConfig(options.customTexts);
            }
            if (options.customTheme) {
                namespace.updateThemeConfig(options.customTheme);
            }
            if (options.containerId) {
                namespace.AppSettings.containerId = options.containerId;
            }

            // Store options for later use
            _initOptions = options;

            // Find or create container
            var targetElement = document.getElementById(options.containerId || namespace.AppSettings.containerId);
            if (!targetElement) {
                console.error('[SPPoll] Container element not found:', options.containerId || namespace.AppSettings.containerId);
                return;
            }

            // Clear existing content
            targetElement.innerHTML = '';

            // Create main container
            _container = namespace.Components.createContainer();
            targetElement.appendChild(_container);

            // Add header
            var header = namespace.Components.createHeader({
                showLanguageToggle: options.showLanguageToggle !== false
            });
            _container.appendChild(header);

            // Create content area
            _contentArea = document.createElement('div');
            _contentArea.className = 'sp-poll-content min-h-[200px]';
            _container.appendChild(_contentArea);

            // Add footer
            var footer = namespace.Components.createFooter();
            _container.appendChild(footer);

            // Register event listeners
            registerEventListeners();

            // Mark as initialized
            _isInitialized = true;

            // Load poll data
            loadPollData();

            namespace.debug('Poll Application initialized successfully');
        }

        // Store init options
        var _initOptions = {};

        /**
         * Validate SharePoint context is available
         * @returns {boolean} True if context is valid
         */
        function validateContext() {
            // Check for _spPageContextInfo (SharePoint On-Premises)
            if (typeof _spPageContextInfo !== 'undefined') {
                namespace.debug('SharePoint context found', {
                    webUrl: _spPageContextInfo.webServerRelativeUrl,
                    userId: _spPageContextInfo.userId
                });
                return true;
            }
            // Allow initialization anyway for testing purposes
            namespace.debug('SharePoint context not found, continuing anyway');
            return true;
        }

        /**
         * Register event listeners for language change and retry
         */
        function registerEventListeners() {
            // Language change event
            document.addEventListener('SPPollLanguageChange', function(e) {
                namespace.debug('Language changed', e.detail);
                refreshUI();
            });

            // Retry event
            document.addEventListener('SPPollRetry', function() {
                namespace.debug('Retry requested');
                loadPollData();
            });
        }

        /**
         * Load poll data from SharePoint
         */
        function loadPollData() {
            if (!_contentArea) return;

            // Show loading state
            showLoading();

            // Load questions with answers
            namespace.PollService.getQuestionsWithAnswers(1)
                .then(function(questions) {
                    _currentQuestions = questions;
                    namespace.debug('Questions loaded', questions);
                    renderQuestions(questions);
                })
                .catch(function(error) {
                    namespace.debug('Error loading questions', error);
                    showError('loadError');
                });
        }

        /**
         * Show loading state in content area
         */
        function showLoading() {
            if (!_contentArea) return;
            _contentArea.innerHTML = '';
            var loader = namespace.Components.createShimmerLoader();
            _contentArea.appendChild(loader);
        }

        /**
         * Show error message in content area
         * @param {string} errorType - Type of error
         */
        function showError(errorType) {
            if (!_contentArea) return;
            _contentArea.innerHTML = '';
            var errorMessage = namespace.Components.createErrorMessage(errorType);
            _contentArea.appendChild(errorMessage);
        }

        /**
         * Render questions in content area
         * @param {Array} questions - Array of question objects
         */
        function renderQuestions(questions) {
            if (!_contentArea) return;
            _contentArea.innerHTML = '';

            // No questions available
            if (!questions || questions.length === 0) {
                var noQuestions = namespace.Components.createNoQuestionsMessage();
                _contentArea.appendChild(noQuestions);
                return;
            }

            // Render each question
            questions.forEach(function(question) {
                var questionElement;

                if (question.answer && question.answer.isCurrentUserAnswered) {
                    // User has already voted - show results
                    questionElement = namespace.Components.createResultsView(question);
                } else {
                    // User hasn't voted - show voting form
                    questionElement = namespace.Components.createQuestionForm(question, handleVoteSubmit);
                }

                _contentArea.appendChild(questionElement);
            });

            // Setup auto-refresh if configured
            setupAutoRefresh();
        }

        /**
         * Handle vote submission
         * @param {number} questionId - Question ID
         * @param {string} optionKey - Selected option key
         */
        function handleVoteSubmit(questionId, optionKey) {
            namespace.debug('Submitting vote', { questionId: questionId, option: optionKey });

            namespace.PollService.submitVote(questionId, optionKey)
                .then(function() {
                    namespace.debug('Vote submitted successfully');
                    // Show thank you message briefly
                    showThankYouMessage();
                    // Reload poll data after a delay
                    setTimeout(function() {
                        loadPollData();
                    }, namespace.AppSettings.thankYouMessageDuration);
                })
                .catch(function(error) {
                    namespace.debug('Error submitting vote', error);
                    // Re-enable submit button
                    var submitBtn = _contentArea.querySelector('.sp-submit-btn');
                    if (submitBtn) {
                        submitBtn.disabled = false;
                        submitBtn.textContent = namespace.getText(namespace.TextConfig.submitButtonText);
                    }
                    // Show error in the form
                    var errorContainer = _contentArea.querySelector('.sp-error-message');
                    if (errorContainer) {
                        errorContainer.textContent = namespace.getText(namespace.TextConfig.errorMessages.submitError);
                        errorContainer.classList.remove('hidden');
                    }
                });
        }

        /**
         * Show thank you message after successful vote
         */
        function showThankYouMessage() {
            if (!_contentArea) return;
            _contentArea.innerHTML = '';
            var thankYou = namespace.Components.createThankYouMessage();
            _contentArea.appendChild(thankYou);
        }

        /**
         * Refresh the entire UI (used after language change)
         */
        function refreshUI() {
            if (!_isInitialized || !_container) return;

            namespace.debug('Refreshing UI');

            // Get parent element
            var parent = _container.parentElement;
            if (!parent) return;

            // Re-initialize with stored options
            init(_initOptions);
        }

        /**
         * Setup auto-refresh timer if configured
         */
        function setupAutoRefresh() {
            // Clear existing timer
            if (_autoRefreshTimer) {
                clearInterval(_autoRefreshTimer);
                _autoRefreshTimer = null;
            }

            var interval = namespace.AppSettings.autoRefreshInterval;
            if (interval > 0) {
                _autoRefreshTimer = setInterval(function() {
                    // Only refresh if user hasn't voted (don't interrupt voting)
                    var hasVotingForm = _contentArea && _contentArea.querySelector('.sp-poll-question');
                    if (!hasVotingForm) {
                        loadPollData();
                    }
                }, interval);
            }
        }

        /**
         * Destroy the application and cleanup
         */
        function destroy() {
            namespace.debug('Destroying Poll Application');

            // Clear auto-refresh timer
            if (_autoRefreshTimer) {
                clearInterval(_autoRefreshTimer);
                _autoRefreshTimer = null;
            }

            // Remove event listeners
            document.removeEventListener('SPPollLanguageChange', refreshUI);
            document.removeEventListener('SPPollRetry', loadPollData);

            // Clear container
            if (_container && _container.parentElement) {
                _container.parentElement.removeChild(_container);
            }

            // Reset state
            _container = null;
            _contentArea = null;
            _currentQuestions = [];
            _isInitialized = false;
        }

        /**
         * Get current poll state
         * @returns {Object} Current state object
         */
        function getState() {
            return {
                isInitialized: _isInitialized,
                questions: _currentQuestions,
                language: namespace.AppSettings.currentLanguage,
                isRTL: namespace.isRTL()
            };
        }

        /**
         * Manually refresh poll data
         */
        function refresh() {
            if (_isInitialized) {
                loadPollData();
            }
        }

        /**
         * Set language and refresh UI
         * @param {string} language - Language code ('en' or 'ar')
         */
        function setLanguage(language) {
            namespace.setLanguage(language);
        }

        // Public API
        return {
            init: init,
            destroy: destroy,
            refresh: refresh,
            setLanguage: setLanguage,
            getState: getState
        };

    })();

    /**
     * jQuery-style ready function for DOM load
     * @param {Function} fn - Function to execute when DOM is ready
     */
    namespace.ready = function(fn) {
        if (document.readyState === 'complete' || document.readyState === 'interactive') {
            setTimeout(fn, 1);
        } else {
            document.addEventListener('DOMContentLoaded', fn);
        }
    };

    /**
     * Auto-initialize if container element exists on page load
     * Can be disabled by setting SPPoll.autoInit = false before script loads
     */
    if (namespace.autoInit !== false) {
        namespace.ready(function() {
            var container = document.getElementById(namespace.AppSettings.containerId);
            if (container && container.hasAttribute('data-auto-init')) {
                var options = {};
                
                // Read options from data attributes
                if (container.hasAttribute('data-language')) {
                    options.language = container.getAttribute('data-language');
                }
                if (container.hasAttribute('data-show-language-toggle')) {
                    options.showLanguageToggle = container.getAttribute('data-show-language-toggle') === 'true';
                }
                
                namespace.App.init(options);
            }
        });
    }

})(SPPoll);
