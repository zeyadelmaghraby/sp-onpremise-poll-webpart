/**
 * Poll Configuration Module
 * SharePoint On-Premises 2019 / Subscription Edition Compatible
 * 
 * This module provides all configurable settings for the Poll solution.
 * Supports bilingual (English/Arabic) text with RTL/LTR layout switching.
 * 
 * @version 1.0.0
 * @license MIT
 */

var SPPoll = SPPoll || {};

(function(namespace) {
    'use strict';

    /**
     * Language enumeration
     * @enum {string}
     */
    namespace.Language = {
        ENGLISH: 'en',
        ARABIC: 'ar'
    };

    /**
     * SharePoint List Configuration
     * Uses relative URLs for On-Premises compatibility
     */
    namespace.ListConfig = {
        // Poll Questions list relative URL
        questionsListUrl: '/Lists/PollQuestions',
        // Poll Answers list relative URL
        answersListUrl: '/Lists/PollAnswers',
        // Field names for Poll Questions
        questionFields: {
            id: 'ID',
            question: 'Question',
            option1: 'Option1',
            option2: 'Option2',
            option3: 'Option3',
            option4: 'Option4',
            isActive: 'IsQuestionActive',
            title: 'Title'
        },
        // Field names for Poll Answers
        answerFields: {
            title: 'Title',
            userEmail: 'UserEmail',
            option: 'Option'
        }
    };

    /**
     * Bilingual Text Configuration
     * All user-facing text is configurable for English and Arabic
     */
    namespace.TextConfig = {
        // Web Part Title
        webPartTitle: {
            en: 'Poll',
            ar: 'استطلاع'
        },
        // Submit Button Text
        submitButtonText: {
            en: 'Submit',
            ar: 'إرسال'
        },
        // Loading Message
        loadingMessage: {
            en: 'Loading poll...',
            ar: 'جاري تحميل الاستطلاع...'
        },
        // No Questions Message
        noQuestionsMessage: {
            en: 'No active poll questions available.',
            ar: 'لا توجد أسئلة استطلاع نشطة متاحة.'
        },
        // Already Voted Message
        alreadyVotedMessage: {
            en: 'You have already voted on this poll.',
            ar: 'لقد قمت بالتصويت بالفعل في هذا الاستطلاع.'
        },
        // Select Option Validation Message
        selectOptionMessage: {
            en: 'Please select an option to vote.',
            ar: 'يرجى اختيار خيار للتصويت.'
        },
        // Thank You Message
        thankYouMessage: {
            en: 'Thank you for your vote!',
            ar: 'شكراً لتصويتك!'
        },
        // Results Title
        resultsTitle: {
            en: 'Poll Results',
            ar: 'نتائج الاستطلاع'
        },
        // Error Messages
        errorMessages: {
            loadError: {
                en: 'Error loading poll. Please try again later.',
                ar: 'خطأ في تحميل الاستطلاع. يرجى المحاولة لاحقاً.'
            },
            submitError: {
                en: 'Error submitting vote. Please try again.',
                ar: 'خطأ في إرسال التصويت. يرجى المحاولة مرة أخرى.'
            },
            permissionError: {
                en: 'You do not have permission to vote.',
                ar: 'ليس لديك صلاحية للتصويت.'
            }
        },
        // Votes label
        votesLabel: {
            en: 'votes',
            ar: 'صوت'
        },
        // Total votes label
        totalVotesLabel: {
            en: 'Total Votes',
            ar: 'إجمالي الأصوات'
        }
    };

    /**
     * UI Theme Configuration
     * Customize colors and appearance
     */
    namespace.ThemeConfig = {
        // Primary color (for buttons, progress bars)
        primaryColor: '#0078d4',
        // Secondary color
        secondaryColor: '#6c757d',
        // Success color
        successColor: '#28a745',
        // Error color
        errorColor: '#dc3545',
        // Warning color
        warningColor: '#ffc107',
        // Chart colors for poll results
        chartColors: [
            '#0078d4', // Blue
            '#28a745', // Green
            '#ffc107', // Yellow
            '#dc3545'  // Red
        ],
        // Chart background colors (with opacity)
        chartBackgroundColors: [
            'rgba(0, 120, 212, 0.8)',
            'rgba(40, 167, 69, 0.8)',
            'rgba(255, 193, 7, 0.8)',
            'rgba(220, 53, 69, 0.8)'
        ]
    };

    /**
     * Application Settings
     */
    namespace.AppSettings = {
        // Current language setting (default: English)
        currentLanguage: namespace.Language.ENGLISH,
        // Enable/disable animations
        enableAnimations: true,
        // Show thank you message duration (ms)
        thankYouMessageDuration: 3000,
        // Auto-refresh poll results (ms, 0 to disable)
        autoRefreshInterval: 0,
        // Maximum options per question
        maxOptions: 4,
        // Enable debug mode
        debugMode: false,
        // Container element ID
        containerId: 'sp-poll-container'
    };

    /**
     * Get current site URL using _spPageContextInfo
     * Falls back to window.location if not available
     * @returns {string} The site server relative URL
     */
    namespace.getSiteUrl = function() {
        if (typeof _spPageContextInfo !== 'undefined' && _spPageContextInfo.webServerRelativeUrl) {
            return _spPageContextInfo.webServerRelativeUrl;
        }
        // Fallback for cases where _spPageContextInfo is not available
        var path = window.location.pathname;
        // Try to extract site URL from path
        var siteCollectionUrl = path.substring(0, path.indexOf('/', 1));
        return siteCollectionUrl || '';
    };

    /**
     * Get current user email using _spPageContextInfo
     * @returns {string} The current user's email
     */
    namespace.getCurrentUserEmail = function() {
        if (typeof _spPageContextInfo !== 'undefined' && _spPageContextInfo.userEmail) {
            return _spPageContextInfo.userEmail;
        }
        if (typeof _spPageContextInfo !== 'undefined' && _spPageContextInfo.userLoginName) {
            return _spPageContextInfo.userLoginName;
        }
        return '';
    };

    /**
     * Get current user ID using _spPageContextInfo
     * @returns {number} The current user's ID
     */
    namespace.getCurrentUserId = function() {
        if (typeof _spPageContextInfo !== 'undefined' && _spPageContextInfo.userId) {
            return _spPageContextInfo.userId;
        }
        return 0;
    };

    /**
     * Get text based on current language setting
     * @param {Object} bilingualText - Object with 'en' and 'ar' properties
     * @returns {string} The text in the current language
     */
    namespace.getText = function(bilingualText) {
        if (!bilingualText) return '';
        var lang = namespace.AppSettings.currentLanguage;
        return bilingualText[lang] || bilingualText.en || '';
    };

    /**
     * Check if current language is RTL
     * @returns {boolean} True if RTL (Arabic), false otherwise
     */
    namespace.isRTL = function() {
        return namespace.AppSettings.currentLanguage === namespace.Language.ARABIC;
    };

    /**
     * Get direction attribute value
     * @returns {string} 'rtl' or 'ltr'
     */
    namespace.getDirection = function() {
        return namespace.isRTL() ? 'rtl' : 'ltr';
    };

    /**
     * Set the current language
     * @param {string} language - Language code ('en' or 'ar')
     */
    namespace.setLanguage = function(language) {
        if (language === namespace.Language.ENGLISH || language === namespace.Language.ARABIC) {
            namespace.AppSettings.currentLanguage = language;
            // Dispatch custom event for language change
            if (typeof CustomEvent !== 'undefined') {
                var event = new CustomEvent('spPollLanguageChange', {
                    detail: { language: language, isRTL: namespace.isRTL() }
                });
                document.dispatchEvent(event);
            }
        }
    };

    /**
     * Toggle language between English and Arabic
     */
    namespace.toggleLanguage = function() {
        var newLang = namespace.AppSettings.currentLanguage === namespace.Language.ENGLISH
            ? namespace.Language.ARABIC
            : namespace.Language.ENGLISH;
        namespace.setLanguage(newLang);
    };

    /**
     * Log debug message if debug mode is enabled
     * @param {string} message - Debug message
     * @param {*} data - Optional data to log
     */
    namespace.debug = function(message, data) {
        if (namespace.AppSettings.debugMode && console && console.log) {
            console.log('[SPPoll] ' + message, data || '');
        }
    };

    /**
     * Update text configuration dynamically
     * @param {Object} customTexts - Custom text configuration object
     */
    namespace.updateTextConfig = function(customTexts) {
        if (customTexts && typeof customTexts === 'object') {
            for (var key in customTexts) {
                if (customTexts.hasOwnProperty(key) && namespace.TextConfig.hasOwnProperty(key)) {
                    namespace.TextConfig[key] = customTexts[key];
                }
            }
        }
    };

    /**
     * Update theme configuration dynamically
     * @param {Object} customTheme - Custom theme configuration object
     */
    namespace.updateThemeConfig = function(customTheme) {
        if (customTheme && typeof customTheme === 'object') {
            for (var key in customTheme) {
                if (customTheme.hasOwnProperty(key) && namespace.ThemeConfig.hasOwnProperty(key)) {
                    namespace.ThemeConfig[key] = customTheme[key];
                }
            }
        }
    };

})(SPPoll);
