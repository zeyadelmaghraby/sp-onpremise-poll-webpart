/**
 * Poll Service Module - SharePoint REST API Handler
 * SharePoint On-Premises 2019 / Subscription Edition Compatible
 * 
 * This module handles all SharePoint REST API operations for the Poll solution.
 * Uses native XMLHttpRequest for maximum compatibility with SP 2019 and SE.
 * 
 * @version 1.0.0
 * @license MIT
 */

var SPPoll = SPPoll || {};

(function(namespace) {
    'use strict';

    /**
     * SharePoint REST API Service
     * Handles all CRUD operations for Poll Questions and Answers
     */
    namespace.PollService = (function() {
        
        // Private variables
        var _requestDigest = null;
        var _digestExpiry = null;

        /**
         * Get the SharePoint Request Digest for POST operations
         * Caches the digest and refreshes when expired
         * @returns {Promise<string>} The request digest value
         */
        function getRequestDigest() {
            return new Promise(function(resolve, reject) {
                // Check if we have a cached valid digest
                if (_requestDigest && _digestExpiry && new Date() < _digestExpiry) {
                    resolve(_requestDigest);
                    return;
                }

                // Try to get digest from page first
                var digestElement = document.getElementById('__REQUESTDIGEST');
                if (digestElement && digestElement.value) {
                    _requestDigest = digestElement.value;
                    _digestExpiry = new Date(new Date().getTime() + 1800000); // 30 minutes
                    resolve(_requestDigest);
                    return;
                }

                // Request new digest from contextinfo endpoint
                var siteUrl = namespace.getSiteUrl();
                var xhr = new XMLHttpRequest();
                xhr.open('POST', siteUrl + '/_api/contextinfo', true);
                xhr.setRequestHeader('Accept', 'application/json;odata=verbose');
                xhr.setRequestHeader('Content-Type', 'application/json;odata=verbose');

                xhr.onreadystatechange = function() {
                    if (xhr.readyState === 4) {
                        if (xhr.status === 200) {
                            try {
                                var response = JSON.parse(xhr.responseText);
                                _requestDigest = response.d.GetContextWebInformation.FormDigestValue;
                                // Set expiry to 30 minutes from now (default digest lifetime)
                                _digestExpiry = new Date(new Date().getTime() + 1800000);
                                resolve(_requestDigest);
                            } catch (e) {
                                namespace.debug('Error parsing context info response', e);
                                reject(new Error('Failed to parse request digest'));
                            }
                        } else {
                            namespace.debug('Error getting request digest', xhr.status);
                            reject(new Error('Failed to get request digest: ' + xhr.status));
                        }
                    }
                };

                xhr.onerror = function() {
                    reject(new Error('Network error while getting request digest'));
                };

                xhr.send();
            });
        }

        /**
         * Make a REST API GET request
         * @param {string} endpoint - API endpoint (relative to site URL)
         * @returns {Promise<Object>} API response data
         */
        function get(endpoint) {
            return new Promise(function(resolve, reject) {
                var siteUrl = namespace.getSiteUrl();
                var xhr = new XMLHttpRequest();
                xhr.open('GET', siteUrl + endpoint, true);
                xhr.setRequestHeader('Accept', 'application/json;odata=verbose');

                xhr.onreadystatechange = function() {
                    if (xhr.readyState === 4) {
                        if (xhr.status === 200) {
                            try {
                                var response = JSON.parse(xhr.responseText);
                                resolve(response.d);
                            } catch (e) {
                                namespace.debug('Error parsing GET response', e);
                                reject(new Error('Failed to parse response'));
                            }
                        } else if (xhr.status === 404) {
                            resolve({ results: [] });
                        } else {
                            namespace.debug('GET request failed', xhr.status);
                            reject(new Error('Request failed: ' + xhr.status));
                        }
                    }
                };

                xhr.onerror = function() {
                    reject(new Error('Network error'));
                };

                xhr.send();
            });
        }

        /**
         * Make a REST API POST request
         * @param {string} endpoint - API endpoint (relative to site URL)
         * @param {Object} data - Data to send
         * @returns {Promise<Object>} API response data
         */
        function post(endpoint, data) {
            return getRequestDigest().then(function(digest) {
                return new Promise(function(resolve, reject) {
                    var siteUrl = namespace.getSiteUrl();
                    var xhr = new XMLHttpRequest();
                    xhr.open('POST', siteUrl + endpoint, true);
                    xhr.setRequestHeader('Accept', 'application/json;odata=verbose');
                    xhr.setRequestHeader('Content-Type', 'application/json;odata=verbose');
                    xhr.setRequestHeader('X-RequestDigest', digest);

                    xhr.onreadystatechange = function() {
                        if (xhr.readyState === 4) {
                            if (xhr.status === 200 || xhr.status === 201) {
                                try {
                                    var response = xhr.responseText ? JSON.parse(xhr.responseText) : {};
                                    resolve(response.d || {});
                                } catch (e) {
                                    namespace.debug('Error parsing POST response', e);
                                    reject(new Error('Failed to parse response'));
                                }
                            } else {
                                namespace.debug('POST request failed', xhr.status);
                                var errorMsg = 'Request failed: ' + xhr.status;
                                try {
                                    var errorResponse = JSON.parse(xhr.responseText);
                                    if (errorResponse.error && errorResponse.error.message) {
                                        errorMsg = errorResponse.error.message.value;
                                    }
                                } catch (e) {
                                    // Use default error message
                                }
                                reject(new Error(errorMsg));
                            }
                        }
                    };

                    xhr.onerror = function() {
                        reject(new Error('Network error'));
                    };

                    xhr.send(JSON.stringify(data));
                });
            });
        }

        /**
         * Get active poll questions from SharePoint list
         * @param {number} limit - Maximum number of questions to retrieve (default: 1)
         * @returns {Promise<Array>} Array of question objects
         */
        function getActiveQuestions(limit) {
            limit = limit || 1;
            var listConfig = namespace.ListConfig;
            var fields = listConfig.questionFields;
            var siteUrl = namespace.getSiteUrl();
            
            var selectFields = [
                fields.id,
                fields.question,
                fields.option1,
                fields.option2,
                fields.option3,
                fields.option4,
                fields.isActive
            ].join(',');

            var endpoint = "/_api/web/GetList('" + siteUrl + listConfig.questionsListUrl + "')/items" +
                "?$select=" + selectFields +
                "&$filter=" + fields.isActive + " eq 1" +
                "&$orderby=" + fields.id + " desc" +
                "&$top=" + limit;

            return get(endpoint).then(function(data) {
                var results = data.results || [];
                return results.map(function(item) {
                    return mapQuestion(item);
                });
            });
        }

        /**
         * Map SharePoint list item to question object
         * @param {Object} item - SharePoint list item
         * @returns {Object} Mapped question object
         */
        function mapQuestion(item) {
            var fields = namespace.ListConfig.questionFields;
            var options = [];

            // Build options array, filtering out null values
            if (item[fields.option1]) {
                options.push({ key: 'Option1', text: item[fields.option1] });
            }
            if (item[fields.option2]) {
                options.push({ key: 'Option2', text: item[fields.option2] });
            }
            if (item[fields.option3]) {
                options.push({ key: 'Option3', text: item[fields.option3] });
            }
            if (item[fields.option4]) {
                options.push({ key: 'Option4', text: item[fields.option4] });
            }

            return {
                id: item[fields.id],
                question: item[fields.question],
                options: options,
                answer: null,
                selectedOption: null
            };
        }

        /**
         * Get answers for a specific question
         * @param {number} questionId - The question ID
         * @returns {Promise<Object>} Answer statistics object
         */
        function getAnswers(questionId) {
            var listConfig = namespace.ListConfig;
            var fields = listConfig.answerFields;
            var siteUrl = namespace.getSiteUrl();
            var userEmail = namespace.getCurrentUserEmail();

            var endpoint = "/_api/web/GetList('" + siteUrl + listConfig.answersListUrl + "')/items" +
                "?$select=" + fields.title + "," + fields.userEmail + "," + fields.option +
                "&$filter=" + fields.title + " eq '" + questionId + "'";

            return get(endpoint).then(function(data) {
                var results = data.results || [];
                
                // Count votes for each option
                var option1Count = results.filter(function(x) { return x[fields.option] === 'Option1'; }).length;
                var option2Count = results.filter(function(x) { return x[fields.option] === 'Option2'; }).length;
                var option3Count = results.filter(function(x) { return x[fields.option] === 'Option3'; }).length;
                var option4Count = results.filter(function(x) { return x[fields.option] === 'Option4'; }).length;

                // Check if current user has already voted
                var hasUserVoted = results.some(function(ans) {
                    return ans[fields.userEmail] && 
                           ans[fields.userEmail].toLowerCase() === userEmail.toLowerCase();
                });

                return {
                    allAnswers: [option1Count, option2Count, option3Count, option4Count],
                    isCurrentUserAnswered: hasUserVoted,
                    totalVotes: results.length
                };
            });
        }

        /**
         * Get questions with their answer statistics
         * @param {number} limit - Maximum number of questions to retrieve
         * @returns {Promise<Array>} Array of questions with answers
         */
        function getQuestionsWithAnswers(limit) {
            return getActiveQuestions(limit).then(function(questions) {
                var answerPromises = questions.map(function(question) {
                    return getAnswers(question.id).then(function(answer) {
                        question.answer = answer;
                        return question;
                    });
                });
                return Promise.all(answerPromises);
            });
        }

        /**
         * Submit a vote for a question
         * @param {number} questionId - The question ID
         * @param {string} option - The selected option (Option1, Option2, etc.)
         * @returns {Promise<Object>} The created answer item
         */
        function submitVote(questionId, option) {
            var listConfig = namespace.ListConfig;
            var fields = listConfig.answerFields;
            var siteUrl = namespace.getSiteUrl();
            var userEmail = namespace.getCurrentUserEmail();

            var endpoint = "/_api/web/GetList('" + siteUrl + listConfig.answersListUrl + "')/items";

            var itemData = {
                '__metadata': { 'type': getListItemType(listConfig.answersListUrl) },
                'Title': questionId.toString(),
                'Option': option,
                'UserEmail': userEmail
            };

            return post(endpoint, itemData);
        }

        /**
         * Get the ListItemEntityTypeFullName for a list
         * This is required for creating items via REST API
         * @param {string} listUrl - The list URL
         * @returns {string} The entity type name
         */
        function getListItemType(listUrl) {
            // Extract list name from URL and format it
            var listName = listUrl.split('/').pop();
            // Convert to PascalCase and add standard suffix
            return 'SP.Data.' + listName.replace(/[^a-zA-Z0-9]/g, '_') + 'ListItem';
        }

        /**
         * Get the actual ListItemEntityTypeFullName from SharePoint
         * More reliable but requires an extra API call
         * @param {string} listUrl - The list URL
         * @returns {Promise<string>} The entity type name
         */
        function getListItemTypeFromSP(listUrl) {
            var siteUrl = namespace.getSiteUrl();
            var endpoint = "/_api/web/GetList('" + siteUrl + listUrl + "')?$select=ListItemEntityTypeFullName";

            return get(endpoint).then(function(data) {
                return data.ListItemEntityTypeFullName;
            });
        }

        /**
         * Check if user has permission to vote
         * @returns {Promise<boolean>} True if user can vote
         */
        function checkUserPermissions() {
            var listConfig = namespace.ListConfig;
            var siteUrl = namespace.getSiteUrl();
            
            // Check if user has AddListItems permission (value = 2)
            var endpoint = "/_api/web/GetList('" + siteUrl + listConfig.answersListUrl + "')/EffectiveBasePermissions";

            return get(endpoint).then(function(data) {
                // SP.BasePermissions.AddListItems = 2
                // Check the Low property of the permissions object
                if (data && data.High !== undefined && data.Low !== undefined) {
                    // AddListItems is in the Low mask, bit 1 (value 2)
                    return (data.Low & 2) !== 0;
                }
                return false;
            }).catch(function() {
                // If we can't check permissions, assume user can vote
                return true;
            });
        }

        /**
         * Check if a specific user has already voted on a question
         * @param {number} questionId - The question ID
         * @param {string} userEmail - The user's email
         * @returns {Promise<boolean>} True if user has voted
         */
        function hasUserVoted(questionId, userEmail) {
            var listConfig = namespace.ListConfig;
            var fields = listConfig.answerFields;
            var siteUrl = namespace.getSiteUrl();

            var endpoint = "/_api/web/GetList('" + siteUrl + listConfig.answersListUrl + "')/items" +
                "?$select=" + fields.title + "," + fields.userEmail +
                "&$filter=" + fields.title + " eq '" + questionId + "' and " + 
                fields.userEmail + " eq '" + userEmail + "'" +
                "&$top=1";

            return get(endpoint).then(function(data) {
                return data.results && data.results.length > 0;
            });
        }

        // Public API
        return {
            getRequestDigest: getRequestDigest,
            getActiveQuestions: getActiveQuestions,
            getAnswers: getAnswers,
            getQuestionsWithAnswers: getQuestionsWithAnswers,
            submitVote: submitVote,
            checkUserPermissions: checkUserPermissions,
            hasUserVoted: hasUserVoted,
            getListItemTypeFromSP: getListItemTypeFromSP
        };

    })();

})(SPPoll);
