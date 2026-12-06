/**
 * Mistral Email Assistant - Style Analyzer Module
 * 
 * Deze module analyseert verzonden e-mails om de schrijfstijl van de gebruiker
 * te leren en een profiel op te slaan dat kan worden gebruikt voor het genereren
 * van nieuwe e-mails in dezelfde stijl.
 */

(function () {
    "use strict";

    // Stijl profiel structuur
    const DEFAULT_STYLE_PROFILE = {
        version: "1.0",
        analysisDate: null,
        emailCount: 0,
        
        // Taal en toon
        language: "nl-NL",
        formality: "professional", // formal, professional, casual
        tone: "neutral", // friendly, direct, enthusiastic, neutral
        
        // Woordgebruik
        averageSentenceLength: 15,
        averageWordLength: 5,
        vocabularyComplexity: "medium", // low, medium, high
        
        // Structuur
        usesGreetings: true,
        usesSignatures: true,
        greetingStyle: "Hi [Name],", // Hi, Hello, Dear, Geachte
        signatureStyle: "Best regards,", // Best regards, Kind regards, Mvg, etc.
        
        // Stijlkenmerken
        usesContraction: false, // gebruik van verkorte vormen (ik'm, jij't)
        usesPassiveVoice: true,
        usesTechnicalTerms: false,
        usesEmojis: false,
        
        // Specifieke patronen
        commonPhrases: [],
        frequentlyUsedWords: [],
        
        // Formaat
        usesBulletPoints: true,
        usesNumberedLists: true,
        paragraphLength: "medium", // short, medium, long
        
        // Mistral specifieke instellingen
        preferredModel: "mistral-small",
        temperature: 0.7,
        
        // Gepersonaliseerde prompts
        customSystemPrompt: null
    };

    /**
     * Haal verzonden e-mails op voor analyse
     * @param {number} count - Aantal e-mails om op te halen
     * @returns {Promise<Array>} - Array van e-mail objecten
     */
    async function getSentEmails(count = 10) {
        return new Promise((resolve, reject) => {
            try {
                // Haal toegang tot de verzonden items map
                Office.context.mailbox.getFolderAsync("sentitems", function (folderResult) {
                    if (folderResult.status !== "succeeded") {
                        reject(new Error("Fout bij ophalen verzonden items map: " + folderResult.error.message));
                        return;
                    }

                    const sentFolder = folderResult.value;
                    
                    // Haal de meest recente e-mails op
                    sentFolder.items.getAsync(
                        { count: count },
                        { sortBy: ["dateTimeCreated", "descending"] },
                        function (itemsResult) {
                            if (itemsResult.status !== "succeeded") {
                                reject(new Error("Fout bij ophalen e-mails: " + itemsResult.error.message));
                                return;
                            }

                            const items = itemsResult.value;
                            const emails = [];
                            
                            if (items.length === 0) {
                                resolve([]);
                                return;
                            }

                            // Process elk item
                            let processedCount = 0;
                            const results = [];
                            
                            items.forEach((item, index) => {
                                getEmailDetails(item).then(emailDetails => {
                                    results.push(emailDetails);
                                    processedCount++;
                                    
                                    if (processedCount === items.length) {
                                        resolve(results);
                                    }
                                }).catch(error => {
                                    console.warn("Fout bij verwerken e-mail " + index + ":", error);
                                    processedCount++;
                                    if (processedCount === items.length) {
                                        resolve(results);
                                    }
                                });
                            });
                        }
                    );
                });
            } catch (error) {
                reject(error);
            }
        });
    }

    /**
     * Haal details van een specifieke e-mail op
     * @param {Object} item - Office item
     * @returns {Promise<Object>} - E-mail details
     */
    function getEmailDetails(item) {
        return new Promise((resolve, reject) => {
            try {
                Promise.all([
                    getItemPropertyAsync(item, "subject"),
                    getItemPropertyAsync(item, "from"),
                    getItemPropertyAsync(item, "to"),
                    getItemPropertyAsync(item, "cc"),
                    getItemPropertyAsync(item, "bcc"),
                    item.body.getAsync(Office.CoercionType.Text),
                    getItemPropertyAsync(item, "dateTimeCreated"),
                    getItemPropertyAsync(item, "dateTimeSent")
                ]).then(values => {
                    const email = {
                        id: item.itemId,
                        subject: values[0] || "",
                        from: values[1] ? formatRecipient(values[1]) : "",
                        to: values[2] ? values[2].map(formatRecipient) : [],
                        cc: values[3] ? values[3].map(formatRecipient) : [],
                        bcc: values[4] ? values[4].map(formatRecipient) : [],
                        body: values[5].value || "",
                        dateTimeCreated: values[6],
                        dateTimeSent: values[7]
                    };
                    resolve(email);
                }).catch(reject);
            } catch (error) {
                reject(error);
            }
        });
    }

    /**
     * Formateer een ontvanger object
     */
    function formatRecipient(recipient) {
        if (!recipient) return "";
        return recipient.displayName || recipient.emailAddress.address || "";
    }

    /**
     * Haal een property van een item op
     */
    function getItemPropertyAsync(item, propertyName) {
        return new Promise((resolve, reject) => {
            item.getAsync(propertyName, function (result) {
                if (result.status === "succeeded") {
                    resolve(result.value);
                } else {
                    resolve(null);
                }
            });
        });
    }

    /**
     * Analyseer de stijl van een single e-mail
     * @param {Object} email - E-mail object
     * @returns {Object} - Stijl analyse resultaten
     */
    function analyzeEmailStyle(email) {
        const body = email.body;
        const subject = email.subject || "";
        
        // Basis statistieken
        const sentences = body.split(/[.!?]+/).filter(s => s.trim().length > 0);
        const words = body.split(/\s+/).filter(w => w.length > 0);
        const paragraphs = body.split(/\n\n+/).filter(p => p.trim().length > 0);
        
        // Bereken gemiddelden
        const avgSentenceLength = sentences.length > 0 ? 
            Math.round(words.length / sentences.length) : 15;
        const avgWordLength = words.length > 0 ? 
            Math.round(words.join("").length / words.length) : 5;
        
        // Detecteer taal
        const language = detectLanguage(body);
        
        // Detecteer formaliteit
        const formality = detectFormality(body);
        
        // Detecteer toon
        const tone = detectTone(body);
        
        // Detecteer woordgebruik complexiteit
        const vocabularyComplexity = detectVocabularyComplexity(words);
        
        // Detecteer structuur elementen
        const usesBulletPoints = body.includes("-") || body.includes("* ") || body.includes("•");
        const usesNumberedLists = body.match(/\d+[.)]\s/m) !== null;
        
        // Detecteer aanhef en handtekening
        const greetingMatch = body.match(/^(.*?)(?=\n\n|\n|$)/i);
        const greeting = greetingMatch ? greetingMatch[0].trim() : "";
        const usesGreetings = greeting.length > 0 && !greeting.match(/^[A-Z][a-z]+:/);
        
        const signatureMatch = body.match(/(\n\n|\n)([A-Z][a-z]+(?:\s[A-Z][a-z]+)*)[,\n]*$/m);
        const usesSignatures = signatureMatch !== null;
        
        // Detecteer specifieke patronen
        const usesContraction = hasContractions(body);
        const usesPassiveVoice = detectPassiveVoice(body);
        const usesTechnicalTerms = detectTechnicalTerms(body);
        const usesEmojis = /[\u{1F300}-\u{1F6FF}\u{1F900}-\u{1F9FF}]/u.test(body);
        
        // Paragraaf lengte
        const avgParagraphLength = paragraphs.length > 0 ? 
            Math.round(words.length / paragraphs.length) : 15;
        
        return {
            subject: subject,
            language: language,
            formality: formality,
            tone: tone,
            averageSentenceLength: avgSentenceLength,
            averageWordLength: avgWordLength,
            vocabularyComplexity: vocabularyComplexity,
            usesGreetings: usesGreetings,
            greeting: greeting,
            usesSignatures: usesSignatures,
            usesContraction: usesContraction,
            usesPassiveVoice: usesPassiveVoice,
            usesTechnicalTerms: usesTechnicalTerms,
            usesEmojis: usesEmojis,
            usesBulletPoints: usesBulletPoints,
            usesNumberedLists: usesNumberedLists,
            avgParagraphLength: avgParagraphLength,
            commonPhrases: extractCommonPhrases(body),
            frequentlyUsedWords: extractFrequentWords(words)
        };
    }

    /**
     * Detecteer de taal van de tekst
     */
    function detectLanguage(text) {
        // Een eenvoudige detectie voor Nederlands/Engels
        const dutchWords = ["de", "het", "een", "van", "in", "op", "te", "dat", "die", "is", "voor", "met"];
        const englishWords = ["the", "be", "to", "of", "and", "a", "in", "that", "have", "I", "it", "for"];
        
        const textLower = text.toLowerCase();
        
        const dutchCount = dutchWords.filter(word => textLower.includes(" " + word + " ")).length;
        const englishCount = englishWords.filter(word => textLower.includes(" " + word + " ")).length;
        
        if (dutchCount > englishCount) {
            return "nl-NL";
        } else if (englishCount > dutchCount) {
            return "en-US";
        } else {
            // Als het niet duidelijk is, gebruik dan Nederlands als default
            return "nl-NL";
        }
    }

    /**
     * Detecteer de formaliteit van de tekst
     */
    function detectFormality(text) {
        const textLower = text.toLowerCase();
        
        // Formele indicators
        const formalIndicators = [
            "geachte", "hooggeachte", "meneer", "mevrouw", "dhr.", "mevr.",
            "met vriendelijke groet", "hoogachtend", "met de meeste hoogachting"
        ];
        
        // Professionele indicators
        const professionalIndicators = [
            "beste", "hallo", "hi", "hoi", "met vriendelijke groet", "mvg",
            "kind regards", "best regards", "groet"
        ];
        
        // Casual indicators
        const casualIndicators = [
            "hey", "hé", "jo", "dag", "doei", "xxx", "lol", "haha", "cheers",
            "thanks", "thx", "pls"
        ];
        
        let formalScore = formalIndicators.filter(ind => textLower.includes(ind)).length;
        let professionalScore = professionalIndicators.filter(ind => textLower.includes(ind)).length;
        let casualScore = casualIndicators.filter(ind => textLower.includes(ind)).length;
        
        // Normaliseer scores
        formalScore = formalScore * 3; // Geef formeel meer gewicht
        professionalScore = professionalScore * 2;
        
        if (formalScore > professionalScore && formalScore > casualScore) {
            return "formal";
        } else if (professionalScore >= formalScore && professionalScore >= casualScore) {
            return "professional";
        } else {
            return "casual";
        }
    }

    /**
     * Detecteer de toon van de tekst
     */
    function detectTone(text) {
        const textLower = text.toLowerCase();
        
        // Positieve woorden
        const positiveWords = [
            "goed", "uitstekend", "fantastisch", "geweldig", "leuk", "fijn",
            "bedankt", "dank", "graag", "blij", "tegen", "goed nieus",
            "great", "excellent", "fantastic", "wonderful", "nice", "thank", "happy"
        ];
        
        // Negatieve woorden
        const negativeWords = [
            "slecht", "fout", "probleem", "error", "verkeerd", "niet goed",
            "bad", "wrong", "error", "problem", "issue"
        ];
        
        // Enthousiaste woorden
        const enthusiasticWords = [
            "super", "top", "amazing", "awesome", "perfect", "yes!",
            "woohoo", "excited", "thrilled"
        ];
        
        // Directe woorden
        const directWords = [
            "nu", "direct", "onmiddellijk", "nu met", "please", "urgent", "asap"
        ];
        
        const positiveCount = positiveWords.filter(word => textLower.includes(" " + word + " ")).length;
        const negativeCount = negativeWords.filter(word => textLower.includes(" " + word + " ")).length;
        const enthusiasticCount = enthusiasticWords.filter(word => textLower.includes(word)).length;
        const directCount = directWords.filter(word => textLower.includes(" " + word + " ")).length;
        
        // als er meer positieve dan negatieve woorden zijn
        if (enthusiasticCount > 0 && positiveCount > negativeCount) {
            return "enthusiastic";
        } else if (directCount > 2) {
            return "direct";
        } else if (positiveCount > negativeCount) {
            return "friendly";
        } else if (negativeCount > positiveCount) {
            return "concerned";
        } else {
            return "neutral";
        }
    }

    /**
     * Detecteer de complexiteit van de woordenschat
     */
    function detectVocabularyComplexity(words) {
        if (words.length === 0) return "medium";
        
        // Woorden langer dan 8 letters worden als complex beschouwd
        const complexWords = words.filter(word => word.length > 8);
        const complexityRatio = complexWords.length / words.length;
        
        if (complexityRatio > 0.3) {
            return "high";
        } else if (complexityRatio > 0.15) {
            return "medium";
        } else {
            return "low";
        }
    }

    /**
     * Detecteer of er verkorte vormen worden gebruikt
     */
    function hasContractions(text) {
        const contractions = [
            "ik'm", "jij't", "hij's", "zij's", "we're", "you're", "it's", "I'm", "don't", "can't", "won't"
        ];
        return contractions.some(contraction => text.toLowerCase().includes(contraction));
    }

    /**
     * Detecteer passieve zinnen
     */
    function detectPassiveVoice(text) {
        // Een eenvoudige detectie voor passieve constructies
        const passiveIndicators = [
            "wordt", "werd", "zijn", "was", "is", "waren", "by", "worden"
        ];
        const textLower = text.toLowerCase();
        return passiveIndicators.some(ind => textLower.includes(" " + ind + " "));
    }

    /**
     * Detecteer technische termen
     */
    function detectTechnicalTerms(text) {
        const technicalTerms = [
            "api", "server", "database", "http", "https", "json", "xml",
            "endpoint", "token", "authentication", "authorization",
            "cloud", "azure", "aws", "docker", "kubernetes", "github",
            "git", "commit", "push", "pull", "repository", "branch"
        ];
        const textLower = text.toLowerCase();
        const foundTerms = technicalTerms.filter(term => textLower.includes(term));
        return foundTerms.length > 0;
    }

    /**
     * Extracteer veelvoorkomende zinnen
     */
    function extractCommonPhrases(text) {
        // Zoek naar zinnen die vaker voorkomen
        const sentences = text.split(/[.!?]+/).filter(s => s.trim().length > 10);
        const phraseCounts = {};
        
        sentences.forEach(sentence => {
            const cleaned = sentence.trim().toLowerCase();
            if (cleaned) {
                phraseCounts[cleaned] = (phraseCounts[cleaned] || 0) + 1;
            }
        });
        
        // Filter zinnen die minstens 2x voorkomen
        const commonPhrases = Object.entries(phraseCounts)
            .filter(([phrase, count]) => count >= 2)
            .sort((a, b) => b[1] - a[1])
            .slice(0, 5)
            .map(([phrase, count]) => phrase);
        
        return commonPhrases;
    }

    /**
     * Extracteer vaak gebruikte woorden
     */
    function extractFrequentWords(words) {
        // Filter stopwoorden
        const stopWords = new Set([
            "de", "het", "een", "van", "in", "op", "te", "dat", "die", "is",
            "voor", "met", "aan", "en", "the", "be", "to", "of", "and", "a", "in", "that", "have", "I", "it", "for", "not"
        ]);
        
        const filteredWords = words
            .map(word => word.toLowerCase().replace(/[.,\/?!;:'"()\[\]]/g, ""))
            .filter(word => word.length > 3 && !stopWords.has(word));
        
        const wordCounts = {};
        filteredWords.forEach(word => {
            wordCounts[word] = (wordCounts[word] || 0) + 1;
        });
        
        return Object.entries(wordCounts)
            .sort((a, b) => b[1] - a[1])
            .slice(0, 10)
            .map(([word, count]) => word);
    }

    /**
     * Combineer analyse resultaten van meerdere e-mails
     * @param {Array} analyses - Array van analyse resultaten
     * @returns {Object} - Gecombineerd stijl profiel
     */
    function combineAnalyses(analyses) {
        if (analyses.length === 0) {
            return { ...DEFAULT_STYLE_PROFILE, analysisDate: new Date().toISOString() };
        }
        
        // Bereken gemiddelden
        const avgSentenceLength = Math.round(
            analyses.reduce((sum, a) => sum + a.averageSentenceLength, 0) / analyses.length
        );
        const avgWordLength = Math.round(
            analyses.reduce((sum, a) => sum + a.averageWordLength, 0) / analyses.length
        );
        
        // Bepaal de meest voorkomende waarden
        const language = mode(analyses.map(a => a.language));
        const formality = mode(analyses.map(a => a.formality));
        const tone = mode(analyses.map(a => a.tone));
        const vocabularyComplexity = mode(analyses.map(a => a.vocabularyComplexity));
        
        // Bepaal boolean eigenschappen (true als meerderheid true is)
        const usesGreetings = analyses.filter(a => a.usesGreetings).length > analyses.length / 2;
        const usesSignatures = analyses.filter(a => a.usesSignatures).length > analyses.length / 2;
        const usesContraction = analyses.filter(a => a.usesContraction).length > analyses.length / 2;
        const usesPassiveVoice = analyses.filter(a => a.usesPassiveVoice).length > analyses.length / 2;
        const usesTechnicalTerms = analyses.filter(a => a.usesTechnicalTerms).length > analyses.length / 2;
        const usesEmojis = analyses.filter(a => a.usesEmojis).length > analyses.length / 2;
        const usesBulletPoints = analyses.filter(a => a.usesBulletPoints).length > analyses.length / 2;
        const usesNumberedLists = analyses.filter(a => a.usesNumberedLists).length > analyses.length / 2;
        
        // Paragraaf lengte
        const avgParagraphLength = Math.round(
            analyses.reduce((sum, a) => sum + a.avgParagraphLength, 0) / analyses.length
        );
        
        // Combineer common phrases en frequent words
        const allPhrases = analyses.flatMap(a => a.commonPhrases);
        const allWords = analyses.flatMap(a => a.frequentlyUsedWords);
        
        const commonPhrases = [...new Set(allPhrases)].slice(0, 10);
        const frequentlyUsedWords = [...new Set(allWords)].slice(0, 15);
        
        // Bepaal paragraaf lengte categorie
        let paragraphLength = "medium";
        if (avgParagraphLength < 10) {
            paragraphLength = "short";
        } else if (avgParagraphLength > 20) {
            paragraphLength = "long";
        }
        
        // Bouw het profiel
        const profile = {
            ...DEFAULT_STYLE_PROFILE,
            analysisDate: new Date().toISOString(),
            emailCount: analyses.length,
            language: language,
            formality: formality,
            tone: tone,
            averageSentenceLength: avgSentenceLength,
            averageWordLength: avgWordLength,
            vocabularyComplexity: vocabularyComplexity,
            usesGreetings: usesGreetings,
            usesSignatures: usesSignatures,
            usesContraction: usesContraction,
            usesPassiveVoice: usesPassiveVoice,
            usesTechnicalTerms: usesTechnicalTerms,
            usesEmojis: usesEmojis,
            usesBulletPoints: usesBulletPoints,
            usesNumberedLists: usesNumberedLists,
            paragraphLength: paragraphLength,
            commonPhrases: commonPhrases,
            frequentlyUsedWords: frequentlyUsedWords
        };
        
        // Bepaal greeting en signature stijl uit de analyses
        const greetings = analyses.map(a => a.greeting).filter(g => g);
        if (greetings.length > 0) {
            profile.greetingStyle = mode(greetings);
        }
        
        return profile;
    }

    /**
     * Vind de modus (meest voorkomende waarde) in een array
     */
    function mode(arr) {
        if (arr.length === 0) return null;
        
        const counts = {};
        arr.forEach(item => {
            counts[item] = (counts[item] || 0) + 1;
        });
        
        let maxCount = 0;
        let modeValue = arr[0];
        
        for (const [value, count] of Object.entries(counts)) {
            if (count > maxCount) {
                maxCount = count;
                modeValue = value;
            }
        }
        
        return modeValue;
    }

    /**
     * Sla het stijl profiel op
     * @param {Object} profile - Stijl profiel
     */
    async function saveStyleProfile(profile) {
        return new Promise((resolve, reject) => {
            try {
                // Sla op in localStorage
                localStorage.setItem("mistralStyleProfile", JSON.stringify(profile));
                
                // Sla ook op in Office settings
                Office.context.document.settings.set("mistralStyleProfile", profile);
                Office.context.document.settings.saveAsync(function (result) {
                    if (result.status === "succeeded") {
                        console.log("Style profile saved successfully");
                        resolve();
                    } else {
                        console.warn("Failed to save style profile to Office settings:", result.error);
                        resolve(); // localStorage is geslaagd
                    }
                });
            } catch (error) {
                reject(error);
            }
        });
    }

    /**
     * Laad het stijl profiel
     * @returns {Promise<Object>} - Stijl profiel
     */
    async function loadStyleProfile() {
        return new Promise((resolve, reject) => {
            try {
                // Probeer eerst uit Office settings
                Office.context.document.settings.getAsync(function (settingsResult) {
                    if (settingsResult.status === "succeeded" && settingsResult.value.mistralStyleProfile) {
                        resolve(settingsResult.value.mistralStyleProfile);
                    } else {
                        // Probeer uit localStorage
                        const storedProfile = localStorage.getItem("mistralStyleProfile");
                        if (storedProfile) {
                            resolve(JSON.parse(storedProfile));
                        } else {
                            resolve({ ...DEFAULT_STYLE_PROFILE });
                        }
                    }
                });
            } catch (error) {
                reject(error);
            }
        });
    }

    /**
     * Genereer een gepersonaliseerde system prompt gebaseerd op het stijl profiel
     * @param {Object} profile - Stijl profiel
     * @returns {string} - Gepersonaliseerde system prompt
     */
    function generatePersonalizedPrompt(profile) {
        const greetings = profile.usesGreetings ? 
            `Gebruik altijd een aanhef zoals: "${profile.greetingStyle || 'Beste [Naam],'}"` : 
            "Gebruik geen aanhef";
        
        const signatures = profile.usesSignatures ? 
            `Sluit altijd af met een handtekening zoals: "${profile.signatureStyle || 'Met vriendelijke groet, [Jouw Naam]'}"` : 
            "Sluit niet af met een handtekening";
        
        const formality = profile.formality === "formal" ? "zeer formele" : 
                         profile.formality === "professional" ? "professionele" : "informeel";
        
        const tone = profile.tone === "friendly" ? "vriendelijke" : 
                    profile.tone === "enthusiastic" ? "enthousiaste" : 
                    profile.tone === "direct" ? "directe" : "neutrale";
        
        const complexity = profile.vocabularyComplexity === "high" ? "complexe" : 
                          profile.vocabularyComplexity === "medium" ? "gemiddelde" : "eenvoudige";
        
        const sentenceLength = profile.averageSentenceLength < 12 ? "korte" : 
                               profile.averageSentenceLength > 18 ? "langere" : "gemiddelde";
        
        const features = [];
        if (profile.usesBulletPoints) features.push("lijstjes met opsommingstekens");
        if (profile.usesNumberedLists) features.push("genummerde lijsten");
        if (profile.usesTechnicalTerms) features.push("technische termen");
        if (profile.usesEmojis) features.push("emoji's");
        if (profile.usesPassiveVoice) features.push("passieve zinnen");
        
        const featureText = features.length > 0 ? 
            `Gebruik waar passend: ${features.join(", ")}.` : "";
        
        const commonPhrases = profile.commonPhrases.length > 0 ?
            `Veelgebruikte zinnen: ${profile.commonPhrases.slice(0, 3).join(", ")}.` : "";
        
        return `Jij bent een AI-assistent die e-mails schrijft in de stijl van ${Office.context.mailbox.userProfile.displayName || "de gebruiker"}.

Stijlkenmerken:
- Toon: ${tone}
- Formaliteit: ${formality}
- Woordenschat: ${complexity}
- Zinslengte: ${sentenceLength} zinnen

${greetings}
${signatures}
${featureText}
${commonPhrases}

Schrijf e-mails die perfect passen bij de schrijfstijl en persoonlijkheid van de gebruiker.`;
    }

    /**
     * Hoofd functie: Leer de schrijfstijl van verzonden e-mails
     * @param {number} emailCount - Aantal e-mails om te analyseren
     * @param {function} onProgress - Progress callback
     * @returns {Promise<Object>} - Stijl profiel
     */
    async function learnWritingStyle(emailCount = 10, onProgress) {
        try {
            if (onProgress) onProgress({ step: "start", message: "Starten met stijlanalyse..." });
            
            // Haal verzonden e-mails op
            if (onProgress) onProgress({ step: "fetching", message: `Ophalen van ${emailCount} verzonden e-mails...` });
            const emails = await getSentEmails(emailCount);
            
            if (emails.length === 0) {
                throw new Error("Geen verzonden e-mails gevonden om te analyseren");
            }
            
            if (onProgress) onProgress({ 
                step: "analyzing", 
                message: `Analyseren van ${emails.length} e-mails...`, 
                current: 0, 
                total: emails.length 
            });
            
            // Analyseer elke e-mail
            const analyses = [];
            for (let i = 0; i < emails.length; i++) {
                const email = emails[i];
                const analysis = analyzeEmailStyle(email);
                analyses.push(analysis);
                
                if (onProgress) onProgress({ 
                    step: "analyzing", 
                    message: `Analyseren van e-mail ${i + 1} van ${emails.length}...`, 
                    current: i + 1, 
                    total: emails.length 
                });
            }
            
            // Combineer de analyses
            if (onProgress) onProgress({ step: "combining", message: "Combineren van analyse resultaten..." });
            const profile = combineAnalyses(analyses);
            
            // Genereer gepersonaliseerde prompt
            profile.customSystemPrompt = generatePersonalizedPrompt(profile);
            
            // Sla het profiel op
            if (onProgress) onProgress({ step: "saving", message: "Opslaan van stijlprofiel..." });
            await saveStyleProfile(profile);
            
            if (onProgress) onProgress({ 
                step: "complete", 
                message: `Stijlanalyse voltooid! ${emails.length} e-mails geanalyseerd.` 
            });
            
            return profile;
        } catch (error) {
            console.error("Error learning writing style:", error);
            throw error;
        }
    }

    // Maak de functies beschikbaar voor andere modules
    window.MistralStyleAnalyzer = {
        learnWritingStyle: learnWritingStyle,
        loadStyleProfile: loadStyleProfile,
        getSentEmails: getSentEmails,
        analyzeEmailStyle: analyzeEmailStyle,
        DEFAULT_STYLE_PROFILE: DEFAULT_STYLE_PROFILE
    };

})();
