import axios from 'axios';

// (Consider using MistralModel instead of OllamaModel for Mistral API integration)

// Local definitions based on Teams AI expectations
export type PromptResponseStatus = 'success' | 'error' | 'rate_limited';
export interface PromptResponse<T> {
    status: PromptResponseStatus;
    output: T;
}

export interface OllamaOptions {
    endpoint: string;
    model: string;
}

export class OllamaModel {
    private endpoint: string;
    private model: string;

    constructor(options: OllamaOptions) {
        this.endpoint = options.endpoint;
        this.model = options.model;
    }

    async generate(prompt: string): Promise<string> {
        // Use streaming response from Ollama
        const response = await axios({
            method: 'post',
            url: `${this.endpoint}/api/generate`,
            data: {
                model: this.model,
                prompt,
            },
            responseType: 'stream',
        });
        let result = '';
        console.log('[OllamaModel] Waiting for streaming response from Ollama...');
        return new Promise((resolve, reject) => {
            response.data.on('data', (chunk: Buffer) => {
                const lines = chunk.toString().split('\n').filter(Boolean);
                for (const line of lines) {
                    try {
                        const obj = JSON.parse(line);
                        if (obj.response) {
                            result += obj.response;
                            console.log('[OllamaModel] Received chunk:', obj.response);
                        }
                    } catch (err) {
                        // Ignore parse errors for incomplete lines
                    }
                }
            });
            response.data.on('end', () => {
                console.log('[OllamaModel] Streaming response complete. Result:', result);
                resolve(result);
            });
            response.data.on('error', (err: any) => {
                console.error('[OllamaModel] Error in streaming response:', err);
                reject(err);
            });
        });
    }

    async completePrompt(
        context: any,
        memory: any,
        functions: any,
        tokenizer: any,
        template: any
    ): Promise<PromptResponse<string>> {
        // Render the prompt using the template and memory
        // Log template type and value
        console.log('[OllamaModel] Template type:', typeof template);
        console.log('[OllamaModel] Template value:', template);
        // Read skprompt.txt as base prompt
        const fs = require('fs');
        const path = require('path');
        const skpromptPath = path.join(__dirname, '../src/prompts/default/skprompt.txt');
        let basePrompt = '';
        try {
            basePrompt = fs.readFileSync(skpromptPath, 'utf-8');
        } catch (err) {
            console.error('[OllamaModel] Failed to read skprompt.txt:', err);
        }
        // Get user message
        let userMessage = '';
        if (context && context.activity && context.activity.text) {
            userMessage = context.activity.text;
            console.log('[OllamaModel] User message:', userMessage);
        }
        // Combine base prompt and user message
        let prompt = `${basePrompt}\nHuman: ${userMessage}\nTeams Chef:`;
        // Log the raw prompt object for debugging
        if (typeof prompt !== 'string') {
            console.warn('[OllamaModel] Raw prompt object:', prompt);
            console.warn('[OllamaModel] Prompt is not a string. Converting to string:', prompt);
            prompt = JSON.stringify(prompt);
        }
        // Log the prompt and model being sent to Ollama
        console.log(`[OllamaModel] Sending prompt to model '${this.model}':`, prompt);
        const response = await this.generate(prompt);
        return {
            status: 'success',
            output: response
        };
    }
}
