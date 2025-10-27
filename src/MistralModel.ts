import axios from 'axios';

export type PromptResponseStatus = 'success' | 'error' | 'rate_limited';
export interface PromptResponse<T> {
    status: PromptResponseStatus;
    output: T;
}

export interface MistralOptions {
    endpoint: string;
    model: string;
    token: string;
}

export class MistralModel {
    private endpoint: string;
    private model: string;
    private token: string;

    constructor(options: MistralOptions) {
        this.endpoint = options.endpoint;
        this.model = options.model;
        this.token = options.token;
    }

    async generate(prompt: string): Promise<string> {
        const response = await axios({
            method: 'post',
            url: `${this.endpoint}/chat/completions`,
            headers: {
                'Authorization': `Bearer ${this.token}`,
                'Content-Type': 'application/json',
            },
            data: {
                model: this.model,
                messages: [
                    { role: 'user', content: prompt }
                ]
            },
            proxy: false // Force axios to ignore all proxy settings
        });
        if (
            response.data &&
            Array.isArray(response.data.choices) &&
            response.data.choices.length > 0 &&
            response.data.choices[0].message &&
            typeof response.data.choices[0].message.content === 'string'
        ) {
            return response.data.choices[0].message.content;
        } else {
            console.error('[MistralModel] Unexpected API response:', JSON.stringify(response.data, null, 2));
            throw new Error('Mistral API did not return a valid response.');
        }
    }

    async completePrompt(
        context: any,
        memory: any,
        functions: any,
        tokenizer: any,
        template: any
    ): Promise<PromptResponse<string>> {
        const fs = require('fs');
        const path = require('path');
        const skpromptPath = path.join(__dirname, '../src/prompts/default/skprompt.txt');
        let basePrompt = '';
        try {
            basePrompt = fs.readFileSync(skpromptPath, 'utf-8');
        } catch (err) {
            console.error('[MistralModel] Failed to read skprompt.txt:', err);
        }
        let userMessage = '';
        if (context && context.activity && context.activity.text) {
            userMessage = context.activity.text;
        }
        let prompt = `${basePrompt}\nHuman: ${userMessage}\nTeams Chef:`;
        if (typeof prompt !== 'string') {
            prompt = JSON.stringify(prompt);
        }
        try {
            const output = await this.generate(prompt);
            return { status: 'success', output };
        } catch (err) {
            console.error('[MistralModel] Error generating response:', err);
            return { status: 'error', output: '' };
        }
    }
}
