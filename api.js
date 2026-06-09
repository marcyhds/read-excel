import axios from 'axios';
import 'dotenv/config';

const apiBaseUrl = process.env.HOST;
const apiUser = process.env.USER;
const apiPassword = process.env.PASSWORD;

const api = {
    get : async (endpoint) => {
        try {
            //TODO ver um jeito de nao precisar gerar o token sempre para agilizar as chamadas
            const loginRequest = await axios.post(`${apiBaseUrl}/sessions`, {nome: apiUser, password: apiPassword});

            const token = loginRequest.data.token;

            return await axios.get(`${apiBaseUrl}/${endpoint}`,
            {
                headers: {
                    'Authorization': `Bearer ${token}`
                }
            });
        }
        catch(err) {
            console.error(err.response.data);
        }

    },
    post : async (endpoint, data) => {
    try {
        if(endpoint === 'sessions'){
            return await axios.post(`${apiBaseUrl}/${endpoint}`, data);
        }

        const loginRequest = await axios.post(`${apiBaseUrl}/sessions`, {nome: apiUser, password: apiPassword});

        const token = loginRequest.data.token;
        
        return await axios.post(`${apiBaseUrl}/${endpoint}`, data,
        {
            headers: {
                'Authorization': `Bearer ${token}`
            }
        });

    }
    catch(err) {
        console.error(err.response.data);
    }

    },
    put : async (endpoint, data) => {
        try {
            const loginRequest = await axios.post(`${apiBaseUrl}/sessions`, {nome: apiUser, password: apiPassword});
    
            const token = loginRequest.data.token;

            return await axios.put(`${apiBaseUrl}/${endpoint}`, data,
            {
                headers: {
                    'Authorization': `Bearer ${token}`
                }
            });
    
        }
        catch(err) {
            console.error(err.response.data);
        }
    
    },
    delete : async (endpoint) => {
        try {
            const loginRequest = await axios.post(`${apiBaseUrl}/sessions`, {nome: apiUser, password: apiPassword});
    
            const token = loginRequest.data.token;
            
            return await axios.delete(`${apiBaseUrl}/${endpoint}`,
            {
                headers: {
                    'Authorization': `Bearer ${token}`
                }
            });
    
        }
        catch(err) {
            console.error(err.response.data);
        }
    
    }
        
}

export default api;