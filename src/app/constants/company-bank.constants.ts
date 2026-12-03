export type CompanyBankCode = 'US' | 'UK' | 'EOS';

export interface CompanyBankPreset {
    ourCompanyName: string;
    ourCompanyAddress: string;
    ourCompanyAddress2: string;
    ourCompanyCity: string;
    ourCompanyCountry: string;
    ourCompanyPhone: string;
    ourCompanyEmail: string;
    bankName: string;
    bankAddress: string;
    iban: string;
    swiftCode: string;
    accountTitle: string;
    accountNumber: string;
    sortCode: string;
    achRouting: string;
    intermediaryBic: string;
}

export const EMPTY_COMPANY_BANK_DETAILS: CompanyBankPreset = {
    ourCompanyName: '',
    ourCompanyAddress: '',
    ourCompanyAddress2: '',
    ourCompanyCity: '',
    ourCompanyCountry: '',
    ourCompanyPhone: '',
    ourCompanyEmail: '',
    bankName: '',
    bankAddress: '',
    iban: '',
    swiftCode: '',
    accountTitle: '',
    accountNumber: '',
    sortCode: '',
    achRouting: '',
    intermediaryBic: ''
};

export const COMPANY_BANK_PRESETS: Record<CompanyBankCode, CompanyBankPreset> = {
    UK: {
        ourCompanyName: 'HI MARINE COMPANY LIMITED',
        ourCompanyAddress: '167-169 Great Portland Street',
        ourCompanyAddress2: '',
        ourCompanyCity: 'London, London, W1W 5PF',
        ourCompanyCountry: 'United Kingdom',
        ourCompanyPhone: '',
        ourCompanyEmail: 'office@himarinecompany.com',
        bankName: 'Lloyds Bank plc',
        bankAddress: '6 Market Place, Oldham, OL11JG, United Kingdom',
        iban: 'GB84LOYD30962678553260',
        swiftCode: 'LOYDGB21446',
        accountTitle: 'HI MARINE COMPANY LIMITED',
        accountNumber: '78553260',
        sortCode: '30-96-26',
        achRouting: '',
        intermediaryBic: ''
    },
    US: {
        ourCompanyName: 'HI MARINE COMPANY INC.',
        ourCompanyAddress: '9407 N.E. Vancouver Mall Drive, Suite 104',
        ourCompanyAddress2: '',
        ourCompanyCity: 'Vancouver, WA  98662',
        ourCompanyCountry: 'USA',
        ourCompanyPhone: '+1 857 2045786',
        ourCompanyEmail: 'office@himarinecompany.com',
        bankName: 'Bank of America',
        bankAddress: '100 West 33d Street New York, New York 10001',
        iban: '',
        swiftCode: 'BofAUS3N',
        accountTitle: 'Hi Marine Company Inc.',
        accountNumber: '466002755612',
        sortCode: '',
        achRouting: '011000138',
        intermediaryBic: ''
    },
    EOS: {
        ourCompanyName: 'EOS SUPPLY LTD',
        ourCompanyAddress: '85 Great Portland Street, First Floor',
        ourCompanyAddress2: '',
        ourCompanyCity: 'London, England, W1W 7LT',
        ourCompanyCountry: 'United Kingdom',
        ourCompanyPhone: '',
        ourCompanyEmail: '',
        bankName: 'Revolut Ltd',
        bankAddress: '7 Westferry Circus, London, England, E14 4HD',
        iban: 'GB64REVO00996912321885',
        swiftCode: 'REVOGB21XXX',
        accountTitle: 'EOS SUPPLY LTD',
        accountNumber: '69340501',
        sortCode: '04-00-75',
        achRouting: '',
        intermediaryBic: 'CHASGB2L'
    }
};
