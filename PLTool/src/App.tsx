import React, { useState } from 'react';
import { ThemeProvider, createTheme } from '@mui/material/styles';
import {
  Container,
  Paper,
  Stepper,
  Step,
  StepLabel,
  Typography,
  Box,
  TextField,
  Button,
  Dialog,
  DialogTitle,
  DialogContent,
  DialogActions,
  RadioGroup,
  FormControlLabel,
  Radio,
} from '@mui/material';
import * as XLSX from 'xlsx';

// Types
interface FinancialQuestion {
  id: string;
  question: string;
  type: 'number';
  category: string;
}

interface QuestionnaireResponse {
  [key: string]: string | number;
}

interface CustomExpense {
  title: string;
  amount: number;
}

const theme = createTheme({
  palette: {
    primary: {
      main: '#1976d2',
    },
    secondary: {
      main: '#dc004e',
    },
  },
});

const questions: FinancialQuestion[] = [
  {
    id: 'grossMargin',
    question: 'What is the company-wide gross margin (%)?',
    type: 'number',
    category: 'Income',
  },
  {
    id: 'employeeSpend',
    question: 'How much do you spend on payroll or employees each month?',
    type: 'number',
    category: 'Expenses',
  },
  {
    id: 'salesExpenses',
    question: 'What on average do you pay per month on sales related expenses like gifting, influencer, affiliate fees, etc?',
    type: 'number',
    category: 'Expenses',
  },
  {
    id: 'techExpenses',
    question: 'What are monthly tech/software expenses?',
    type: 'number',
    category: 'Expenses',
  },
  {
    id: 'contractorExpenses',
    question: 'Other contractor related monthly expenses?',
    type: 'number',
    category: 'Expenses',
  },
  {
    id: 'shippingPercent',
    question: 'What % of sales is for shipping/fulfilling product to the customer? (15-20% is typical)',
    type: 'number',
    category: 'Operations',
  },
  {
    id: 'officeUtilities',
    question: 'How much do you spend per month on office + utilities ($)?',
    type: 'number',
    category: 'Expenses',
  },
];

const categories = ['Income', 'Expenses', 'Operations'];

function QuestionStep({ 
  questions, 
  responses, 
  handleResponse,
  onEnterPress
}: { 
  questions: FinancialQuestion[];
  responses: QuestionnaireResponse;
  handleResponse: (id: string, value: string | number) => void;
  onEnterPress: () => void;
}) {
  const getHelperText = (question: FinancialQuestion) => {
    if (question.id === 'grossMargin' || question.id === 'shippingPercent') {
      return 'Enter a percentage between 0 and 100';
    }
    if (question.id === 'employeeSpend' || question.id === 'officeUtilities') {
      return 'Enter amount in dollars';
    }
    return '';
  };

  const validateInput = (e: React.ChangeEvent<HTMLInputElement>, question: FinancialQuestion) => {
    const value = e.target.value;
    if (value === '') {
      handleResponse(question.id, '');
      return;
    }

    const numValue = parseFloat(value);
    if (isNaN(numValue)) return;

    if (question.id === 'grossMargin' || question.id === 'shippingPercent') {
      if (numValue >= 0 && numValue <= 100) {
        handleResponse(question.id, numValue);
      }
    } else {
      if (numValue >= 0) {
        handleResponse(question.id, numValue);
      }
    }
  };

  const handleKeyPress = (event: React.KeyboardEvent) => {
    if (event.key === 'Enter') {
      onEnterPress();
    }
  };

  return (
    <Box sx={{ mt: 2 }}>
      {questions.map((q) => (
        <Box key={q.id} sx={{ mb: 3 }}>
          <Typography variant="h6" sx={{ mb: 1 }}>
            {q.question}
          </Typography>
          <TextField
            fullWidth
            label="Amount"
            type="number"
            value={responses[q.id] || ''}
            onChange={(e) => validateInput(e as React.ChangeEvent<HTMLInputElement>, q)}
            onKeyPress={handleKeyPress}
            inputProps={{
              min: 0,
              max: q.id === 'grossMargin' || q.id === 'shippingPercent' ? 100 : undefined,
              step: q.id === 'grossMargin' || q.id === 'shippingPercent' ? 0.1 : 1
            }}
            helperText={getHelperText(q)}
          />
        </Box>
      ))}
    </Box>
  );
}

function App() {
  const [activeStep, setActiveStep] = useState(0);
  const [responses, setResponses] = useState<QuestionnaireResponse>({});
  const [showAddExpenseDialog, setShowAddExpenseDialog] = useState(false);
  const [customExpenses, setCustomExpenses] = useState<CustomExpense[]>([]);
  const [newExpenseTitle, setNewExpenseTitle] = useState('');
  const [newExpenseAmount, setNewExpenseAmount] = useState('');
  const [askingForMore, setAskingForMore] = useState(false);
  const [wantsToAddMore, setWantsToAddMore] = useState<string>('');

  const handleNext = () => {
    // Only check for grossMargin if we're on the first step (Income category)
    if (activeStep === 0 && !responses.grossMargin) {
      return; // Don't proceed if grossMargin is not filled
    }
    
    if (activeStep === categories.length - 1) {
      setAskingForMore(true);
    } else {
      setActiveStep((prevStep) => prevStep + 1);
    }
  };

  const handleBack = () => {
    setActiveStep((prevStep) => prevStep - 1);
  };

  const handleResponse = (id: string, value: string | number) => {
    setResponses((prev) => ({
      ...prev,
      [id]: value,
    }));
  };

  const handleAddExpenseResponse = (response: string) => {
    setWantsToAddMore(response);
    if (response === 'no') {
      generateExcel();
    } else {
      setShowAddExpenseDialog(true);
    }
  };

  const handleAddExpense = () => {
    if (newExpenseTitle && newExpenseAmount) {
      setCustomExpenses([
        ...customExpenses,
        {
          title: newExpenseTitle,
          amount: Number(newExpenseAmount)
        }
      ]);
      setNewExpenseTitle('');
      setNewExpenseAmount('');
      setShowAddExpenseDialog(false);
      setWantsToAddMore('');
      setAskingForMore(true); // Ask again if they want to add more
    }
  };

  const generateExcel = () => {
    const totalIncome = 100000;
    const grossMarginDecimal = responses.grossMargin ? Number(responses.grossMargin) / 100 : 0;
    const cogs = totalIncome * (1 - grossMarginDecimal);
    const shippingDecimal = responses.shippingPercent ? Number(responses.shippingPercent) / 100 : 0;
    const shippingCosts = totalIncome * shippingDecimal;
    const creditCardFees = totalIncome * 0.03; // 3% of total income

    // Calculate total monthly expenses including custom expenses
    const monthlyExpenses = [
      Number(responses.employeeSpend) || 0,
      Number(responses.salesExpenses) || 0,
      Number(responses.techExpenses) || 0,
      Number(responses.contractorExpenses) || 0,
      shippingCosts,
      creditCardFees,
      Number(responses.officeUtilities) || 0,
      ...customExpenses.map(expense => expense.amount)
    ];
    const totalExpenses = monthlyExpenses.reduce((sum, expense) => sum + expense, 0);

    // Create array of rows for vertical layout
    const excelData = [
      ['Simple P&L', 'Values'],
      ['Total Income', `$${totalIncome.toLocaleString()}`],
      ['Total Cost of Goods Sold', `$${cogs.toLocaleString(undefined, { maximumFractionDigits: 2 })}`],
      ['Expenses', ''],
      ['Credit Card Fees (3%)', `$${creditCardFees.toLocaleString(undefined, { maximumFractionDigits: 2 })}`],
      ['Payroll', `$${Number(responses.employeeSpend) || 0}`],
      ['Sales Expenses', `$${Number(responses.salesExpenses) || 0}`],
      ['Tech/Software Expenses', `$${Number(responses.techExpenses) || 0}`],
      ['Contractor Expenses', `$${Number(responses.contractorExpenses) || 0}`],
      ['Shipping/Fulfillment', `$${shippingCosts.toLocaleString(undefined, { maximumFractionDigits: 2 })}`],
      ['Office + Utilities', `$${Number(responses.officeUtilities) || 0}`],
      ...customExpenses.map(expense => [expense.title, `$${expense.amount}`]),
      ['Total Expenses', `$${totalExpenses.toLocaleString(undefined, { maximumFractionDigits: 2 })}`]
    ];

    const worksheet = XLSX.utils.aoa_to_sheet(excelData);
    const columnWidths = [{ wch: 25 }, { wch: 15 }];
    worksheet['!cols'] = columnWidths;

    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, 'Simple P&L');
    XLSX.writeFile(workbook, 'simple-pl.xlsx');
    
    // Reset states after export
    setAskingForMore(false);
    setShowAddExpenseDialog(false);
    setWantsToAddMore('');
  };

  const getCurrentQuestions = () => {
    return questions.filter((q) => q.category === categories[activeStep]);
  };

  return (
    <ThemeProvider theme={theme}>
      <Container component="main" maxWidth="sm" sx={{ mb: 4, minHeight: '100vh', py: 4 }}>
        <Paper variant="outlined" sx={{ 
          my: { xs: 3, md: 6 }, 
          p: { xs: 2, md: 3 },
          backgroundColor: '#123b4f',
          color: '#ffffff',
          borderRadius: '25px',
          '& .MuiStepLabel-label': {
            color: '#ffffff !important'
          },
          '& .MuiStepIcon-root': {
            color: '#ffffff'
          },
          '& .MuiStepIcon-root.Mui-active': {
            color: '#ffffff'
          },
          '& .MuiStepIcon-root.Mui-completed': {
            color: '#ffffff'
          },
          '& .MuiStepLabel-label.Mui-active': {
            color: '#ffffff !important'
          },
          '& .MuiStepLabel-label.Mui-completed': {
            color: '#ffffff !important'
          },
          '& .MuiStepIcon-text': {
            fill: '#123b4f'
          },
          '& .MuiTextField-root': {
            '& .MuiInputBase-input': {
              color: '#ffffff'
            },
            '& .MuiInputLabel-root': {
              color: '#ffffff'
            },
            '& .MuiFormHelperText-root': {
              color: '#ffffff'
            },
            '& .MuiOutlinedInput-root': {
              '& fieldset': {
                borderColor: '#ffffff'
              },
              '&:hover fieldset': {
                borderColor: '#ffffff'
              },
              '&.Mui-focused fieldset': {
                borderColor: '#ffffff'
              }
            }
          },
          '& .MuiRadio-root': {
            color: '#ffffff'
          },
          '& .MuiFormControlLabel-label': {
            color: '#ffffff'
          },
          '& .Mui-completed': {
            color: '#ffffff'
          }
        }}>
          <Typography component="h1" variant="h4" align="center" sx={{ mb: 4, color: '#ffffff' }}>
            Simple P&L Tool
          </Typography>
          {!askingForMore ? (
            <>
              <Stepper activeStep={activeStep} sx={{ mb: 4 }}>
                {categories.map((label) => (
                  <Step key={label}>
                    <StepLabel>{label}</StepLabel>
                  </Step>
                ))}
              </Stepper>
              <Box>
                <QuestionStep
                  questions={getCurrentQuestions()}
                  responses={responses}
                  handleResponse={handleResponse}
                  onEnterPress={handleNext}
                />
                <Box sx={{ display: 'flex', justifyContent: 'flex-end', mt: 3 }}>
                  {activeStep !== 0 && (
                    <Button onClick={handleBack} sx={{ mr: 1 }}>
                      Back
                    </Button>
                  )}
                  <Button
                    variant="contained"
                    onClick={handleNext}
                  >
                    {activeStep === categories.length - 1 ? 'Next' : 'Next'}
                  </Button>
                </Box>
              </Box>
            </>
          ) : (
            <Box sx={{ mt: 2 }}>
              <Typography variant="h6" gutterBottom>
                Are there any other expenses you'd like to add?
              </Typography>
              <RadioGroup
                value={wantsToAddMore}
                onChange={(e) => handleAddExpenseResponse(e.target.value)}
              >
                <FormControlLabel value="yes" control={<Radio />} label="Yes" />
                <FormControlLabel value="no" control={<Radio />} label="No, I'm finished" />
              </RadioGroup>
            </Box>
          )}
        </Paper>

        <Dialog open={showAddExpenseDialog} onClose={() => setShowAddExpenseDialog(false)}>
          <DialogTitle>Add Custom Expense</DialogTitle>
          <DialogContent>
            <TextField
              autoFocus
              margin="dense"
              label="Expense Title"
              fullWidth
              value={newExpenseTitle}
              onChange={(e) => setNewExpenseTitle(e.target.value)}
              sx={{ mb: 2 }}
            />
            <TextField
              margin="dense"
              label="Amount ($)"
              type="number"
              fullWidth
              value={newExpenseAmount}
              onChange={(e) => setNewExpenseAmount(e.target.value)}
            />
          </DialogContent>
          <DialogActions>
            <Button onClick={() => setShowAddExpenseDialog(false)}>Cancel</Button>
            <Button onClick={handleAddExpense} variant="contained">
              Add Expense
            </Button>
          </DialogActions>
        </Dialog>
      </Container>
    </ThemeProvider>
  );
}

export default App;