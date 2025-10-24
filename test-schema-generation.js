// Quick test of schema generation
const fs = require('fs');

// Load template
const template = JSON.parse(fs.readFileSync('./examples/results/temple-template.json', 'utf8'));
const firstSlide = template.slides[0];

console.log(' Testing Schema Generation\n');

console.log('Template slide elements:');
firstSlide.elements.forEach((element, index) => {
  console.log(`  ${index + 1}. ${element.type} (${element.name})`);
});

// Simulate the schema generation logic
const properties = {};
const required = [];

// Always include basic fields
properties.title = {
  type: 'string',
  description: 'Main title text (max 10 words)',
  examples: ['Introduction to AI', 'Machine Learning Basics', 'Data Science Overview']
};
required.push('title');

properties.body = {
  type: 'string',
  description: 'Main body content as bullet points (max 5 points, use • symbol)',
  examples: ['• Key point 1\n• Key point 2\n• Key point 3']
};
required.push('body');

// Analyze template elements
const elementTypes = new Set();
firstSlide.elements.forEach((element) => {
  elementTypes.add(element.type);
});

console.log('\nElement types found:', Array.from(elementTypes));

// Add additional fields based on element types
if (elementTypes.has('subtitle') || elementTypes.has('subTitle')) {
  properties.subtitle = {
    type: 'string',
    description: 'Subtitle text (max 15 words)',
    examples: ['Core Concepts', 'Key Applications', 'Future Trends']
  };
  console.log(' Added subtitle field');
}

if (elementTypes.has('image')) {
  properties.image_prompt = {
    type: 'string',
    description: 'Image prompt for visual content',
    examples: ['AI robot analyzing data', 'Machine learning algorithms visualization', 'Data processing dashboard']
  };
  console.log(' Added image_prompt field');
}

if (elementTypes.has('icon')) {
  properties.icon_query = {
    type: 'string',
    description: 'Icon query (simple keyword)',
    examples: ['chart', 'users', 'lightbulb', 'brain', 'gear']
  };
  console.log(' Added icon_query field');
}

const schema = {
  type: 'object',
  properties,
  required,
};

console.log('\n Generated Schema:');
console.log('Required fields:', required);
console.log('Properties:');
Object.keys(properties).forEach(key => {
  console.log(`  ${key}: ${properties[key].description}`);
});

console.log('\ Schema generation test completed!');
console.log('\n This schema will ensure the LLM generates content for all necessary fields.');
