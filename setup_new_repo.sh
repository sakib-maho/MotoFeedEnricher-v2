#!/bin/bash
# Script to set up and push to a new GitHub repository

echo "=========================================="
echo "Setting up new GitHub repository"
echo "=========================================="
echo ""

# Check if remote already exists
if git remote get-url origin &>/dev/null; then
    echo "⚠️  Remote 'origin' already exists!"
    read -p "Do you want to remove it and set up a new one? (y/n): " -n 1 -r
    echo
    if [[ $REPLY =~ ^[Yy]$ ]]; then
        git remote remove origin
        echo "✅ Removed old remote"
    else
        echo "Cancelled."
        exit 1
    fi
fi

# Get new repository URL
echo ""
echo "Please provide your new GitHub repository URL:"
echo "Example: https://github.com/username/repo-name.git"
read -p "Repository URL: " REPO_URL

if [ -z "$REPO_URL" ]; then
    echo "❌ Error: Repository URL is required"
    exit 1
fi

# Add new remote
echo ""
echo "Adding new remote..."
git remote add origin "$REPO_URL"

# Verify remote
echo ""
echo "✅ Remote added successfully!"
echo "Remote URL: $(git remote get-url origin)"
echo ""

# Ask to push
read -p "Do you want to push to the new repository now? (y/n): " -n 1 -r
echo
if [[ $REPLY =~ ^[Yy]$ ]]; then
    echo ""
    echo "Pushing to new repository..."
    git push -u origin main
    
    if [ $? -eq 0 ]; then
        echo ""
        echo "✅ Successfully pushed to new repository!"
        echo "Repository: $REPO_URL"
    else
        echo ""
        echo "❌ Push failed. Please check:"
        echo "   1. Repository exists on GitHub"
        echo "   2. You have push permissions"
        echo "   3. Authentication is set up (SSH key or token)"
    fi
else
    echo ""
    echo "To push later, run:"
    echo "  git push -u origin main"
fi

